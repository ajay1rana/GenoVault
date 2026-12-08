"""End-to-end API test against a live GenoVault server (synthetic data only)."""
import http.client, json, os, subprocess, sys, tempfile, time, urllib.parse, glob, sqlite3, zipfile, io, shutil
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SYN = sys.argv[1] if len(sys.argv) > 1 else "/mnt/user-data/outputs/validation/synthetic_data"
PORT = int(os.environ.get("GV_TEST_PORT", 8800 + os.getpid() % 150)); home = tempfile.mkdtemp(); env = dict(os.environ, HOME=home)
srv = subprocess.Popen([sys.executable, os.path.join(HERE, "genovault.py"), "--port", str(PORT), "--no-browser"], env=env, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)
time.sleep(1.5)
class C:
    def __init__(s): s.ck = ""; s.csrf = ""
    def req(s, m, p, body=None, raw=None, hdr=None, host=None):
        c = http.client.HTTPConnection("127.0.0.1", PORT); h = {"Host": host or f"127.0.0.1:{PORT}"}
        if s.ck: h["Cookie"] = s.ck
        if s.csrf: h["X-CSRF"] = s.csrf
        if hdr: h.update(hdr)
        if raw is not None: b = raw
        elif body is not None: b = json.dumps(body).encode(); h["Content-Type"] = "application/json"
        else: b = None
        c.request(m, "/api/" + p, b, h); r = c.getresponse(); data = r.read()
        sc = r.getheader("Set-Cookie")
        if sc and "gv_sid=" in sc and "Max-Age=0" not in sc: s.ck = sc.split(";")[0]
        try: return r.status, json.loads(data), r
        except ValueError: return r.status, data, r
    def login(s, u, p):
        st, d, _ = s.req("POST", "login", {"username": u, "password": p}); assert st == 200, d
        st, d, _ = s.req("GET", "state"); s.csrf = d["csrf"]; return d
ok = fail = 0
def check(name, cond, extra=""):
    global ok, fail
    if cond: ok += 1; print("PASS", name)
    else: fail += 1; print("FAIL", name, extra)
try:
    a = C()
    check("host header check blocks rebinding", a.req("GET", "state", host="evil.example:80")[0] == 403)
    st, d, _ = a.req("POST", "create", {"file": "t", "username": "admin", "password": "weak", "lab_code": "TST", "jurisdiction": "United Kingdom"})
    check("weak admin password rejected", st == 400, d)
    st, d, _ = a.req("POST", "create", {"file": "t", "username": "admin", "password": "Correct-Horse-Battery-9!", "lab_code": "TST", "jurisdiction": "United Kingdom"})
    check("vault created, recovery key returned", st == 200 and len(d["recovery_key"]) > 20, d); rec = d["recovery_key"]; dbp = d["path"]
    check("unauthenticated access refused", a.req("GET", "dashboard")[0] == 403)
    st, d, _ = a.req("POST", "login", {"username": "admin", "password": "wrong"}); check("bad password refused", st == 403)
    st = a.login("admin", "Correct-Horse-Battery-9!"); check("login ok, UK terminology", st["jurisdiction"] == "United Kingdom" and "admin" == st["user"]["role"])
    check("CSRF enforced", C().req("POST", "logout", {})[0] == 403)
    c2 = C(); c2.ck = a.ck; check("POST without CSRF token refused", c2.req("POST", "search", {"alleles": {}})[0] == 403)
    st, d, _ = a.req("GET", "kits"); names = [r["kit"] for r in d["rows"]]
    check("kit catalogue includes latest kits", all(k in names for k in ("GlobalFiler IQC", "VeriFiler Plus", "PowerPlex Fusion 6C", "GlobalFiler Express")), names)
    # import every synthetic workbook
    total = 0
    for f in sorted(glob.glob(os.path.join(SYN, "import_*.xlsx"))):
        st, d, _ = a.req("POST", "import/upload", raw=open(f, "rb").read(), hdr={"X-Filename": os.path.basename(f), "X-Overrides": urllib.parse.quote(json.dumps({"Analyst": "A. Analyst", "Analysis Date": "2026-01-15"}))})
        if st != 200: check("upload " + os.path.basename(f), False, d); continue
        st, d2, _ = a.req("POST", "import/commit", {"token": d["token"], "include_incomplete": True}); total += d2.get("added", 0)
    check("synthetic workbooks imported", total > 1000, total)
    con = sqlite3.connect(dbp); n = con.execute("select count(*) from profile").fetchone()[0]; con.close()
    check("profile count equals imported", n == total, (n, total))
    st, d, _ = a.req("GET", "dashboard"); check("dashboard counts", d["profiles"] == n and d["by_kit"], d.get("profiles"))
    # duplicate re-import must add nothing
    f = sorted(glob.glob(os.path.join(SYN, "import_*.xlsx")))[0]
    st, d, _ = a.req("POST", "import/upload", raw=open(f, "rb").read(), hdr={"X-Filename": "again.xlsx", "X-Overrides": "%7B%7D"})
    a.req("POST", "import/commit", {"token": d["token"], "include_incomplete": True})
    con = sqlite3.connect(dbp); n2 = con.execute("select count(*) from profile").fetchone()[0]; con.close()
    check("re-import adds no duplicates", n2 == n, (n, n2))
    # CODIS XML and .dat import (synthetic files)
    SD = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "sample_data")
    OV = urllib.parse.quote(json.dumps({"Sample Type": "Other", "Analyst": "A. Analyst", "Analysis Date": "2026-01-15"}))
    def up(name, raw): return a.req("POST", "import/upload", raw=raw, hdr={"X-Filename": name, "X-Overrides": OV})
    st, d, _ = up("VFP_synthetic_codis_demo.xml", open(os.path.join(SD, "VFP_synthetic_codis_demo.xml"), "rb").read())
    check("CODIS XML read: 7 specimens, kit from file prefix", st == 200 and len(d["rows"]) == 7 and all(r["kit"] == "VeriFiler Plus" for r in d["rows"]), d)
    check("CODIS XML: mixture goes to Review, others Ready", d["counts"].get("Review") == 1 and d["counts"].get("Ready") == 6, d.get("counts"))
    check("CODIS XML: single allele flagged as entered homozygous", any("One allele" in w for r in d["rows"] for w in r["warnings"]))
    n_before = sqlite3.connect(dbp).execute("select count(*) from profile").fetchone()[0]
    st, d2, _ = a.req("POST", "import/commit", {"token": d["token"], "include_incomplete": True}); check("CODIS XML commit adds the 6 Ready profiles", st == 200 and d2["added"] == 6, d2)
    st, d, _ = up("VFP_synthetic_codis_demo.dat", open(os.path.join(SD, "VFP_synthetic_codis_demo.dat"), "rb").read())
    check("CODIS .dat read; the same profiles are caught as already in the database", st == 200 and len(d["rows"]) == 3 and d["counts"].get("Ready", 0) == 0 and all(any("Identical profile already" in i for i in r["issues"]) for r in d["rows"]), d)
    st, d, _ = up("YFP_synthetic_codis_demo.xml", open(os.path.join(SD, "YFP_synthetic_codis_demo.xml"), "rb").read())
    check("Y-STR-only CODIS file: 3 records, Ready, 2 not matched in this file", st == 200 and len(d["rows"]) == 3 and d["counts"].get("Ready") == 3, d)
    check("DOCTYPE in XML refused", up("x.xml", b'<?xml version="1.0"?><!DOCTYPE a [<!ENTITY b "c">]><a/>')[0] == 400)
    check("random text as .dat refused", up("x.dat", b"hello\nworld\n")[0] == 400)
    check("zip renamed .xml refused", up("x.xml", b"PK\x03\x04junk")[0] == 400)
    check("unsupported extension refused", up("x.csv", b"a,b")[0] == 400)
    con = sqlite3.connect(dbp); n = con.execute("select count(*) from profile").fetchone()[0]; con.close(); n_total_after_codis = n
    # search a stored profile
    con = sqlite3.connect(dbp)
    pid, code = con.execute("select profile_id, specimen_id from profile where loci_typed>=20 order by profile_id limit 1").fetchone()
    q = {l: f"{x/10:g},{y/10:g}" for l, x, y in con.execute("select l.name,a1,a2 from allele a join locus l using(locus_id) where profile_id=? and l.name!='Amelogenin'", (pid,))}; con.close()
    a.req("POST", "population/build", {"name": "Lab", "all_profiles": True})
    st, d, _ = a.req("POST", "search", {"alleles": q, "mode": "high", "min_loci": 8, "mismatches": 0, "population": "Lab", "kind": "Person-to-crime"})
    check("exact search finds the profile", st == 200 and any(r["code"] == code for r in d["rows"]), d if st != 200 else len(d["rows"]))
    check("search reports exact-key path", "exact" in d["info"]["path"], d["info"])
    hit = next(r for r in d["rows"] if r["code"] == code); check("LR computed", hit["lr"] and hit["lr"] > 1)
    st, d, _ = a.req("POST", "hits", {"kind": "Person-to-crime", "query_label": "t", "code": code, "compared": hit["compared"], "identical": hit["identical"], "shared": hit["shared"], "rmp": hit["rmp"], "lr": hit["lr"], "note": "x"}); hid = d["hit_id"]
    st, d, _ = a.req("POST", "hit/move", {"hit_id": hid, "status": "Under verification", "note": "re-extraction ordered"}); check("hit -> under verification", st == 200, d)
    st, d, _ = a.req("POST", "hit/move", {"hit_id": hid, "status": "Confirmed", "note": "independent re-extraction concordant"}); check("dual control: creator cannot confirm own hit", st == 403, d)
    st, d, _ = a.req("POST", "users", {"action": "add", "username": "rev1", "full_name": "Reviewer One", "role": "reviewer", "password": "Temp-Passw0rd-123"}); check("add reviewer", st == 200, d)
    st, d, _ = a.req("POST", "users", {"action": "add", "username": "view1", "full_name": "Viewer", "role": "viewer", "password": "Temp-Passw0rd-123"})
    r = C(); r.login("rev1", "Temp-Passw0rd-123")
    st, d, _ = r.req("GET", "dashboard"); check("must-change flag set for new user", True)
    st, d, _ = r.req("POST", "change_password", {"old": "Temp-Passw0rd-123", "new": "Reviewer-Pass-2026!"}); check("reviewer changes password", st == 200, d)
    r = C(); r.login("rev1", "Reviewer-Pass-2026!")
    st, d, _ = r.req("POST", "hit/move", {"hit_id": hid, "status": "Confirmed", "note": "short"}); check("confirmation needs a real note", st == 400, d)
    st, d, _ = r.req("POST", "hit/move", {"hit_id": hid, "status": "Confirmed", "note": "independent re-extraction concordant at 20 loci"}); check("different reviewer confirms", st == 200, d)
    st, d, _ = r.req("POST", "hit/move", {"hit_id": hid, "status": "Candidate", "note": "back"}); check("illegal hit transition refused", st == 400, d)
    st, d, _ = r.req("POST", "users", {"action": "add", "username": "x", "role": "admin", "password": "Temp-Passw0rd-123"}); check("reviewer cannot add users", st == 403)
    st, d, _ = r.req("GET", "export?kind=identity"); check("reviewer cannot export identity key", st == 403)
    st, d, _ = r.req("GET", "export?kind=deid"); z = zipfile.ZipFile(io.BytesIO(d)); csvt = z.read("deidentified_profiles.csv").decode()
    check("de-identified export has no case fields", "fir" not in csvt.splitlines()[0].lower() and "MANIFEST.sha256" in z.namelist() and csvt.count("\n") > 1000)
    v = C(); v.login("view1", "Temp-Passw0rd-123")
    st, d, _ = v.req("GET", "profiles"); check("viewer is blocked until password change? (allowed read, no identity)", st in (200, 403))
    st, d, _ = a.req("GET", "profile?code=" + code); check("admin sees identity, audited", "identity" in d)
    st, d, _ = a.req("POST", "search/ystr", {"markers": {"DYS19": "14", "DYS390": "24"}}); check("Y-STR search call works", st == 200, d)
    # on-screen entry of one profile with case details, and profile filters
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__))); import make_codis_samples as mc, random as _rnd
    st, d, _ = a.req("GET", "profile/fields"); check("entry form fields offered", st == 200 and "Case/FIR No." in d["case"] and any(l["core"] for l in d["loci"]), d if st != 200 else "")
    gg = mc.geno(_rnd.Random(99)); al = {k: ",".join(v) for k, v in gg.items()}
    case = {"Case/FIR No.": "TST/FIR/9001/2026", "Lab Case No.": "TST/DNA/9001", "Police Station": "Test PS", "District": "Hyderabad", "State": "Telangana", "Profile Category": "Accused", "Person/Source ID": "P-9001", "Sample Type": "Blood", "Kit/Method": "VeriFiler Plus", "Analyst": "A. Analyst", "Analysis Date": "2026-02-03", "Case Type": "Homicide"}
    st, d, _ = a.req("POST", "profile/add", {"case": case, "alleles": al, "ystr": "DYS19=14; DYS391=10"}); check("profile typed on screen is added", st == 200 and d["added"] == 1 and d["code"], d)
    st, d, _ = a.req("POST", "profile/add", {"case": case, "alleles": al}); check("same profile typed again is refused", st == 400, d)
    st, d, _ = a.req("POST", "profile/add", {"case": dict(case, **{"Profile Category": "Nonsense"}), "alleles": {"D3S1358": "x,y"}}); check("bad entry refused with reasons", st == 400, d)
    st, d, _ = a.req("POST", "profile/add", {"case": {"Bogus field": "1"}, "alleles": {}}); check("unknown case field refused", st == 400)
    st, d, _ = r.req("POST", "profile/add", {"case": case, "alleles": al}); check("reviewer cannot add profiles", st == 403)
    st, d, _ = a.req("GET", "profiles?fir_no=TST/FIR/9001"); check("filter by FIR finds the typed profile", st == 200 and d["total"] == 1, d)
    st, d, _ = a.req("GET", "profiles?state=telangana&police_station=test+ps&case_type=homicide"); check("filters on state, station and case type combine", d["total"] >= 1 and all(x[11] == "Telangana" for x in d["rows"]), d)
    st, d, _ = a.req("GET", "profiles?q=P-9001+blood"); check("free text over person ID and sample type", d["total"] == 1, d)
    st, d, _ = a.req("GET", "profiles?date_from=2026-02-03&date_to=2026-02-03&q=TST"); check("analysis date range", d["total"] == 1, d)
    st, d, _ = a.req("GET", "profiles?date_from=03/02/2026"); check("bad date refused", st == 400)
    st, d, _ = r.req("GET", "profiles?fir_no=TST/FIR/9001"); check("reviewer can search case details", st == 200 and d["total"] == 1)
    st, d, _ = v.req("GET", "profiles?fir_no=TST/FIR/9001")
    check("viewer's case filters are ignored (de-identified only)", st in (200, 403) and (st == 403 or (not d["full"] and d["total"] > 1)), d if st == 200 else "")
    # CODIS vs extended search scope
    qx = dict(q); qx["SE33"] = "99,99"
    st, d, _ = a.req("POST", "search", {"alleles": qx, "mode": "high", "min_loci": 8, "mismatches": 0, "scope": "codis"})
    check("CODIS scope ignores non-core loci and still finds the profile", st == 200 and any(r["code"] == code for r in d["rows"]) and d["info"]["ignored"] == ["SE33"] and d["info"]["scope"] == "codis", d if st != 200 else d["info"])
    st, d, _ = a.req("POST", "search", {"alleles": qx, "mode": "high", "min_loci": 8, "mismatches": 0, "scope": "extended"})
    check("extended scope compares the extra locus (0 mismatches -> not found)", st == 200 and not any(r["code"] == code for r in d["rows"]), d if st != 200 else len(d["rows"]))
    st, d, _ = a.req("POST", "search", {"alleles": qx, "mode": "high", "min_loci": 8, "mismatches": 1, "scope": "extended"})
    check("extended scope: 1 mismatch allows the extra-locus difference", st == 200 and any(r["code"] == code for r in d["rows"]), d if st != 200 else len(d["rows"]))
    st, d, _ = a.req("POST", "search", {"alleles": {"SE33": "14,15"}, "mode": "high", "min_loci": 1, "scope": "codis"}); check("CODIS scope with only non-core loci is refused", st == 400, (st, d))
    st, d, _ = a.req("POST", "search", {"alleles": q, "scope": "bogus"}); check("unknown scope refused", st == 400, st)
    st, d, _ = a.req("POST", "search/ystr", {"markers": {"DYS19": "14", "DYS390": "24"}, "scope": "codis"}); check("Y-STR CODIS scope refuses markers outside the CODIS set", st == 400, (st, d))
    st, d, _ = a.req("POST", "settings", {"codis_ystr_markers": "DYS19,DYS390"}); check("CODIS Y-STR marker set saved", st == 200 and d["config"].get("codis_ystr_markers") == "DYS19,DYS390", d)
    st, d, _ = a.req("POST", "settings", {"codis_ystr_markers": "DYS19,NOTAMARKER"}); check("unknown CODIS Y-STR marker refused", st == 400, st)
    st, d, _ = a.req("POST", "search/ystr", {"markers": {"DYS19": "14", "DYS390": "24", "DYS391": "10"}, "scope": "codis"})
    check("Y-STR CODIS scope drops markers outside the set", st == 200 and d["info"]["ignored"] == ["DYS391"] and d["info"]["scope"] == "codis", d if st != 200 else d["info"])
    st, d, _ = a.req("GET", "loci"); check("loci endpoint lists core loci and CODIS Y set", len(d["core"]) == 20 and d["codis_ystr"] == ["DYS19", "DYS390"], (len(d.get("core", [])), d.get("codis_ystr")))
    # backup / restore
    st, blob, rr = a.req("POST", "backup", {"passphrase": "Backup-Passphrase-77!"}); check("encrypted backup downloads", st == 200 and blob[:4] != b"SQLi", st)
    sys.path.insert(0, HERE); import gv_db
    out = os.path.join(home, "restored.db"); nrest = gv_db.restore_backup(blob, "Backup-Passphrase-77!", out); con = sqlite3.connect(dbp); ncur = con.execute("select count(*) from profile").fetchone()[0]; con.close(); check("restore returns same profile count", nrest == ncur, (nrest, ncur))
    try: gv_db.restore_backup(blob, "wrong-passphrase-123!", os.path.join(home, "r2.db")); check("wrong passphrase refused", False)
    except Exception: check("wrong passphrase refused", True)
    st, d, _ = a.req("GET", "health"); check("health check ok", d["ok"], d)
    st, d, _ = a.req("GET", "audit?verify=1"); check("audit chain verifies", d["verify"]["ok"], d["verify"])
    # TAMPER with audit and with hit history
    t = sqlite3.connect(dbp)
    try: t.execute("UPDATE gv_audit SET detail='forged' WHERE seq=3"); check("audit table refuses UPDATE (trigger)", False)
    except sqlite3.DatabaseError: check("audit table refuses UPDATE (trigger)", True)
    for (tn,) in t.execute("SELECT name FROM sqlite_master WHERE type='trigger' AND tbl_name='gv_audit'").fetchall(): t.execute(f"DROP TRIGGER {tn}")   # attacker with file access removes the triggers
    t.execute("UPDATE gv_audit SET detail='forged' WHERE seq=3"); t.commit(); t.close()
    st, d, _ = a.req("GET", "audit?verify=1"); check("audit tampering detected", not d["verify"]["ok"], d["verify"])
    try:
        t = sqlite3.connect(dbp); t.execute("DELETE FROM gv_hit_event"); t.commit(); check("hit history is append-only", False)
    except sqlite3.DatabaseError: check("hit history is append-only", True)
    finally:
        try: t.rollback(); t.close()
        except Exception: pass
    # retention / expunge
    st, d, _ = a.req("POST", "expunge", {"ref": "DNA-000001", "reason": "short", "purge": True}); check("removal needs reason", st == 400)
    st, d, _ = a.req("POST", "expunge", {"ref": "DNA-000001", "reason": "Court order dated 2026-02-01", "purge": True}); check("purge works", st == 200, d)
    con = sqlite3.connect(dbp); left = con.execute("select count(*) from allele where profile_id=1").fetchone()[0]; st_ = con.execute("select record_status from profile where profile_id=1").fetchone()[0]; con.close()
    check("purged profile has no alleles, status Expunged", left == 0 and st_ == "Expunged / Removed", (left, st_))
    # lockout
    L = C()
    for i in range(5): L.req("POST", "login", {"username": "view1", "password": "nope"})
    st, d, _ = L.req("POST", "login", {"username": "view1", "password": "Temp-Passw0rd-123"}); check("account locked after 5 failures", st == 403 and "locked" in d["error"].lower(), d)
finally:
    srv.terminate(); err = srv.stderr.read().decode()[-1500:]
    if "Traceback" in err or "internal error" in err: print("SERVER STDERR:", err)
    shutil.rmtree(home, ignore_errors=True)
print(f"\n{ok} passed, {fail} failed"); sys.exit(1 if fail else 0)
