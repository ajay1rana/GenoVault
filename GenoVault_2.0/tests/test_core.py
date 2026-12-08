"""Core tests: GeneMapper long-format import, v1.x upgrade, encrypted code keys, kit inference. Synthetic data only."""
import os, sys, sqlite3, tempfile, shutil, glob
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__))); sys.path.insert(0, HERE)
import gv_db, gv_kits, gv_security as sec, dna_import_app as eng
from openpyxl import Workbook
V1 = sys.argv[1] if len(sys.argv) > 1 else "/tmp/s6x/Synthetic_Demo_DNA_Database.db"
tmp = tempfile.mkdtemp(); ok = fail = 0
def check(n, c, x=""):
    global ok, fail
    if c: ok += 1; print("PASS", n)
    else: fail += 1; print("FAIL", n, x)
try:
    PW = "Correct-Horse-Battery-9!"
    # --- upgrade a v1.x database (copy) ---
    before = sqlite3.connect(V1).execute("select count(*), (select group_concat(value) from config where key like 'code_key_%') from profile").fetchone()
    dst = os.path.join(tmp, "up.db"); rec = gv_db.upgrade_database(V1, dst, "admin", PW)
    after = sqlite3.connect(dst)
    check("upgrade keeps every profile", after.execute("select count(*) from profile").fetchone()[0] == before[0])
    check("clear-text code keys removed from config", after.execute("select count(*) from config where key like 'code_key_%'").fetchone()[0] == 0)
    check("original v1 file untouched", sqlite3.connect(V1).execute("select count(*) from config where key like 'code_key_%'").fetchone()[0] == 6)
    v = sec.Vault(dst); u, dek = v.authenticate("admin", PW)
    keys = v.code_keys(dek); orig = [int(k) for k in before[1].split(",")] if before[1] else []
    check("vault returns the original keys (codes stay stable)", sorted(keys) == sorted(orig) or keys == orig, (keys, orig))
    st = gv_db.open_store(dst, dek)
    check("store uses vault keys", list(st.rules.code_keys) == list(keys))
    h = gv_db.health_check(dst, dek); check("upgraded database healthy", h["ok"], h)
    check("upgraded database has the new kit catalogue", after.execute("select count(*) from kit_catalogue").fetchone()[0] >= 11)
    # a de-identified code must be reproducible from the vault keys
    row = after.execute("select profile_ref, identifiable_code, specimen_id from profile where identifiable_code is not null limit 1").fetchone()
    check("de-identified code present", bool(row and row[2]))
    # --- GeneMapper long format ---
    dbp = os.path.join(tmp, "n.db"); gv_db.create_vault(dbp, "TST", "admin", PW); v2 = sec.Vault(dbp); u2, dek2 = v2.authenticate("admin", PW); st2 = gv_db.open_store(dbp, dek2)
    src = sqlite3.connect(V1); pid = src.execute("select profile_id from profile where kit='GlobalFiler' and loci_typed>=20 limit 1").fetchone()
    pid = pid[0] if pid else src.execute("select profile_id from profile where loci_typed>=20 limit 1").fetchone()[0]
    g = src.execute("select l.name,a.a1,a.a2 from allele a join locus l using(locus_id) where profile_id=? order by l.locus_id", (pid,)).fetchall()
    wb = Workbook(); ws = wb.active; ws.append(["Sample Name", "Panel", "Marker", "Allele 1", "Allele 2", "Allele 3", "Run Name"])
    def alle(x): return eng.fmt_num(x / 10.0)
    for n, a, b in g:
        if n == "Amelogenin": ws.append(["S-0001", "GlobalFiler_Panel_v1", "AMEL", "X" if a == 10 else "Y", "X" if b == 10 else "Y", None, "RUN1"]); continue
        ws.append(["S-0001", "GlobalFiler_Panel_v1", n, alle(a), None if a == b else alle(b), None, "RUN1"])     # homozygote = single allele
    ws.append(["S-0001", "GlobalFiler_Panel_v1", "IQCS", "1", None, None, "RUN1"]); ws.append(["S-0001", "GlobalFiler_Panel_v1", "DYS391", "10", None, None, "RUN1"])
    fx = os.path.join(tmp, "gm.xlsx"); wb.save(fx)
    check("GeneMapper table recognised", gv_db.looks_like_genemapper(fx))
    recs = gv_db.read_any(fx, st2.rules); check("one sample read", len(recs) == 1, len(recs))
    res = eng.evaluate(st2, recs, {"Profile Category": "Crime Scene", "Analyst": "X", "Analysis Date": "2026-01-01", "Case/FIR No.": "T/1", "Police Station": "PS", "State": "Telangana"})
    r0 = res[0]; ncore = r0["typed"]
    check("all loci typed from long table (incl. homozygotes)", ncore == sum(1 for n, _, _ in g if n in gv_kits.CORE20), (ncore, r0["issues"]))
    stored = {n: (a, b) for n, a, b in g if n != "Amelogenin"}
    got = {l: (eng.a10(r0["values"][f"{l} (1)"]), eng.a10(r0["values"][f"{l} (2)"])) for l in stored if f"{l} (1)" in r0["values"]}
    check("genotypes identical to source", all(got.get(l) == tuple(sorted(x)) for l, x in stored.items() if l in got) and len(got) >= 20, [l for l in stored if got.get(l) != tuple(sorted(stored[l]))][:5])
    check("IQC marker ignored, no error", not any("IQC" in i for i in r0["issues"]))
    check("kit read from panel name", r0["values"].get("Kit/Method", "").startswith("GlobalFiler"), r0["values"].get("Kit/Method"))
    # --- kit inference: each kit's own marker set must be able to select itself or its twins only ---
    con = sqlite3.connect(dbp)
    rules = {}
    for k, m, r in con.execute("select kit, marker, rule from ref_kit_rule"): rules.setdefault(k, {})[m] = r
    twins = [k for k in rules if rules[k] == rules["GlobalFiler"]]
    check("GlobalFiler family indistinguishable by loci (needs manual choice)", set(twins) == {"GlobalFiler", "GlobalFiler IQC", "GlobalFiler Express"}, twins)
    check("VeriFiler Plus distinguishable from GlobalFiler", rules["VeriFiler Plus"] != rules["GlobalFiler"])
    check("NGM SElect has 15 core loci covered", con.execute("select core_loci_covered from ref_kit where kit='NGM SElect'").fetchone()[0] == 15)
    # --- custom kit ---
    unk = gv_kits.add_custom_kit(con, "Lab Panel X", "In-house", "5-dye", gv_kits.CORE20[:12] + ["FooLocus"], ["Y-indel"], "internal validation 2026")
    check("custom kit added, unknown locus reported", unk == ["FooLocus"] and con.execute("select count(*) from ref_kit where kit='Lab Panel X'").fetchone()[0] == 1)
    try: gv_kits.add_custom_kit(con, "GlobalFiler", "x", "x", gv_kits.CORE20, []); check("cannot overwrite built-in kit", False)
    except ValueError: check("cannot overwrite built-in kit", True)
    # --- policy / dual control helpers ---
    check("weak passwords rejected", sec.check_password_policy("password1234") is not None and sec.check_password_policy("abc") is not None and sec.check_password_policy(PW) is None)
    # --- encryption ---
    blob = sec.encrypt_bytes(b"secret" * 100, "Passphrase-for-test-1!"); check("encryption round-trip", sec.decrypt_bytes(blob, "Passphrase-for-test-1!") == b"secret" * 100 and b"secret" not in blob)
    bad = bytearray(blob); bad[-5] ^= 1
    try: sec.decrypt_bytes(bytes(bad), "Passphrase-for-test-1!"); check("tampered backup rejected", False)
    except Exception: check("tampered backup rejected", True)
finally: shutil.rmtree(tmp, ignore_errors=True)
print(f"\n{ok} passed, {fail} failed"); sys.exit(1 if fail else 0)
