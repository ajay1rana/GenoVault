"""GenoVault database management: create / upgrade / backup / exports / hits / retention / GeneMapper table import."""
import csv, datetime, io, json, os, re, shutil, sqlite3, tempfile, zipfile

import dna_import_app as eng
import gv_kits, gv_security as sec

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "reference", "reference_template.db")
GV_SCHEMA_VERSION = "3"

JURISDICTIONS = {
    "India": {"regions": None, "label": "State / UT", "case_ref": "FIR / case no.", "station": "Police station"},
    "United Kingdom": {"regions": ["England", "Scotland", "Wales", "Northern Ireland"], "label": "Nation", "case_ref": "Case / URN", "station": "Police force / station"},
    "United States": {"regions": ["Alabama", "Alaska", "Arizona", "Arkansas", "California", "Colorado", "Connecticut", "Delaware", "District of Columbia", "Florida", "Georgia",
                                   "Hawaii", "Idaho", "Illinois", "Indiana", "Iowa", "Kansas", "Kentucky", "Louisiana", "Maine", "Maryland", "Massachusetts", "Michigan",
                                   "Minnesota", "Mississippi", "Missouri", "Montana", "Nebraska", "Nevada", "New Hampshire", "New Jersey", "New Mexico", "New York",
                                   "North Carolina", "North Dakota", "Ohio", "Oklahoma", "Oregon", "Pennsylvania", "Rhode Island", "South Carolina", "South Dakota",
                                   "Tennessee", "Texas", "Utah", "Vermont", "Virginia", "Washington", "West Virginia", "Wisconsin", "Wyoming"],
                      "label": "State", "case_ref": "Case / agency no.", "station": "Agency / station"},
    "European Union (generic)": {"regions": ["(set in Reference data)"], "label": "Region", "case_ref": "Case / file no.", "station": "Police unit"},
    "Other (generic)": {"regions": ["(set in Reference data)"], "label": "Region", "case_ref": "Case reference", "station": "Agency"},
}

EXTRA_SCHEMA = """
CREATE TABLE IF NOT EXISTS gv_hit(
    hit_id INTEGER PRIMARY KEY, created TEXT NOT NULL, created_by TEXT, kind TEXT, query_label TEXT, matched_code TEXT NOT NULL,
    compared INTEGER, identical INTEGER, shared INTEGER, rmp REAL, lr REAL, status TEXT NOT NULL DEFAULT 'Candidate', status_by TEXT, status_ts TEXT, note TEXT);
CREATE TABLE IF NOT EXISTS gv_hit_event(
    event_id INTEGER PRIMARY KEY, hit_id INTEGER NOT NULL REFERENCES gv_hit(hit_id), ts TEXT, user TEXT, from_status TEXT, to_status TEXT, note TEXT);
CREATE TRIGGER IF NOT EXISTS gv_hit_event_no_update BEFORE UPDATE ON gv_hit_event BEGIN SELECT RAISE(ABORT, 'hit history is append-only'); END;
CREATE TRIGGER IF NOT EXISTS gv_hit_event_no_delete BEFORE DELETE ON gv_hit_event BEGIN SELECT RAISE(ABORT, 'hit history is append-only'); END;
CREATE TABLE IF NOT EXISTS gv_retention(category TEXT PRIMARY KEY, years INTEGER);
"""
HIT_KINDS = ("Person-to-crime", "Crime-to-crime", "Missing person / family", "Quality check")
HIT_STATUSES = ("Candidate", "Under verification", "Confirmed", "Reported", "Rejected", "Closed")
HIT_FLOW = {"Candidate": ("Under verification", "Rejected"), "Under verification": ("Confirmed", "Rejected"),
            "Confirmed": ("Reported", "Closed"), "Reported": ("Closed",), "Rejected": (), "Closed": ()}

def ensure_schema(con):
    con.executescript(EXTRA_SCHEMA)
    for k, v in (("jurisdiction", "India"), ("session_idle_min", "15"), ("theta", "0.01")):
        con.execute("INSERT OR IGNORE INTO config VALUES (?,?)", (k, v))
    con.execute("INSERT OR REPLACE INTO meta VALUES ('genovault_schema', ?)", (GV_SCHEMA_VERSION,))
    con.commit()

def apply_jurisdiction(con, name):
    j = JURISDICTIONS.get(name) or JURISDICTIONS["Other (generic)"]
    con.execute("INSERT OR REPLACE INTO config VALUES ('jurisdiction', ?)", (name,))
    if j["regions"] is not None:
        con.execute("DELETE FROM ref_list WHERE list_name IN ('State','District')")
        for i, r in enumerate(j["regions"]): con.execute("INSERT INTO ref_list VALUES ('State', ?, ?)", (r, i))
        con.execute("DELETE FROM ref_location")
    con.commit()

def create_vault(path, lab_code, admin_user, admin_password, jurisdiction="India"):
    """New, empty, secured database.  Returns the one-time recovery key."""
    if os.path.exists(path): raise FileExistsError("That file already exists - GenoVault never overwrites a database.")
    pol = sec.check_password_policy(admin_password or "", admin_user or "")
    if pol or not (admin_user or "").strip(): raise ValueError(pol or "Administrator user name required.")
    if not os.path.isfile(TEMPLATE): raise FileNotFoundError("reference/reference_template.db is missing from the installation.")
    lab_code = re.sub(r"[^A-Za-z0-9]", "", lab_code or "")[:8].upper() or "LAB"
    try:
        eng.new_empty_database(path, TEMPLATE, lab_code)
        con = sqlite3.connect(path)
        gv_kits.apply_catalogue(con); ensure_schema(con); apply_jurisdiction(con, jurisdiction); con.close()
        return sec.Vault(path).initialise(admin_user, admin_password)
    except Exception:
        for ext in ("", "-wal", "-shm", "-journal"):
            try: os.remove(path + ext)
            except OSError: pass
        raise

def upgrade_database(src, dst, admin_user, admin_password):
    """Copies a 1.x working database to a NEW file and secures the copy (the original is never touched)."""
    if os.path.exists(dst): raise FileExistsError("That file already exists.")
    pol = sec.check_password_policy(admin_password or "", admin_user or "")
    if pol or not (admin_user or "").strip(): raise ValueError(pol or "Administrator user name required.")
    if not os.path.isfile(src): raise FileNotFoundError("Source database not found.")
    s = sqlite3.connect(src); d = sqlite3.connect(dst); s.backup(d); s.close()
    if not d.execute("SELECT 1 FROM sqlite_master WHERE name='profile'").fetchone(): d.close(); os.remove(dst); raise ValueError("Not a DNA working database.")
    d.close()
    try:
        con = sqlite3.connect(dst)
        eng.ensure_ystr_schema(con); eng.ensure_stats_schema(con)
        gv_kits.apply_catalogue(con); ensure_schema(con)
        con.close()
        return sec.Vault(dst).initialise(admin_user, admin_password)
    except Exception:
        for ext in ("", "-wal", "-shm", "-journal"):
            try: os.remove(dst + ext)
            except OSError: pass
        raise

# ------------------------------------------------------------------------------------------------ store with vault keys
def open_store(path, dek):
    """SqlStore whose pseudonymisation keys come from the vault (never from the clear-text config table)."""
    st = eng.SqlStore(path)
    keys = sec.Vault(path).code_keys(dek)
    if keys: st.rules.code_keys = keys
    cfg = dict(st.con.execute("SELECT key, value FROM config"))
    j = JURISDICTIONS.get(cfg.get("jurisdiction", "India"))
    if j and j["regions"] is not None:               # do not guess Indian districts for another jurisdiction
        st.rules.states = [r for r in st.rules.lists.get("State", []) if not r.startswith("(")]
        st.rules.districts = []
    return st

# ------------------------------------------------------------------------------------------------ GeneMapper table import
def read_genemapper(path, rules):
    """GeneMapper / OSIRIS / GeneMarker genotype tables in LONG format: one row per sample and marker
    (Sample Name | Marker | Allele 1 | Allele 2 | ...).  Returns the same Record objects the workbook reader produces."""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True, read_only=True)
    recs = []
    loci = {eng.norm(n): L["name"] for L in rules.loci for n in L["names"] + [L["name"]]}
    kit_names = {eng.norm(k): k for k in rules.lists.get("Kit/Method", [])}
    for ws in wb.worksheets:
        rows = ws.iter_rows(values_only=True)
        try: hdr = [eng.norm(c) for c in next(rows)]
        except StopIteration: continue
        def col(*names):
            for n in names:
                if n in hdr: return hdr.index(n)
            return None
        cs, cm = col("samplename", "sample", "sampleid", "samplefilename"), col("marker", "locus", "markername")
        ca = [i for i, h in enumerate(hdr) if re.match(r"^allele\d+$", h)]
        if cs is None or cm is None or len(ca) < 2: continue
        cpanel, crun, cdate = col("panel", "kit", "panelname"), col("runname", "run", "batch"), col("analysisdate", "date", "runtime")
        by, order = {}, []
        for n, r in enumerate(rows, start=2):
            if r is None or eng.clean(r[cs]) == "": continue
            s = eng.clean(r[cs]); m = eng.clean(r[cm])
            if s not in by: by[s] = {"row": n, "al": {}, "panel": eng.clean(r[cpanel]) if cpanel is not None else "", "run": eng.clean(r[crun]) if crun is not None else "",
                                     "date": r[cdate] if cdate is not None else None}; order.append(s)
            by[s]["al"].setdefault(m, [eng.clean(r[i]).upper() for i in ca if i < len(r) and eng.clean(r[i]) != ""])
        for s in order:
            d = by[s]; rec = eng.Record(os.path.basename(path) + f"[{ws.title}]", d["row"]); rec.layout = "genemapper table"
            rec.case["Lab Sample ID"] = s
            if d["run"]: rec.case["Batch/Run ID"] = d["run"]
            if d["date"] not in (None, ""): rec.case["Analysis Date"] = d["date"]
            pn = eng.norm(d["panel"])
            hit = next((v for k, v in kit_names.items() if k and (k in pn or pn in k) and pn), None) if pn else None
            if hit: rec.case["Kit/Method"] = hit
            ystr = []
            for m, al in d["al"].items():
                key = loci.get(eng.norm(m))
                if key:
                    if len(al) == 0: rec.alleles[key] = ("", "", "")
                    elif len(al) == 1:                                       # one called allele = homozygote in a GeneMapper table
                        rec.alleles[key] = eng.parse_locus(key, "2col", al[0], al[0], False)
                    elif len(al) == 2: rec.alleles[key] = eng.parse_locus(key, "2col", al[0], al[1], False)
                    else: rec.alleles[key] = (al[0], al[1], "more than 2 alleles")
                elif eng.norm(m) in ("yindel", "yindelmarker"): rec.case["Y-indel"] = al[0] if al else ""
                elif eng.norm(m).startswith(("dys", "dyf", "ygata")): ystr.append(f"{m}={','.join(al)}")
            if ystr: rec.case["DYS/Y-STR"] = "; ".join(ystr)
            recs.append(rec)
    wb.close()
    return recs

def looks_like_genemapper(path):
    from openpyxl import load_workbook
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.worksheets[0]; hdr = [eng.norm(c) for c in next(ws.iter_rows(values_only=True, max_row=1))]
        wb.close()
        return ("marker" in hdr or "locus" in hdr) and any(re.match(r"^allele\d+$", h) for h in hdr) and any(h in hdr for h in ("samplename", "sample", "sampleid"))
    except Exception: return False

def read_any(path, rules, homozygote=False, name=None):
    if (name or path).lower().endswith((".xml", ".dat")):
        import gv_codis
        return gv_codis.read_codis(path, rules, name)
    return read_genemapper(path, rules) if looks_like_genemapper(path) else eng.read_source(path, rules, homozygote)

# ------------------------------------------------------------------------------------------------ backup / verify
def make_backup(path, passphrase):
    """Consistent snapshot (SQLite backup API) -> AES-256-GCM file bytes + SHA-256 of the plain database."""
    pol = sec.check_password_policy(passphrase)
    if pol: raise ValueError("Backup passphrase: " + pol)
    fd, tmp = tempfile.mkstemp(suffix=".db"); os.close(fd)
    try:
        s = sqlite3.connect(path); d = sqlite3.connect(tmp); s.backup(d); d.close(); s.close()
        digest = sec.sha256_file(tmp)
        with open(tmp, "rb") as f: blob = sec.encrypt_bytes(f.read(), passphrase)
        return blob, digest
    finally:
        try: os.remove(tmp)
        except OSError: pass

def restore_backup(blob, passphrase, out_path):
    if os.path.exists(out_path): raise FileExistsError("Output file exists - restore never overwrites.")
    data = sec.decrypt_bytes(blob, passphrase)
    with open(out_path, "wb") as f: f.write(data)
    c = sqlite3.connect(out_path)
    try:
        ok = c.execute("PRAGMA integrity_check").fetchone()[0]
        if ok != "ok": raise ValueError("Integrity check failed after restore: " + ok)
        n = c.execute("SELECT COUNT(*) FROM profile").fetchone()[0]
    finally: c.close()
    return n

def health_check(path, dek=None):
    c = sqlite3.connect(path); out = {}
    try:
        out["integrity"] = c.execute("PRAGMA integrity_check").fetchone()[0]
        out["foreign_key_violations"] = len(c.execute("PRAGMA foreign_key_check").fetchall())
        out["profiles"] = c.execute("SELECT COUNT(*) FROM profile").fetchone()[0]
        out["alleles"] = c.execute("SELECT COUNT(*) FROM allele").fetchone()[0]
        # genotype key consistency on a sample
        core = [n for n, in c.execute("SELECT name FROM locus WHERE is_core=1 ORDER BY locus_id")]
        bad = checked = 0
        for pid, key in c.execute("SELECT profile_id, genotype_key FROM profile WHERE genotype_key IS NOT NULL ORDER BY RANDOM() LIMIT 500"):
            g = {n: (a, b) for n, a, b in c.execute("SELECT l.name, a.a1, a.a2 FROM allele a JOIN locus l USING(locus_id) WHERE a.profile_id=? AND l.is_core=1", (pid,))}
            checked += 1
            if eng.genotype_key(core, g) != key: bad += 1
        out["genotype_keys_checked"], out["genotype_keys_inconsistent"] = checked, bad
        out["file_bytes"] = os.path.getsize(path)
    finally: c.close()
    out["audit_chain"] = sec.Vault(path).verify_audit(dek)
    out["ok"] = out["integrity"] == "ok" and not out["foreign_key_violations"] and not out["genotype_keys_inconsistent"] and out["audit_chain"]["ok"]
    return out

# ------------------------------------------------------------------------------------------------ exports
EXCLUDED = ("Rejected", "Expunged / Removed", "On hold / Quarantined")
def export_deidentified_csv(path, only_approved=False):
    """CSV: de-identified code, category, index, kit, sex, loci typed, and one column pair per locus. No case, person, place or date."""
    c = sqlite3.connect(path)
    try:
        loci = [n for n, in c.execute("SELECT name FROM locus ORDER BY locus_id")]
        ph = ",".join("?" * len(EXCLUDED))
        extra = " AND record_status IN ('Approved for upload','Uploaded to DB')" if only_approved else ""
        out = io.StringIO(); w = csv.writer(out)
        w.writerow(["deidentified_code", "category", "index_group", "profile_type", "kit", "sex", "loci_typed"] + [f"{l}_{i}" for l in loci for i in (1, 2)])
        n = 0
        for pid, code, cat, grp, pt, kit, sex, lt in c.execute(f"SELECT profile_id, specimen_id, specimen_category, index_group, profile_type, kit, sex, loci_typed FROM profile WHERE record_status NOT IN ({ph}){extra} ORDER BY profile_id", EXCLUDED):
            g = {n_: (a, b) for n_, a, b in c.execute("SELECT l.name, a.a1, a.a2 FROM allele a JOIN locus l USING(locus_id) WHERE a.profile_id=?", (pid,))}
            row = [code, cat, grp, pt, kit, sex, lt]
            for l in loci:
                a = g.get(l); row += [eng.fmt_num(a[0] / 10.0), eng.fmt_num(a[1] / 10.0)] if a else ["", ""]
            w.writerow(row); n += 1
        return out.getvalue(), n
    finally: c.close()

def export_identity_csv(path):
    c = sqlite3.connect(path)
    try:
        out = io.StringIO(); w = csv.writer(out)
        w.writerow(["deidentified_code", "identifiable_code", "profile_ref", "person_source_id", "lab_case_no", "fir_no", "police_station", "district", "state", "category", "record_status"])
        n = 0
        for r in c.execute("""SELECT p.specimen_id, p.identifiable_code, p.profile_ref, p.person_source_id, cr.lab_case_no, cr.fir_no, cr.police_station, cr.district, cr.state,
                              p.specimen_category, p.record_status FROM profile p LEFT JOIN case_record cr ON cr.case_id=p.case_id ORDER BY p.profile_id"""):
            w.writerow(r); n += 1
        return out.getvalue(), n
    finally: c.close()

def zip_with_manifest(files):
    """files: {name: text}.  Returns zip bytes with a SHA-256 manifest."""
    import hashlib
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        man = []
        for n, t in files.items():
            b = t.encode("utf-8"); z.writestr(n, b); man.append(f"{hashlib.sha256(b).hexdigest()}  {n}")
        z.writestr("MANIFEST.sha256", "\n".join(man) + "\n")
    return buf.getvalue()

# ------------------------------------------------------------------------------------------------ hits
def create_hit(con, user, kind, query_label, matched_code, compared, identical, shared, rmp=None, lr=None, note=""):
    if kind not in HIT_KINDS: raise ValueError("Unknown hit type.")
    now = sec.now_iso()
    cur = con.execute("INSERT INTO gv_hit(created, created_by, kind, query_label, matched_code, compared, identical, shared, rmp, lr, status, status_by, status_ts, note) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                      (now, user, kind, query_label, matched_code, compared, identical, shared, rmp, lr, "Candidate", user, now, note))
    con.execute("INSERT INTO gv_hit_event(hit_id, ts, user, from_status, to_status, note) VALUES (?,?,?,?,?,?)", (cur.lastrowid, now, user, None, "Candidate", note))
    con.commit(); return cur.lastrowid

def move_hit(con, hit_id, new_status, user, role, note):
    r = con.execute("SELECT status, created_by FROM gv_hit WHERE hit_id=?", (hit_id,)).fetchone()
    if not r: raise ValueError("No such hit.")
    cur, creator = r
    if new_status not in HIT_FLOW.get(cur, ()): raise ValueError(f"A hit cannot go from '{cur}' to '{new_status}'.")
    if new_status in ("Confirmed", "Reported", "Rejected") and not sec.allowed(role, "review"): raise PermissionError("Only a reviewer or administrator can do that.")
    if new_status == "Confirmed":
        if (creator or "").lower() == user.lower(): raise PermissionError("Dual control: a different person from the one who raised the hit must confirm it.")
        if len((note or "").strip()) < 15: raise ValueError("Confirmation needs a note (at least 15 characters) naming the independent confirmatory test or evidence.")
    if new_status in ("Rejected", "Closed") and len((note or "").strip()) < 5: raise ValueError("Give a short reason.")
    now = sec.now_iso()
    con.execute("UPDATE gv_hit SET status=?, status_by=?, status_ts=? WHERE hit_id=?", (new_status, user, now, hit_id))
    con.execute("INSERT INTO gv_hit_event(hit_id, ts, user, from_status, to_status, note) VALUES (?,?,?,?,?,?)", (hit_id, now, user, cur, new_status, note))
    con.commit()

# ------------------------------------------------------------------------------------------------ retention / removal
def retention_report(con):
    today = datetime.date.today().isoformat()
    pol = dict(con.execute("SELECT category, years FROM gv_retention"))
    due = []
    for ref, code, cat, entry, until, status in con.execute("SELECT profile_ref, specimen_id, specimen_category, entry_date, retention_until, record_status FROM profile WHERE record_status NOT IN ('Expunged / Removed')"):
        end = until
        if not end and cat in pol and pol[cat] and entry:
            try: d = datetime.date.fromisoformat(entry[:10]); end = d.replace(year=d.year + int(pol[cat])).isoformat()
            except ValueError: pass
        if end and end <= today: due.append((ref, code, cat, entry, end, status))
    return pol, due

def expunge(con, ref, reason, user, purge=False):
    """Marks a profile 'Expunged / Removed'.  With purge=True the genotype, Y/X-STR and person identifiers are irreversibly deleted
    (a tombstone row keeps the profile number, code and reason so that the audit trail stays meaningful)."""
    if len((reason or "").strip()) < 10: raise ValueError("A reason (at least 10 characters) is required.")
    r = con.execute("SELECT profile_id FROM profile WHERE profile_ref=?", (ref,)).fetchone()
    if not r: raise ValueError("No such profile.")
    pid = r[0]; today = datetime.date.today().isoformat()
    con.execute("INSERT OR REPLACE INTO config VALUES ('app_user', ?)", (user,))
    con.execute("UPDATE profile SET record_status='Expunged / Removed', expunged_date=?, expunge_reason=?, updated_at=? WHERE profile_id=?", (today, reason.strip(), sec.now_iso(), pid))
    if purge:
        con.execute("DELETE FROM allele WHERE profile_id=?", (pid,)); con.execute("DELETE FROM strmarker WHERE profile_id=?", (pid,)); con.execute("DELETE FROM ystr_profile WHERE profile_id=?", (pid,))
        con.execute("""UPDATE profile SET person_source_id=NULL, exhibit_no=NULL, lab_sample_id=NULL, genotype_key=NULL, ref_sig=NULL, ystr_text=NULL, xstr_text=NULL,
                       amel1=NULL, amel2=NULL, y_indel=NULL, remarks='[purged]', loci_typed=0 WHERE profile_id=?""", (pid,))
    con.commit()
