#!/usr/bin/env python3
"""GenoVault 2.0 - secure laboratory forensic DNA database.  Local web application (stdlib only + openpyxl + cryptography).
Binds to 127.0.0.1 only.  Run:  python genovault.py   (opens your browser)."""
import argparse, base64, datetime, hashlib, http.server, json, mimetypes, os, re, secrets, socketserver, sqlite3, sys, tempfile, threading, time, urllib.parse, webbrowser

HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import dna_import_app as eng
import gv_db, gv_kits, gv_security as sec, gv_ui

VERSION = "2.0.0"
MAX_UPLOAD = 60 * 1024 * 1024
HOME = os.path.join(os.path.expanduser("~"), "GenoVault")
RECENT = os.path.join(os.path.expanduser("~"), ".genovault_recent.json")

class App:
    def __init__(self, port):
        self.port = port; self.dbpath = None; self.sessions = sec.Sessions(); self.limiter = sec.RateLimiter()
        self.lock = threading.RLock(); self.pending = {}        # import previews keyed by token
        self.store = None
    def vault(self): return sec.Vault(self.dbpath)
    def recent(self):
        try: return [p for p in json.load(open(RECENT)) if os.path.isfile(p)]
        except Exception: return []
    def remember(self, p):
        r = [p] + [x for x in self.recent() if x != p]
        try: json.dump(r[:8], open(RECENT, "w"))
        except OSError: pass
    def open_db(self, path):
        path = os.path.abspath(os.path.expanduser(path))
        if not os.path.isfile(path): raise ValueError("File not found.")
        c = sqlite3.connect(path)
        try:
            if not c.execute("SELECT 1 FROM sqlite_master WHERE name='profile'").fetchone(): raise ValueError("That is not a DNA database.")
        except sqlite3.DatabaseError: raise ValueError("That file is not a SQLite database.")
        finally: c.close()
        with self.lock:
            self.dbpath = path; self.store = None; self.sessions = sec.Sessions(); self.remember(path)
        return sec.Vault(path).is_initialised()
    def get_store(self, dek):
        with self.lock:
            if self.store is None: self.store = gv_db.open_store(self.dbpath, dek)
            return self.store
    def reset_store(self):
        with self.lock:
            if self.store is not None:
                try: self.store.con.close()
                except Exception: pass
            self.store = None

def j(x):
    return json.dumps(x, default=str).encode()

class Handler(http.server.BaseHTTPRequestHandler):
    server_version = "GenoVault"; sys_version = ""
    app = None
    def log_message(self, *a): pass
    # ------------------------------------------------------------------ plumbing
    def _send(self, code, body, ctype="application/json", extra=None):
        self.send_response(code); self.send_header("Content-Type", ctype); self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store"); self.send_header("X-Content-Type-Options", "nosniff"); self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Content-Security-Policy", "default-src 'self'; style-src 'self' 'unsafe-inline'; script-src 'self' 'unsafe-inline'; img-src 'self' data:; connect-src 'self'; frame-ancestors 'none'")
        for k, v in (extra or []): self.send_header(k, v)
        self.end_headers(); self.wfile.write(body)
    def _err(self, code, msg): self._send(code, j({"error": msg}))
    def _host_ok(self):
        h = (self.headers.get("Host") or "").lower()
        return h in (f"127.0.0.1:{self.app.port}", f"localhost:{self.app.port}")          # blocks DNS-rebinding
    def _session(self):
        ck = self.headers.get("Cookie") or ""
        m = re.search(r"gv_sid=([A-Za-z0-9_\-]+)", ck)
        return (m.group(1), self.app.sessions.get(m.group(1))) if m else (None, None)
    def _body(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n > MAX_UPLOAD: raise ValueError("File too large.")
        return self.rfile.read(n)
    def _json(self):
        b = self._body()
        return json.loads(b.decode() or "{}") if b else {}
    def ip(self): return self.client_address[0]

    def do_GET(self): self._route("GET")
    def do_POST(self): self._route("POST")
    def _route(self, method):
        try:
            if not self._host_ok(): return self._err(403, "Bad host header.")
            u = urllib.parse.urlparse(self.path); path, q = u.path, dict(urllib.parse.parse_qsl(u.query))
            if method == "GET" and path == "/": return self._send(200, gv_ui.PAGE.replace("{{VERSION}}", VERSION).encode(), "text/html; charset=utf-8")
            if not path.startswith("/api/"): return self._err(404, "Not found.")
            fn = getattr(self, "api_" + path[5:].replace("/", "_"), None)
            if not fn: return self._err(404, "Unknown call.")
            return fn(method, q)
        except PermissionError as e: return self._err(403, str(e))
        except (ValueError, FileExistsError, FileNotFoundError, RuntimeError, sqlite3.Error) as e: return self._err(400, str(e))
        except Exception as e:
            sys.stderr.write(f"internal error: {type(e).__name__}\n"); return self._err(500, "Internal error (details are not shown for security).")

    # authentication helper: returns (sid, session, user, dek) and enforces csrf + permission
    def need(self, perm=None, method="GET"):
        sid, s = self._session()
        if not s: raise PermissionError("Please sign in.")
        if method == "POST" and not secrets.compare_digest(self.headers.get("X-CSRF", ""), s["csrf"]): raise PermissionError("CSRF check failed.")
        u = s["user"]
        if perm and not sec.allowed(u["role"], perm): raise PermissionError("Your role is not permitted to do that.")
        return s, u, s["dek"]
    def aud(self, u, dek, action, detail=""):
        self.app.vault().audit(action, u["username"], u["role"], detail, ip=self.ip(), dek=dek)

    # ------------------------------------------------------------------ public calls
    def api_state(self, m, q):
        a = self.app; sid, s = self._session()
        out = {"version": VERSION, "db": os.path.basename(a.dbpath) if a.dbpath else None, "recent": [os.path.basename(p) + "  |  " + p for p in a.recent()],
               "initialised": bool(a.dbpath and a.vault().is_initialised()), "home": HOME, "jurisdictions": list(gv_db.JURISDICTIONS)}
        if s:
            u = s["user"]; out.update(user={k: u[k] for k in ("username", "full_name", "role", "must_change")}, csrf=s["csrf"],
                                      perms=[p for p in sec.PERMS if sec.allowed(u["role"], p)])
            cfg = dict(sqlite3.connect(a.dbpath).execute("SELECT key,value FROM config").fetchall())
            out["jurisdiction"] = cfg.get("jurisdiction", "India"); out["lab"] = cfg.get("lab_code", "LAB")
            out["terms"] = gv_db.JURISDICTIONS.get(out["jurisdiction"], {})
        return self._send(200, j(out))
    def api_open(self, m, q):
        d = self._json(); init = self.app.open_db(d.get("path", "")); return self._send(200, j({"initialised": init}))
    def api_create(self, m, q):
        d = self._json(); a = self.app
        name = re.sub(r"[^A-Za-z0-9_\-]", "_", d.get("file") or "GenoVault_database")[:60]
        os.makedirs(HOME, exist_ok=True); path = os.path.join(HOME, name + ".db")
        rec = gv_db.create_vault(path, d.get("lab_code", "LAB"), d.get("username", ""), d.get("password", ""), d.get("jurisdiction", "India"))
        a.open_db(path); return self._send(200, j({"recovery_key": rec, "path": path}))
    def api_upgrade(self, m, q):
        d = self._json(); a = self.app
        name = re.sub(r"[^A-Za-z0-9_\-]", "_", d.get("file") or "GenoVault_upgraded")[:60]
        os.makedirs(HOME, exist_ok=True); dst = os.path.join(HOME, name + ".db")
        rec = gv_db.upgrade_database(os.path.abspath(os.path.expanduser(d.get("source", ""))), dst, d.get("username", ""), d.get("password", ""))
        a.open_db(dst); return self._send(200, j({"recovery_key": rec, "path": dst}))
    def api_login(self, m, q):
        a = self.app
        if not a.dbpath: raise ValueError("Choose a database first.")
        d = self._json()
        if not a.limiter.hit(self.ip()): raise PermissionError("Too many attempts. Wait a few minutes.")
        u, dek = a.vault().authenticate(d.get("username", ""), d.get("password", ""), ip=self.ip())
        tok, csrf = a.sessions.create(u, dek, self.ip())
        a.reset_store()
        return self._send(200, j({"ok": True}), extra=[("Set-Cookie", f"gv_sid={tok}; HttpOnly; SameSite=Strict; Path=/")])
    def api_recover(self, m, q):
        d = self._json(); self.app.vault().recover(d.get("key", ""), d.get("username", ""), d.get("password", "")); return self._send(200, j({"ok": True}))
    def api_logout(self, m, q):
        s, u, dek = self.need(method="POST"); self.aud(u, dek, "LOGOUT"); sid, _ = self._session(); self.app.sessions.drop(sid); self.app.reset_store()
        return self._send(200, j({"ok": True}), extra=[("Set-Cookie", "gv_sid=; Max-Age=0; Path=/")])
    def api_closedb(self, m, q):
        a = self.app; sid, s = self._session()
        if s: a.sessions.drop(sid)
        a.reset_store(); a.dbpath = None; return self._send(200, j({"ok": True}))
    def api_change_password(self, m, q):
        s, u, dek = self.need(method="POST"); d = self._json()
        self.app.vault().change_password(u["username"], d.get("old", ""), d.get("new", ""), dek); u["must_change"] = False
        return self._send(200, j({"ok": True}))

    # ------------------------------------------------------------------ dashboard
    def api_dashboard(self, m, q):
        s, u, dek = self.need("view_deid"); c = sqlite3.connect(self.app.dbpath)
        try:
            one = lambda sql, *a: c.execute(sql, a).fetchone()[0]
            d = {"profiles": one("SELECT COUNT(*) FROM profile WHERE record_status NOT IN ('Expunged / Removed')"),
                 "persons": one("SELECT COUNT(DISTINCT COALESCE(person_source_id,'P'||profile_id)) FROM profile WHERE record_status NOT IN ('Expunged / Removed')"),
                 "cases": one("SELECT COUNT(*) FROM case_record"), "ystr": one("SELECT COUNT(*) FROM ystr_profile"),
                 "hits_open": one("SELECT COUNT(*) FROM gv_hit WHERE status IN ('Candidate','Under verification')"),
                 "hits_total": one("SELECT COUNT(*) FROM gv_hit"), "users": one("SELECT COUNT(*) FROM gv_user WHERE active=1"),
                 "by_category": c.execute("SELECT COALESCE(specimen_category,'(none)'), COUNT(*) FROM profile WHERE record_status NOT IN ('Expunged / Removed') GROUP BY 1 ORDER BY 2 DESC").fetchall(),
                 "by_index": c.execute("SELECT COALESCE(index_group,'(none)'), COUNT(*) FROM profile WHERE record_status NOT IN ('Expunged / Removed') GROUP BY 1 ORDER BY 2 DESC").fetchall(),
                 "by_kit": c.execute("SELECT COALESCE(kit,'(not stated)'), COUNT(*) FROM profile WHERE record_status NOT IN ('Expunged / Removed') GROUP BY 1 ORDER BY 2 DESC").fetchall(),
                 "by_status": c.execute("SELECT COALESCE(record_status,'(none)'), COUNT(*) FROM profile GROUP BY 1 ORDER BY 2 DESC").fetchall(),
                 "by_month": c.execute("SELECT substr(entry_date,1,7), COUNT(*) FROM profile WHERE entry_date IS NOT NULL GROUP BY 1 ORDER BY 1 DESC LIMIT 12").fetchall()[::-1],
                 "completeness": c.execute("SELECT loci_typed, COUNT(*) FROM profile WHERE record_status NOT IN ('Expunged / Removed') GROUP BY 1 ORDER BY 1").fetchall()}
            d["retention_due"] = len(gv_db.retention_report(c)[1])
        finally: c.close()
        return self._send(200, j(d))

    # ------------------------------------------------------------------ import
    def api_import_upload(self, m, q):
        s, u, dek = self.need("import", "POST"); a = self.app
        name = os.path.basename(urllib.parse.unquote(self.headers.get("X-Filename", "upload.xlsx")))
        ext = os.path.splitext(name.lower())[1]
        if ext not in (".xlsx", ".xlsm", ".xml", ".dat"): raise ValueError("Upload an Excel (.xlsx), CODIS XML (.xml) or CODIS .dat file.")
        body = self._body()
        if ext in (".xlsx", ".xlsm") and body[:2] != b"PK": raise ValueError("That does not look like an Excel file.")
        if ext in (".xml", ".dat") and body[:2] == b"PK": raise ValueError("That is a zip or Excel file, not a CODIS text file.")
        over = {}
        try: over = json.loads(urllib.parse.unquote(self.headers.get("X-Overrides", "{}")))
        except ValueError: pass
        over = {k: v for k, v in over.items() if v}
        fd, tmp = tempfile.mkstemp(suffix=ext); os.close(fd)
        try:
            open(tmp, "wb").write(body)
            with a.lock:
                st = a.get_store(dek); os.environ["DNA_APP_USER"] = u["username"]
                recs = gv_db.read_any(tmp, st.rules, homozygote=bool(over.pop("_homozygote", False)), name=name)
                for r_ in recs: r_.source = name
                res = eng.evaluate(st, recs, over)
        finally:
            try: os.remove(tmp)
            except OSError: pass
        tok = secrets.token_urlsafe(16); a.pending[tok] = {"res": res, "name": name, "user": u["username"], "t": time.time()}
        for k in [k for k, v in a.pending.items() if time.time() - v["t"] > 3600]: a.pending.pop(k, None)
        rows = [{"i": i, "status": r["status"], "id": r["values"].get("Profile ID", ""), "category": r["values"].get("Profile Category", ""),
                 "kit": r["values"].get("Kit/Method", ""), "typed": r["typed"], "layout": getattr(r["rec"], "layout", ""), "src": f"{r['rec'].source}:{r['rec'].row}",
                 "issues": r["issues"], "warnings": r["warnings"], "auto": r["auto"]} for i, r in enumerate(res)]
        cnt = {}
        for r in rows: cnt[r["status"]] = cnt.get(r["status"], 0) + 1
        self.aud(u, dek, "IMPORT_PREVIEW", f"{name}: {len(rows)} records {cnt}")
        return self._send(200, j({"token": tok, "rows": rows, "counts": cnt}))
    def api_import_commit(self, m, q):
        s, u, dek = self.need("import", "POST"); a = self.app; d = self._json()
        p = a.pending.get(d.get("token"))
        if not p or p["user"] != u["username"]: raise ValueError("Preview expired - upload the file again.")
        with a.lock:
            st = a.get_store(dek); os.environ["DNA_APP_USER"] = u["username"]
            if d.get("backup", True): self._auto_backup()
            n, _ = eng.commit_sqlite(st, p["res"], include_review=bool(d.get("include_review")), include_incomplete=bool(d.get("include_incomplete", True)), user=u["username"], source=p["name"])
        a.pending.pop(d.get("token"), None)
        self.aud(u, dek, "IMPORT", f"{p['name']}: {n} profiles added")
        return self._send(200, j({"added": n}))
    def _auto_backup(self):
        d = os.path.join(os.path.dirname(self.app.dbpath), "auto_backups"); os.makedirs(d, exist_ok=True)
        dst = os.path.join(d, os.path.basename(self.app.dbpath) + "." + datetime.datetime.now().strftime("%Y%m%d_%H%M%S") + ".bak")
        s = sqlite3.connect(self.app.dbpath); t = sqlite3.connect(dst); s.backup(t); t.close(); s.close()
        for f in sorted(os.listdir(d))[:-10]:
            try: os.remove(os.path.join(d, f))
            except OSError: pass

    # ------------------------------------------------------------------ search
    def _parse_query(self, d):
        qy = {}
        for loc, val in (d.get("alleles") or {}).items():
            val = (val or "").replace("/", ",").replace(" ", "")
            if not val: continue
            parts = [x for x in val.split(",") if x != ""]
            if len(parts) == 1: parts = parts * 2
            if len(parts) != 2: raise ValueError(f"{loc}: enter two alleles, e.g. 12,14")
            if loc == "Amelogenin":
                qy[loc] = tuple(sorted((10 if p.upper() == "X" else 11 if p.upper() == "Y" else None) for p in parts)) if all(p.upper() in "XY" for p in parts) else None
                if qy[loc] is None or None in qy[loc]: raise ValueError("Amelogenin: X,Y / X,X")
                continue
            try: g = sorted(eng.a10(p) for p in parts)
            except ValueError: raise ValueError(f"{loc}: '{val}' is not a valid allele pair")
            qy[loc] = (g[0], g[1])
        return qy
    def api_search(self, m, q):
        s, u, dek = self.need("search", "POST"); a = self.app; d = self._json()
        mode = d.get("mode", "high"); mn = int(d.get("min_loci", 8)); mis = int(d.get("mismatches", 0))
        if mode not in ("high", "moderate") or not (0 <= mis <= 4) or not (4 <= mn <= 30): raise ValueError("Search settings out of range.")
        qy = self._parse_query(d)
        scope = d.get("scope", "extended")
        if scope not in ("codis", "extended"): raise ValueError("Search scope must be 'codis' or 'extended'.")
        ignored = []
        if scope == "codis":                              # CODIS way: the core loci (and Amelogenin) only, whatever else was typed
            c0 = sqlite3.connect(a.dbpath); core = {r[0] for r in c0.execute("SELECT name FROM locus WHERE is_core=1")}; c0.close()
            ignored = sorted(k for k in qy if k != "Amelogenin" and k not in core)
            qy = {k: v for k, v in qy.items() if k == "Amelogenin" or k in core}
            if not any(k != "Amelogenin" for k in qy): raise ValueError("CODIS scope: enter at least one CODIS core locus.")
        with a.lock:
            os.environ["DNA_APP_USER"] = u["username"]
            rows, info = eng.sqlite_search(a.dbpath, qy, mode=mode, min_loci=mn, mismatches=mis, limit=200)
            info["scope"] = scope; info["ignored"] = ignored
            stats = {}
            pop = d.get("population")
            if pop and rows:
                try: stats = eng.match_statistics(a.dbpath, [r[0] for r in rows], {k: v for k, v in qy.items() if k != "Amelogenin"}, pop)
                except (ValueError, KeyError): stats = {}
        self.aud(u, dek, "SEARCH", f"{d.get('kind') or 'autosomal'} [{scope}] {mode}, {len(qy)} loci, mismatches {mis}: {len(rows)} results")
        out = [{"code": r[0], "category": r[1], "kit": r[2], "compared": r[3], "identical": r[4], "shared": r[5],
                "rmp": (stats.get(r[0]) or (None,))[0], "lr": (stats.get(r[0]) or (None, None))[1]} for r in rows]
        return self._send(200, j({"rows": out, "info": info, "query_loci": len(qy)}))
    def api_search_ystr(self, m, q):
        s, u, dek = self.need("search", "POST"); a = self.app; d = self._json()
        query = eng.ystr_normalize([(k, v) for k, v in (d.get("markers") or {}).items() if (v or "").strip()])
        if not query: raise ValueError("Enter at least one Y-STR value.")
        scope = d.get("scope", "extended")
        if scope not in ("codis", "extended"): raise ValueError("Search scope must be 'codis' or 'extended'.")
        ignored = []
        if scope == "codis":                              # CODIS way: only the markers the CODIS export carries
            allowed = set(codis_y_markers(a.dbpath)); ignored = sorted(k for k in query if k not in allowed)
            query = {k: v for k, v in query.items() if k in allowed}
            if not query: raise ValueError("CODIS scope: none of the entered markers is in the CODIS Y-STR marker set (see Settings).")
        with a.lock:
            os.environ["DNA_APP_USER"] = u["username"]
            rows, info = eng.ystr_search(a.dbpath, query, int(d.get("mismatches", 0)), int(d.get("min_loci", 1)), 200)
            info["scope"] = scope; info["ignored"] = ignored
            freq = eng.ystr_frequency(a.dbpath, query) if info["query_loci"] else None
        self.aud(u, dek, "SEARCH", f"Y-STR [{scope}] {len(query)} markers: {info['total']} results")
        return self._send(200, j({"rows": [{"code": r[0], "kit": r[1], "compared": r[2], "identical": r[3]} for r in rows], "info": info, "freq": freq}))
    def api_loci(self, m, q):
        s, u, dek = self.need("view_deid"); c = sqlite3.connect(self.app.dbpath)
        out = {"loci": [r[0] for r in c.execute("SELECT name FROM locus WHERE name!='Amelogenin' ORDER BY locus_id")],
               "ystr": [m for m, _c, _x in eng.YSTR_LOCI], "core": [r[0] for r in c.execute("SELECT name FROM locus WHERE is_core=1 ORDER BY locus_id")],
               "codis_ystr": codis_y_markers(self.app.dbpath),
               "populations": [r[0] for r in c.execute("SELECT name FROM population")]}
        c.close(); return self._send(200, j(out))
    def api_population_build(self, m, q):
        s, u, dek = self.need("stats", "POST"); d = self._json()
        if not sec.allowed(u["role"], "edit"): raise PermissionError("Your role is not permitted to do that.")
        name = (d.get("name") or "Laboratory database").strip()[:60]
        with self.app.lock: n, k = eng.build_allele_frequencies(self.app.dbpath, name, bool(d.get("all_profiles")))
        self.aud(u, dek, "STATS_POPULATION", f"{name}: {n} individuals"); return self._send(200, j({"n": n, "alleles": k}))

    # ------------------------------------------------------------------ hits
    def api_hits(self, m, q):
        s, u, dek = self.need("hits", m)
        c = sqlite3.connect(self.app.dbpath); c.row_factory = sqlite3.Row
        try:
            if m == "POST":
                d = self._json(); hid = gv_db.create_hit(c, u["username"], d.get("kind"), (d.get("query_label") or "")[:120], d.get("code", ""), d.get("compared"), d.get("identical"), d.get("shared"), d.get("rmp"), d.get("lr"), (d.get("note") or "")[:500])
                self.aud(u, dek, "HIT_CREATED", f"#{hid} {d.get('kind')} {d.get('code')}"); return self._send(200, j({"hit_id": hid}))
            rows = [dict(r) for r in c.execute("SELECT * FROM gv_hit ORDER BY hit_id DESC LIMIT 500")]
            return self._send(200, j({"rows": rows, "flow": gv_db.HIT_FLOW, "kinds": gv_db.HIT_KINDS}))
        finally: c.close()
    def api_hit_move(self, m, q):
        s, u, dek = self.need("hits", "POST"); d = self._json(); c = sqlite3.connect(self.app.dbpath)
        try: gv_db.move_hit(c, int(d.get("hit_id")), d.get("status"), u["username"], u["role"], d.get("note", ""))
        finally: c.close()
        self.aud(u, dek, "HIT_STATUS", f"#{d.get('hit_id')} -> {d.get('status')}"); return self._send(200, j({"ok": True}))
    def api_hit_history(self, m, q):
        s, u, dek = self.need("hits"); c = sqlite3.connect(self.app.dbpath)
        rows = c.execute("SELECT ts,user,from_status,to_status,note FROM gv_hit_event WHERE hit_id=? ORDER BY event_id", (int(q.get("id", 0)),)).fetchall(); c.close()
        return self._send(200, j({"rows": rows}))

    # ------------------------------------------------------------------ profiles
    def api_profiles(self, m, q):
        s, u, dek = self.need("view_deid"); c = sqlite3.connect(self.app.dbpath); full = sec.allowed(u["role"], "view_full")
        off = max(0, int(q.get("offset", 0))); where, args = [], []
        words = [w.lower() for w in (q.get("q") or "").replace("%", "").split()]
        if full:
            expr = ("LOWER(COALESCE(p.profile_ref,'')||' '||COALESCE(p.specimen_id,'')||' '||COALESCE(p.person_source_id,'')||' '||COALESCE(p.exhibit_no,'')||' '||COALESCE(p.specimen_category,'')||' '||"
                    "COALESCE(p.kit,'')||' '||COALESCE(p.sample_type,'')||' '||COALESCE(p.analyst,'')||' '||COALESCE(p.batch_run_id,'')||' '||COALESCE(p.remarks,'')||' '||COALESCE(p.record_status,'')||' '||"
                    "COALESCE(cr.lab_case_no,'')||' '||COALESCE(cr.fir_no,'')||' '||COALESCE(cr.requisition_ref_no,'')||' '||COALESCE(cr.forwarding_authority,'')||' '||COALESCE(cr.sections_of_law,'')||' '||"
                    "COALESCE(cr.police_station,'')||' '||COALESCE(cr.district,'')||' '||COALESCE(cr.state,'')||' '||COALESCE(cr.case_type,''))")
        else: expr = "LOWER(COALESCE(p.specimen_id,'')||' '||COALESCE(p.specimen_category,'')||' '||COALESCE(p.kit,''))"
        for w in words: where.append(f"{expr} LIKE ?"); args.append(f"%{w}%")
        exact = {"category": "p.specimen_category", "kit": "p.kit", "status": "p.record_status", "sample_type": "p.sample_type"}
        if full: exact.update({"state": "cr.state", "district": "cr.district", "case_type": "cr.case_type"})
        for k, col in exact.items():
            if q.get(k): where.append(f"LOWER({col}) LIKE ?"); args.append("%" + q[k].replace("%", "").lower() + "%")
        if full:
            for k, col in (("police_station", "cr.police_station"), ("fir_no", "cr.fir_no"), ("lab_case_no", "cr.lab_case_no"), ("person_id", "p.person_source_id")):
                if q.get(k): where.append(f"LOWER({col}) LIKE ?"); args.append("%" + q[k].replace("%", "").lower() + "%")
        for k, op in (("date_from", ">="), ("date_to", "<=")):
            v = (q.get(k) or "").strip()
            if v:
                if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", v): raise ValueError("Dates must be YYYY-MM-DD.")
                where.append(f"substr(COALESCE(p.analysis_date, p.entry_date),1,10) {op} ?"); args.append(v)
        W = ("WHERE " + " AND ".join(where)) if where else ""
        frm = "FROM profile p LEFT JOIN case_record cr ON cr.case_id=p.case_id"
        total = c.execute(f"SELECT COUNT(*) {frm} {W}", args).fetchone()[0]
        cols = "p.specimen_id, p.specimen_category, p.index_group, p.kit, p.sex, p.loci_typed, p.record_status, p.entry_date" + (", p.profile_ref, cr.fir_no, cr.police_station, cr.state, cr.lab_case_no, cr.case_type, p.analysis_date" if full else "")
        rows = c.execute(f"SELECT {cols} {frm} {W} ORDER BY p.profile_id DESC LIMIT 100 OFFSET ?", args + [off]).fetchall()
        c.close()
        if any(q.get(k) for k in ("state", "district", "police_station", "fir_no", "lab_case_no", "person_id", "case_type")) or words: self.aud(u, dek, "PROFILE_SEARCH", f"{total} found")
        return self._send(200, j({"rows": rows, "total": total, "full": full}))
    def api_profile_fields(self, m, q):
        s, u, dek = self.need("import"); a = self.app
        with a.lock:
            st = a.get_store(dek); R = st.rules
            return self._send(200, j({"case": [c["header"] for c in R.case if c["header"] not in ("Profile ID", "Data Entered By", "Entry Date", "Profile Type", "Y-indel", "DYS/Y-STR", "X-STR", "Record Status") and not c["header"].endswith("Review Date")],
                                      "lists": {k: R.lists.get(k, []) for k in ("Profile Category", "Sample Type", "Case Type", "Kit/Method", "State", "Instrument", "Analysis Software")},
                                      "loci": [{"name": L["name"], "core": L["name"] in R.core} for L in R.loci]}))
    def api_profile_add(self, m, q):
        s, u, dek = self.need("import", "POST"); a = self.app; d = self._json()
        case = {k: str(v).strip() for k, v in (d.get("case") or {}).items() if v not in (None, "") and str(v).strip()}
        with a.lock:
            st = a.get_store(dek); os.environ["DNA_APP_USER"] = u["username"]; R = st.rules
            known = {c["header"] for c in R.case}
            bad = [k for k in case if k not in known]
            if bad: raise ValueError("Unknown field: " + ", ".join(bad))
            rec = eng.Record("manual entry", 1); rec.layout = "entered on screen"; rec.case.update(case)
            if d.get("ystr"): rec.case["DYS/Y-STR"] = str(d["ystr"]).strip()
            names = {eng.norm(n): L["name"] for L in R.loci for n in L["names"] + [L["name"]]}
            for loc, val in (d.get("alleles") or {}).items():
                key = names.get(eng.norm(loc)); val = (val or "").replace("/", ",").replace(" ", "")
                if not key: raise ValueError(f"Unknown locus: {loc}")
                if not val: continue
                parts = [x for x in val.split(",") if x]
                if len(parts) == 1: parts = parts * 2
                if len(parts) != 2: raise ValueError(f"{loc}: enter two alleles, for example 12,14")
                rec.alleles[key] = eng.parse_locus(key, "2col", parts[0], parts[1], False)
            rec.alltext = " ".join(case.values())
            res = eng.evaluate(st, [rec], {})
            r = res[0]
            if r["status"] not in ("Ready", "Incomplete"):
                raise ValueError(f"Not added ({r['status']}): " + "; ".join(r["issues"] + r["warnings"]))
            self._auto_backup()
            n, _ = eng.commit_sqlite(st, res, include_review=False, include_incomplete=True, user=u["username"], source="manual entry")
        code = r.get("codes", ("", ""))[1]
        self.aud(u, dek, "PROFILE_ADD", f"{code} status {r['status']}")
        return self._send(200, j({"added": n, "status": r["status"], "code": code, "warnings": r["warnings"] + (["Incomplete: " + "; ".join(r["issues"])] if r["issues"] else [])}))
    def api_profile(self, m, q):
        s, u, dek = self.need("view_deid"); a = self.app; code = q.get("code", "")
        with a.lock:
            c = sqlite3.connect(a.dbpath)
            r = c.execute("SELECT profile_id, specimen_id, specimen_category, index_group, profile_type, kit, sex, loci_typed, record_status, entry_date, ystr_text, retention_until FROM profile WHERE specimen_id=? OR profile_ref=?", (code, code)).fetchone()
            if not r: raise ValueError("Profile not found.")
            g = c.execute("SELECT l.name, a.a1, a.a2 FROM allele a JOIN locus l USING(locus_id) WHERE a.profile_id=? ORDER BY l.locus_id", (r[0],)).fetchall()
            out = {"code": r[1], "category": r[2], "index": r[3], "type": r[4], "kit": r[5], "sex": r[6], "loci": r[7], "status": r[8], "entry": r[9], "ystr": r[10], "retention": r[11],
                   "genotype": [[n, eng.fmt_num(x / 10.0), eng.fmt_num(y / 10.0)] for n, x, y in g]}
            if sec.allowed(u["role"], "view_full"):
                f = c.execute("SELECT p.profile_ref, p.identifiable_code, p.person_source_id, cr.lab_case_no, cr.fir_no, cr.police_station, cr.district, cr.state FROM profile p LEFT JOIN case_record cr ON cr.case_id=p.case_id WHERE p.profile_id=?", (r[0],)).fetchone()
                out["identity"] = dict(zip(["profile_ref", "identifiable_code", "person_source_id", "case_no", "fir_no", "police_station", "district", "state"], f))
                self.aud(u, None, "VIEW_IDENTITY", f"{r[1]}")
            c.close()
        return self._send(200, j(out))
    def api_expunge(self, m, q):
        s, u, dek = self.need("retention", "POST"); d = self._json(); c = sqlite3.connect(self.app.dbpath)
        try: gv_db.expunge(c, d.get("ref", ""), d.get("reason", ""), u["username"], bool(d.get("purge")))
        finally: c.close()
        self.app.reset_store(); self.aud(u, dek, "EXPUNGE", f"{d.get('ref')} purge={bool(d.get('purge'))}: {d.get('reason','')[:80]}"); return self._send(200, j({"ok": True}))
    def api_retention(self, m, q):
        s, u, dek = self.need("retention", m); c = sqlite3.connect(self.app.dbpath)
        try:
            if m == "POST":
                d = self._json(); c.execute("DELETE FROM gv_retention")
                for k, v in (d.get("policy") or {}).items():
                    if str(v).strip().isdigit(): c.execute("INSERT INTO gv_retention VALUES (?,?)", (k, int(v)))
                c.commit(); self.aud(u, dek, "RETENTION_POLICY", json.dumps(d.get("policy"))[:200])
            pol, due = gv_db.retention_report(c)
            cats = [r[0] for r in c.execute("SELECT category FROM ref_category ORDER BY 1")]
            return self._send(200, j({"policy": pol, "due": due[:300], "categories": cats}))
        finally: c.close()

    # ------------------------------------------------------------------ kits / reference
    def api_kits(self, m, q):
        s, u, dek = self.need("view_deid", m); c = sqlite3.connect(self.app.dbpath)
        try:
            if m == "POST":
                if not sec.allowed(u["role"], "settings"): raise PermissionError("Your role is not permitted to do that.")
                d = self._json(); unk = gv_kits.add_custom_kit(c, d.get("name"), d.get("vendor", ""), d.get("kind", ""), d.get("autosomal", []), d.get("other", []), d.get("source", ""))
                self.app.reset_store(); self.aud(u, dek, "KIT_ADDED", d.get("name", "")); return self._send(200, j({"ok": True, "ignored": unk}))
            rows = [dict(zip(["kit", "vendor", "kind", "n", "core", "verified", "source", "custom", "other"], r)) for r in
                    c.execute("SELECT kit, vendor, kind, n_autosomal, core_covered, verified, source, custom, other_markers FROM kit_catalogue ORDER BY custom, rowid")]
            return self._send(200, j({"rows": rows, "universe": gv_kits.AUTOSOMAL_UNIVERSE}))
        finally: c.close()

    # ------------------------------------------------------------------ audit / admin
    def api_audit(self, m, q):
        s, u, dek = self.need("audit"); v = self.app.vault()
        out = {"rows": v.recent_audit(300, q.get("user") or None, q.get("action") or None)}
        if q.get("verify"): out["verify"] = v.verify_audit(dek); self.aud(u, dek, "AUDIT_VERIFIED", json.dumps(out["verify"]["ok"]))
        return self._send(200, j(out))
    def api_users(self, m, q):
        s, u, dek = self.need("users", m); v = self.app.vault()
        if m == "POST":
            d = self._json(); act = d.get("action")
            if act == "add": v.add_user(u, d["username"], d.get("full_name", ""), d.get("role"), d.get("password", ""), dek)
            else:
                v.update_user(u, d["username"], role=d.get("role"), active=d.get("active"), reset_password=d.get("password") or None, dek=dek)
                if d.get("active") is False or d.get("password"): self.app.sessions.drop_user(d["username"])
            return self._send(200, j({"ok": True}))
        return self._send(200, j({"rows": v.list_users(), "roles": sec.ROLES}))
    def api_health(self, m, q):
        s, u, dek = self.need("backup"); 
        with self.app.lock: r = gv_db.health_check(self.app.dbpath, dek)
        self.aud(u, dek, "HEALTH_CHECK", f"ok={r['ok']}"); return self._send(200, j(r))
    def api_backup(self, m, q):
        s, u, dek = self.need("backup", "POST"); d = self._json()
        with self.app.lock: blob, digest = gv_db.make_backup(self.app.dbpath, d.get("passphrase", ""))
        self.aud(u, dek, "BACKUP", f"sha256(plain)={digest[:16]}")
        return self._send(200, blob, "application/octet-stream", [("Content-Disposition", f'attachment; filename="{os.path.basename(self.app.dbpath)}.{datetime.date.today()}.gvbak"'), ("X-SHA256", digest)])
    def api_export(self, m, q):
        kind = q.get("kind", "deid"); s, u, dek = self.need("export_identity" if kind == "identity" else "export_deid")
        with self.app.lock:
            if kind == "identity":
                t, n = gv_db.export_identity_csv(self.app.dbpath); files = {"identity_key.csv": t}
            else:
                t, n = gv_db.export_deidentified_csv(self.app.dbpath, only_approved=bool(q.get("approved"))); files = {"deidentified_profiles.csv": t}
        z = gv_db.zip_with_manifest(files); self.aud(u, dek, "EXPORT", f"{kind}: {n} rows")
        return self._send(200, z, "application/zip", [("Content-Disposition", f'attachment; filename="genovault_{kind}_{datetime.date.today()}.zip"')])
    def api_settings(self, m, q):
        s, u, dek = self.need("view_deid", m); c = sqlite3.connect(self.app.dbpath)
        try:
            if m == "POST":
                if not sec.allowed(u["role"], "settings"): raise PermissionError("Your role is not permitted to do that.")
                d = self._json()
                for k, lo, hi in (("theta", 0, 0.1), ("session_idle_min", 2, 120), ("min_dup_loci", 4, 30)):
                    if k in d:
                        v = float(d[k]); 
                        if not lo <= v <= hi: raise ValueError(f"{k} must be between {lo} and {hi}.")
                        c.execute("INSERT OR REPLACE INTO config VALUES (?,?)", (k if k != "theta" else "stats_theta", str(d[k])))
                if "codis_ystr_markers" in d:
                    names = [x.strip() for x in str(d["codis_ystr_markers"]).replace(";", ",").split(",") if x.strip()]
                    valid = {m for m, _c, _x in eng.YSTR_LOCI}
                    bad = [x for x in names if x not in valid]
                    if bad or not names: raise ValueError("CODIS Y-STR marker set: unknown marker(s) " + ", ".join(bad or ["(empty)"]))
                    c.execute("INSERT OR REPLACE INTO config VALUES ('codis_ystr_markers', ?)", (",".join(names),))
                if d.get("jurisdiction") in gv_db.JURISDICTIONS: gv_db.apply_jurisdiction(c, d["jurisdiction"])
                c.commit(); self.app.reset_store(); self.aud(u, dek, "SETTINGS", json.dumps(d)[:200])
                if "session_idle_min" in d: self.app.sessions.idle = float(d["session_idle_min"]) * 60
            cfg = dict(c.execute("SELECT key,value FROM config WHERE key NOT LIKE 'code_key%' AND key!='app_user'").fetchall())
            return self._send(200, j({"config": cfg, "jurisdictions": list(gv_db.JURISDICTIONS)}))
        finally: c.close()

CODIS_Y_DEFAULT = ["DYF387S1", "DYS391", "DYS449", "DYS460", "DYS481", "DYS518", "DYS533", "DYS570", "DYS576", "DYS627"]   # marker set seen in one laboratory's CODIS Y-STR export - confirm against your instrument's CODISMarker file

def codis_y_markers(path):
    try:
        v = dict(sqlite3.connect(path).execute("SELECT key, value FROM config WHERE key='codis_ystr_markers'").fetchall()).get("codis_ystr_markers")
    except sqlite3.Error: v = None
    names = [x.strip() for x in (v or "").split(",") if x.strip()]
    return names or list(CODIS_Y_DEFAULT)

class Server(socketserver.ThreadingMixIn, http.server.HTTPServer):
    daemon_threads = True; allow_reuse_address = False

def main():
    ap = argparse.ArgumentParser(description="GenoVault - secure laboratory forensic DNA database")
    ap.add_argument("--port", type=int, default=8750); ap.add_argument("--db"); ap.add_argument("--no-browser", action="store_true")
    a = ap.parse_args()
    app = App(a.port); Handler.app = app
    if a.db: app.open_db(a.db)
    srv = Server(("127.0.0.1", a.port), Handler)
    url = f"http://127.0.0.1:{a.port}/"
    print(f"GenoVault {VERSION} running at {url}  (local only; press Ctrl+C to stop)")
    if not a.no_browser: threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try: srv.serve_forever()
    except KeyboardInterrupt: pass

if __name__ == "__main__": main()
