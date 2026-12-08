"""GenoVault security layer (standard library + 'cryptography').

 * Local accounts with roles; passwords hashed with scrypt; lock-out after repeated failures; forced change of the first password.
 * Key slots (LUKS-style): one random 256-bit data-encryption key (DEK) is wrapped separately by every user's password and by a
   one-time recovery key.  The DEK protects the pseudonymisation secret keys, encrypted backups and signs the audit chain.
 * Tamper-evident audit chain: every event row is hash-chained (SHA-256) and periodically sealed with an HMAC keyed from the DEK.
 * Encrypted backups / exports: AES-256-GCM with a key derived from a passphrase with scrypt.
Genotype tables are NOT encrypted column-by-column (they must stay searchable); protect the database file itself with disk
encryption (BitLocker / FileVault / LUKS / VeraCrypt) and keep GenoVault bound to 127.0.0.1.
"""
import base64, datetime, hashlib, hmac, json, os, re, secrets, sqlite3, struct, threading, time

from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.hkdf import HKDF
from cryptography.hazmat.primitives import hashes

ROLES = ("admin", "analyst", "reviewer", "viewer")
# permission matrix -------------------------------------------------------------------------------------------------------------
PERMS = {
    "view_deid":       ("admin", "analyst", "reviewer", "viewer"),
    "search":          ("admin", "analyst", "reviewer", "viewer"),
    "stats":           ("admin", "analyst", "reviewer", "viewer"),
    "view_full":       ("admin", "analyst", "reviewer"),          # case / person details and identifiable codes
    "import":          ("admin", "analyst"),
    "edit":            ("admin", "analyst"),
    "review":          ("admin", "reviewer"),                      # technical / administrative review, hit verification
    "export_deid":     ("admin", "analyst", "reviewer"),
    "export_identity": ("admin",),
    "hits":            ("admin", "analyst", "reviewer"),
    "retention":       ("admin",),
    "users":           ("admin",),
    "settings":        ("admin",),
    "backup":          ("admin",),
    "audit":           ("admin", "reviewer"),
}
def allowed(role, perm): return role in PERMS.get(perm, ())

SCRYPT = dict(n=2 ** 15, r=8, p=1, dklen=32, maxmem=128 * 1024 * 1024)
MIN_PW = 12
COMMON = {"password1234", "passwordpassword", "123456789012", "qwertyuiopas", "administrator", "genovault1234", "welcome12345"}

def b64(b): return base64.b64encode(b).decode()
def unb64(s): return base64.b64decode(s.encode())
def now_iso(): return datetime.datetime.now().isoformat(timespec="seconds")
def kdf(password, salt): return hashlib.scrypt(password.encode("utf-8"), salt=salt, **SCRYPT)

def check_password_policy(pw, username=""):
    if len(pw) < MIN_PW: return f"Use at least {MIN_PW} characters."
    if username and username.lower() in pw.lower(): return "The password must not contain the user name."
    if pw.lower() in COMMON or len(set(pw)) < 5: return "That password is too easy to guess."
    classes = sum(bool(re.search(p, pw)) for p in (r"[a-z]", r"[A-Z]", r"\d", r"[^A-Za-z0-9]"))
    if classes < 3: return "Mix at least three of: lower case, upper case, digits, symbols."
    return None

def seal_dek(dek, secret, aad=b"gv-dek"):
    salt, nonce = os.urandom(16), os.urandom(12)
    return json.dumps({"s": b64(salt), "n": b64(nonce), "c": b64(AESGCM(kdf(secret, salt)).encrypt(nonce, dek, aad))})

def open_dek(blob, secret, aad=b"gv-dek"):
    d = json.loads(blob)
    return AESGCM(kdf(secret, unb64(d["s"]))).decrypt(unb64(d["n"]), unb64(d["c"]), aad)

def subkey(dek, label): return HKDF(algorithm=hashes.SHA256(), length=32, salt=None, info=label.encode()).derive(dek)

SCHEMA = """
CREATE TABLE IF NOT EXISTS gv_user(
    user_id INTEGER PRIMARY KEY, username TEXT NOT NULL UNIQUE COLLATE NOCASE, full_name TEXT, role TEXT NOT NULL CHECK(role IN ('admin','analyst','reviewer','viewer')),
    pw_salt TEXT NOT NULL, pw_hash TEXT NOT NULL, dek_slot TEXT NOT NULL,
    must_change INTEGER NOT NULL DEFAULT 1, active INTEGER NOT NULL DEFAULT 1, failed INTEGER NOT NULL DEFAULT 0, locked_until TEXT,
    created TEXT, last_login TEXT, pw_changed TEXT);
CREATE TABLE IF NOT EXISTS gv_vault(key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS gv_audit(
    seq INTEGER PRIMARY KEY, ts TEXT NOT NULL, user TEXT, role TEXT, action TEXT NOT NULL, detail TEXT, ip TEXT, prev_hash TEXT NOT NULL, hash TEXT NOT NULL);
CREATE TRIGGER IF NOT EXISTS gv_audit_no_update BEFORE UPDATE ON gv_audit BEGIN SELECT RAISE(ABORT, 'audit chain is append-only'); END;
CREATE TRIGGER IF NOT EXISTS gv_audit_no_delete BEFORE DELETE ON gv_audit BEGIN SELECT RAISE(ABORT, 'audit chain is append-only'); END;
CREATE TRIGGER IF NOT EXISTS audit_log_no_update BEFORE UPDATE ON audit_log BEGIN SELECT RAISE(ABORT, 'audit log is append-only'); END;
CREATE TRIGGER IF NOT EXISTS audit_log_no_delete BEFORE DELETE ON audit_log BEGIN SELECT RAISE(ABORT, 'audit log is append-only'); END;
"""
GENESIS = "0" * 64

class Vault:
    """All security state of one database file."""
    def __init__(self, path):
        self.path = path
        self._lock = threading.RLock()

    def con(self):
        c = sqlite3.connect(self.path, timeout=30); c.execute("PRAGMA foreign_keys=ON"); return c

    # ---------------------------------------------------------------- set-up
    def initialise(self, admin_user, admin_password, full_name="Administrator", move_code_keys=True):
        """Creates the security tables, the DEK, the first administrator and a recovery key (returned once)."""
        pol = check_password_policy(admin_password, admin_user)
        if pol: raise ValueError(pol)
        with self._lock:
            c = self.con()
            try:
                c.executescript(SCHEMA)
                if c.execute("SELECT 1 FROM gv_user LIMIT 1").fetchone(): raise RuntimeError("This database already has users.")
                dek = os.urandom(32)
                recovery = "-".join(base64.b32encode(os.urandom(15)).decode().rstrip("=")[i:i + 5] for i in range(0, 24, 5))
                c.execute("INSERT OR REPLACE INTO gv_vault VALUES ('recovery_slot', ?)", (seal_dek(dek, recovery.replace("-", ""), b"gv-recovery"),))
                c.execute("INSERT OR REPLACE INTO gv_vault VALUES ('created', ?)", (now_iso(),))
                self._insert_user(c, admin_user, admin_password, "admin", full_name, dek, must_change=0)
                if move_code_keys: self._protect_code_keys(c, dek)
                c.commit()
            finally:
                c.close()
            self.audit("VAULT_CREATED", None, "admin", f"first administrator '{admin_user}'", dek=dek)
        return recovery

    def _insert_user(self, c, username, password, role, full_name, dek, must_change=1):
        salt = os.urandom(16)
        c.execute("""INSERT INTO gv_user(username, full_name, role, pw_salt, pw_hash, dek_slot, must_change, created, pw_changed) VALUES (?,?,?,?,?,?,?,?,?)""",
                  (username, full_name, role, b64(salt), b64(kdf(password, salt)), seal_dek(dek, password), must_change, now_iso(), now_iso()))

    def _protect_code_keys(self, c, dek):
        """Moves the six pseudonymisation keys out of the clear-text config table into AES-GCM protected storage."""
        cfg = dict(c.execute("SELECT key, value FROM config"))
        keys = [cfg.get(f"code_key_{i}") for i in range(1, 7)]
        if all(k not in (None, "") for k in keys):
            nonce = os.urandom(12)
            blob = AESGCM(subkey(dek, "code-keys")).encrypt(nonce, json.dumps([int(k) for k in keys]).encode(), b"gv-codekeys")
            c.execute("INSERT OR REPLACE INTO gv_vault VALUES ('code_keys', ?)", (json.dumps({"n": b64(nonce), "c": b64(blob)}),))
            for i in range(1, 7): c.execute("DELETE FROM config WHERE key=?", (f"code_key_{i}",))
        c.execute("INSERT OR REPLACE INTO config VALUES ('keys_protected','1')")

    def is_initialised(self):
        try:
            c = self.con()
            try: return c.execute("SELECT COUNT(*) FROM gv_user").fetchone()[0] > 0
            finally: c.close()
        except sqlite3.Error: return False

    # ---------------------------------------------------------------- keys
    def code_keys(self, dek):
        c = self.con()
        try:
            r = c.execute("SELECT value FROM gv_vault WHERE key='code_keys'").fetchone()
            if not r: return None
            d = json.loads(r[0])
            return json.loads(AESGCM(subkey(dek, "code-keys")).decrypt(unb64(d["n"]), unb64(d["c"]), b"gv-codekeys"))
        finally: c.close()

    # ---------------------------------------------------------------- authentication
    def authenticate(self, username, password, ip=""):
        """Returns (user dict, dek) or raises PermissionError with a safe message."""
        with self._lock:
            c = self.con()
            try:
                r = c.execute("SELECT user_id, username, full_name, role, pw_salt, pw_hash, dek_slot, must_change, active, failed, locked_until FROM gv_user WHERE username=?", (username,)).fetchone()
                dummy = os.urandom(16)
                if not r:
                    kdf(password, dummy)                                    # constant-ish time for unknown users
                    self.audit("LOGIN_FAILED", username, None, "unknown user", ip=ip); raise PermissionError("Invalid user name or password.")
                uid, uname, fname, role, salt, ph, slot, must, active, failed, locked = r
                if not active: self.audit("LOGIN_FAILED", uname, role, "account disabled", ip=ip); raise PermissionError("This account is disabled.")
                if locked and locked > now_iso():
                    self.audit("LOGIN_BLOCKED", uname, role, f"locked until {locked}", ip=ip); raise PermissionError(f"Account locked until {locked.replace('T', ' ')}.")
                ok = hmac.compare_digest(unb64(ph), kdf(password, unb64(salt)))
                if not ok:
                    failed += 1
                    lock = (datetime.datetime.now() + datetime.timedelta(minutes=15)).isoformat(timespec="seconds") if failed >= 5 else None
                    c.execute("UPDATE gv_user SET failed=?, locked_until=? WHERE user_id=?", (0 if lock else failed, lock, uid)); c.commit()
                    self.audit("LOGIN_FAILED", uname, role, f"bad password ({failed}/5)" + (" - account locked 15 min" if lock else ""), ip=ip)
                    raise PermissionError("Invalid user name or password.")
                dek = open_dek(slot, password)
                c.execute("UPDATE gv_user SET failed=0, locked_until=NULL, last_login=? WHERE user_id=?", (now_iso(), uid)); c.commit()
                self.audit("LOGIN", uname, role, "", ip=ip, dek=dek)
                return {"user_id": uid, "username": uname, "full_name": fname, "role": role, "must_change": bool(must)}, dek
            finally: c.close()

    def change_password(self, username, old, new, dek):
        pol = check_password_policy(new, username)
        if pol: raise ValueError(pol)
        if new == old: raise ValueError("Choose a different password.")
        with self._lock:
            c = self.con()
            try:
                r = c.execute("SELECT pw_salt, pw_hash, role FROM gv_user WHERE username=?", (username,)).fetchone()
                if not r or not hmac.compare_digest(unb64(r[1]), kdf(old, unb64(r[0]))): raise PermissionError("Current password is wrong.")
                salt = os.urandom(16)
                c.execute("UPDATE gv_user SET pw_salt=?, pw_hash=?, dek_slot=?, must_change=0, pw_changed=? WHERE username=?",
                          (b64(salt), b64(kdf(new, salt)), seal_dek(dek, new), now_iso(), username)); c.commit()
                self.audit("PASSWORD_CHANGED", username, r[2], "", dek=dek)
            finally: c.close()

    def recover(self, recovery_key, username, new_password):
        """Lost every administrator password: the recovery key unlocks the DEK and sets a new password for an existing administrator."""
        pol = check_password_policy(new_password, username)
        if pol: raise ValueError(pol)
        c = self.con()
        try:
            r = c.execute("SELECT value FROM gv_vault WHERE key='recovery_slot'").fetchone()
            u = c.execute("SELECT role FROM gv_user WHERE username=?", (username,)).fetchone()
            if not r or not u or u[0] != "admin": raise PermissionError("Recovery needs the user name of an administrator.")
            try: dek = open_dek(r[0], recovery_key.replace("-", "").replace(" ", "").upper(), b"gv-recovery")
            except Exception: self.audit("RECOVERY_FAILED", username, "admin", ""); raise PermissionError("Recovery key not accepted.")
            salt = os.urandom(16)
            c.execute("UPDATE gv_user SET pw_salt=?, pw_hash=?, dek_slot=?, must_change=0, failed=0, locked_until=NULL, active=1, pw_changed=? WHERE username=?",
                      (b64(salt), b64(kdf(new_password, salt)), seal_dek(dek, new_password), now_iso(), username)); c.commit()
            self.audit("RECOVERY_USED", username, "admin", "password reset with the recovery key", dek=dek)
        finally: c.close()

    # ---------------------------------------------------------------- user administration (admin session supplies the DEK)
    def list_users(self):
        c = self.con()
        try:
            return [dict(zip(("user_id", "username", "full_name", "role", "active", "must_change", "last_login", "locked_until"), r))
                    for r in c.execute("SELECT user_id, username, full_name, role, active, must_change, last_login, locked_until FROM gv_user ORDER BY username")]
        finally: c.close()

    def add_user(self, actor, username, full_name, role, temp_password, dek):
        if role not in ROLES: raise ValueError("Unknown role.")
        if not re.match(r"^[A-Za-z0-9_.-]{3,32}$", username): raise ValueError("User name: 3-32 letters, digits, . _ -")
        pol = check_password_policy(temp_password, username)
        if pol: raise ValueError("Temporary password: " + pol)
        c = self.con()
        try:
            self._insert_user(c, username, temp_password, role, full_name, dek, must_change=1); c.commit()
        except sqlite3.IntegrityError: raise ValueError("That user name already exists.")
        finally: c.close()
        self.audit("USER_ADDED", actor["username"], actor["role"], f"{username} as {role}", dek=dek)

    def update_user(self, actor, username, role=None, active=None, reset_password=None, dek=None):
        c = self.con()
        try:
            r = c.execute("SELECT role, active FROM gv_user WHERE username=?", (username,)).fetchone()
            if not r: raise ValueError("No such user.")
            if username.lower() == actor["username"].lower() and (active is False or (role and role != "admin")):
                raise ValueError("You cannot disable or demote your own account.")
            if (active is False or (role and role != "admin")) and r[0] == "admin":
                if c.execute("SELECT COUNT(*) FROM gv_user WHERE role='admin' AND active=1").fetchone()[0] <= 1: raise ValueError("At least one active administrator is required.")
            if role: c.execute("UPDATE gv_user SET role=? WHERE username=?", (role, username))
            if active is not None: c.execute("UPDATE gv_user SET active=?, failed=0, locked_until=NULL WHERE username=?", (1 if active else 0, username))
            if reset_password:
                pol = check_password_policy(reset_password, username)
                if pol: raise ValueError("Temporary password: " + pol)
                salt = os.urandom(16)
                c.execute("UPDATE gv_user SET pw_salt=?, pw_hash=?, dek_slot=?, must_change=1, failed=0, locked_until=NULL WHERE username=?",
                          (b64(salt), b64(kdf(reset_password, salt)), seal_dek(dek, reset_password), username))
            c.commit()
        finally: c.close()
        what = ", ".join(x for x in (f"role={role}" if role else "", f"active={active}" if active is not None else "", "password reset" if reset_password else "") if x)
        self.audit("USER_UPDATED", actor["username"], actor["role"], f"{username}: {what}", dek=dek)

    # ---------------------------------------------------------------- tamper-evident audit chain
    @staticmethod
    def _row_hash(prev, seq, ts, user, role, action, detail, ip):
        return hashlib.sha256("\x1f".join([prev, str(seq), ts, user or "", role or "", action, detail or "", ip or ""]).encode()).hexdigest()

    def audit(self, action, user, role, detail="", ip="", dek=None):
        with self._lock:
            c = self.con()
            try:
                c.execute("BEGIN IMMEDIATE")
                r = c.execute("SELECT seq, hash FROM gv_audit ORDER BY seq DESC LIMIT 1").fetchone()
                seq, prev = (r[0] + 1, r[1]) if r else (1, GENESIS)
                ts = now_iso(); h = self._row_hash(prev, seq, ts, user, role, action, detail, ip)
                c.execute("INSERT INTO gv_audit(seq, ts, user, role, action, detail, ip, prev_hash, hash) VALUES (?,?,?,?,?,?,?,?,?)", (seq, ts, user, role, action, detail, ip, prev, h))
                if dek is not None and action in ("LOGIN", "LOGOUT", "IMPORT", "EXPORT", "BACKUP", "EXPUNGE", "VAULT_CREATED", "SEAL_REQUEST", "HIT_STATUS", "PASSWORD_CHANGED", "USER_ADDED", "USER_UPDATED", "RECOVERY_USED"):
                    seq2 = seq + 1; ts2 = now_iso()
                    mac = hmac.new(subkey(dek, "audit-seal"), (h + str(seq2)).encode(), hashlib.sha256).hexdigest()
                    detail2 = f"seal of #{seq} | audit_log checkpoint {self._audit_log_checkpoint(c)} | hmac {mac}"
                    h2 = self._row_hash(h, seq2, ts2, "system", "", "SEAL", detail2, "")
                    c.execute("INSERT INTO gv_audit(seq, ts, user, role, action, detail, ip, prev_hash, hash) VALUES (?,?,?,?,?,?,?,?,?)", (seq2, ts2, "system", "", "SEAL", detail2, "", h, h2))
                c.commit()
            except Exception:
                c.rollback(); raise
            finally: c.close()

    @staticmethod
    def _audit_log_checkpoint(c):
        try:
            n, mx = c.execute("SELECT COUNT(*), COALESCE(MAX(audit_id),0) FROM audit_log").fetchone()
            h = hashlib.sha256()
            for r in c.execute("SELECT audit_id, ts, user, action, table_name, record_ref, field, old_value, new_value FROM audit_log ORDER BY audit_id"):
                h.update(repr(r).encode())
            return f"{n}:{mx}:{h.hexdigest()[:24]}"
        except sqlite3.Error: return "n/a"

    def verify_audit(self, dek=None):
        """Walks the chain; with a DEK also checks every HMAC seal. Returns dict(ok, rows, seals, problems)."""
        c = self.con(); problems = []; prev = GENESIS; n = seals = 0; last_seq = 0
        try:
            for seq, ts, user, role, action, detail, ip, ph, h in c.execute("SELECT seq, ts, user, role, action, detail, ip, prev_hash, hash FROM gv_audit ORDER BY seq"):
                n += 1
                if seq != last_seq + 1: problems.append(f"gap before #{seq}")
                last_seq = seq
                if ph != prev: problems.append(f"#{seq}: chain link broken")
                if self._row_hash(ph, seq, ts, user, role, action, detail, ip) != h: problems.append(f"#{seq}: row altered")
                if action == "SEAL" and dek is not None:
                    seals += 1
                    m = re.search(r"seal of #(\d+) .* hmac ([0-9a-f]{64})", detail or "")
                    if m:
                        tgt = c.execute("SELECT hash FROM gv_audit WHERE seq=?", (int(m.group(1)),)).fetchone()
                        exp = hmac.new(subkey(dek, "audit-seal"), ((tgt[0] if tgt else "") + str(seq)).encode(), hashlib.sha256).hexdigest()
                        if not hmac.compare_digest(exp, m.group(2)): problems.append(f"#{seq}: seal does not verify")
                prev = h
            cp = c.execute("SELECT detail FROM gv_audit WHERE action='SEAL' ORDER BY seq DESC LIMIT 1").fetchone()
            if cp:
                m = re.search(r"audit_log checkpoint (\d+):(\d+):([0-9a-f]+)", cp[0])
                if m:
                    cur = self._audit_log_checkpoint(c)
                    cn, cmx = int(m.group(1)), int(m.group(2))
                    # the profile-level audit_log may only have grown since the last seal: compare the sealed prefix
                    h2 = hashlib.sha256(); k = 0
                    for r in c.execute("SELECT audit_id, ts, user, action, table_name, record_ref, field, old_value, new_value FROM audit_log WHERE audit_id<=? ORDER BY audit_id", (cmx,)):
                        h2.update(repr(r).encode()); k += 1
                    if k != cn or h2.hexdigest()[:24] != m.group(3): problems.append("the profile audit_log differs from its last sealed checkpoint (rows removed or altered)")
            return {"ok": not problems, "rows": n, "seals": seals, "problems": problems[:20]}
        finally: c.close()

    def recent_audit(self, limit=200, user=None, action=None):
        c = self.con()
        try:
            q, a = "SELECT seq, ts, user, role, action, detail, ip FROM gv_audit", []
            cond = []
            if user: cond.append("user=?"); a.append(user)
            if action: cond.append("action=?"); a.append(action)
            if cond: q += " WHERE " + " AND ".join(cond)
            return c.execute(q + " ORDER BY seq DESC LIMIT ?", a + [limit]).fetchall()
        finally: c.close()

# ----------------------------------------------------------------- encrypted files (backups / exports)
MAGIC = b"GVENC1\x00"
def encrypt_bytes(data, passphrase):
    salt, nonce = os.urandom(16), os.urandom(12)
    return MAGIC + salt + nonce + AESGCM(kdf(passphrase, salt)).encrypt(nonce, data, MAGIC)

def decrypt_bytes(blob, passphrase):
    if not blob.startswith(MAGIC): raise ValueError("Not a GenoVault encrypted file.")
    salt, nonce, ct = blob[7:23], blob[23:35], blob[35:]
    try: return AESGCM(kdf(passphrase, salt)).decrypt(nonce, ct, MAGIC)
    except Exception: raise ValueError("Wrong passphrase or the file has been altered.")

def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""): h.update(chunk)
    return h.hexdigest()

# ----------------------------------------------------------------- sessions (memory only)
class Sessions:
    def __init__(self, idle=15 * 60, absolute=8 * 3600):
        self.idle, self.absolute, self.d, self.lock = idle, absolute, {}, threading.Lock()
    def create(self, user, dek, ip):
        tok, csrf = secrets.token_urlsafe(32), secrets.token_urlsafe(24)
        with self.lock: self.d[tok] = {"user": user, "dek": dek, "csrf": csrf, "ip": ip, "t0": time.time(), "last": time.time()}
        return tok, csrf
    def get(self, tok):
        with self.lock:
            s = self.d.get(tok)
            if not s: return None
            now = time.time()
            if now - s["last"] > self.idle or now - s["t0"] > self.absolute: self.d.pop(tok, None); return None
            s["last"] = now; return s
    def drop(self, tok):
        with self.lock: return self.d.pop(tok, None)
    def drop_user(self, username):
        with self.lock:
            for t in [t for t, s in self.d.items() if s["user"]["username"].lower() == username.lower()]: self.d.pop(t, None)

class RateLimiter:
    def __init__(self, limit=20, window=300): self.limit, self.window, self.h, self.lock = limit, window, {}, threading.Lock()
    def hit(self, key):
        now = time.time()
        with self.lock:
            q = [t for t in self.h.get(key, []) if now - t < self.window]; q.append(now); self.h[key] = q
            return len(q) <= self.limit
