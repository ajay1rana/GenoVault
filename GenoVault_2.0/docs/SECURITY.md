# GenoVault security notes

## What is protected, and how
- **Passwords**: scrypt (N=2^15, r=8, p=1), random 16-byte salts; policy: 12+ characters, three of four character classes, not containing the user name.
- **Key hierarchy**: one random 256-bit data-encryption key (DEK). Each user (and the recovery key) holds a *slot* — the DEK sealed with AES-256-GCM under a key derived from that user's password. Changing a password re-seals the slot only. Disabling a user and dropping their sessions removes access.
- **Pseudonymisation keys** (used to derive de-identified codes) are stored AES-256-GCM-encrypted with a sub-key of the DEK (HKDF-SHA256). They are removed from the clear-text `config` table on upgrade.
- **Audit**: every row stores the SHA-256 of (previous hash, sequence, time, user, role, action, detail, IP). Sensitive actions add an HMAC seal keyed from the DEK and a checkpoint of the engine's own change log. Verification fails if a row is changed, removed or re-ordered. Database triggers block UPDATE/DELETE on the audit tables.
- **Backups and exports**: AES-256-GCM with a passphrase-derived key; authenticated, so tampering is detected on restore.
- **Web interface**: listens on 127.0.0.1 only; Host header allow-list (DNS-rebinding); per-session CSRF token on every state-changing request; HttpOnly + SameSite=Strict cookie; strict Content-Security-Policy; no third-party scripts; error details are not returned to the browser.

## What is NOT protected (read this)
1. **Genotype and case tables are plain SQLite.** Anyone who can read the file can read the data. Use full-disk encryption (BitLocker/LUKS/FileVault), restrict file permissions, and keep the machine physically controlled. Encrypting genotype columns would make the database unsearchable.
2. **An attacker with write access to the file** can delete the audit tables entirely or replace the whole database. The hash chain proves *internal consistency*, not that the file is the original; keep periodic off-line copies of the latest audit hash (shown by "Verify integrity") and of encrypted backups.
3. **No transport encryption** is needed on localhost; do **not** expose the port to a network. A multi-user server would need TLS, a reverse proxy and a different threat model.
4. **Sessions are held in memory**; restarting the program signs everyone out.
5. **Not a certified system.** No penetration test or third-party code audit has been performed.

## Recommended operating practice
Dedicated, patched workstation; named accounts only; two administrators; recovery key printed and stored in a safe; weekly encrypted backup tested by restore; monthly audit verification recorded in the quality system.
