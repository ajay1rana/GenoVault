# GenoVault 2.0.0

Open-source, single-laboratory forensic DNA database (Python + SQLite) with a browser interface served only on the local computer (127.0.0.1).

## New in 2.0
- Encrypted key vault (scrypt + AES-256-GCM), user accounts and roles (admin, analyst, reviewer, viewer), account lockout, session timeout.
- Hash-chained, tamper-evident audit log; encrypted backups; pseudonymisation keys moved out of the clear-text config table.
- Dual-control hit workflow (Candidate -> Under verification -> Confirmed -> Reported -> Closed) with an append-only history.
- Retention report, expunge and purge.
- Two search scopes: CODIS (20 core loci + Amelogenin; configurable CODIS Y-STR marker set) and Extended (every locus or marker entered).
- Catalogue of current kits (VersaPlex 27PY is flagged unverified), custom kits, jurisdiction profiles, GeneMapper long-table import.
- One-sheet import template with synthetic rows (sample_data/GenoVault_Import_Template.xlsx).

## Verification
74 automated tests pass (52 end-to-end, 22 core), all with synthetic data. The import/search/statistics engine is unchanged from v1.0.1, whose synthetic validation is in the v1.0.1 supplementary folders.

## Limits
Not accredited and not forensically validated. Genotype tables are not column-encrypted (use full-disk encryption). No mixture interpretation. Single computer, single writer. No real personal or case data are included.

## Run
Python 3.9+. Windows: double-click `start_genovault.bat` (installs openpyxl and cryptography on first run). Linux/macOS: `./start_genovault.sh`. Demo: `python make_demo.py` (user demo_admin).

## Addition: CODIS XML and .dat import
New module gv_codis.py reads CODIS import XML and GeneMapper ID-X flat .dat files through the same quality control as Excel. Y-STR-only files are imported as Y-STR profiles. 62 end-to-end and 22 core tests pass. Suggested tag: v2.0.1.

## Addition: add-profile page and profile filters
New Add profile page (case details and alleles typed on screen, same quality control as import), Profiles filters (case fields, dates) and a simplest Excel template with case columns. 75 end-to-end and 22 core tests pass.
