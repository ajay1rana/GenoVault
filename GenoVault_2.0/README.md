# GenoVault 2.0 — secure laboratory forensic DNA database

A local, open, SQLite-based database for forensic DNA laboratories: import STR profiles from Excel or GeneMapper-style tables, search them (person-to-crime, crime-to-crime, missing-person/family, Y-STR), manage hits as investigative leads, apply retention and removal rules, and keep a tamper-evident audit trail.

**Scope.** GenoVault is a *laboratory-level* system. It is not a national DNA database and does not exchange data with CODIS, the Prüm network or Interpol. It has not been accredited or independently validated for casework; any laboratory must complete its own validation (ISO/IEC 17025) before operational use.

## Quick start
```
pip install -r requirements.txt        # openpyxl, cryptography
python genovault.py                    # opens http://127.0.0.1:8750 in your browser
python make_demo.py                    # optional: demo database from synthetic data
```
First screen: **New database** (choose jurisdiction, create the administrator — the one-time **recovery key** is displayed once; print it), **Open**, or **Upgrade v1.x** (copies an older GenoVault/“DNA Import” database to a new secured file; the original is never modified; pseudonymous codes stay identical).

## Features
| Area | What it does |
|---|---|
| Security | Accounts with four roles (admin, analyst, reviewer, viewer); scrypt password hashes; per-user key slots wrapping a 256-bit data key (AES-256-GCM) — password changes do not re-encrypt data; recovery key; 5-failure lock-out; idle/absolute session time-outs; CSRF tokens; localhost-only binding with Host-header check; pseudonymisation keys held encrypted in the vault, not in the clear-text config table |
| Audit | Append-only, hash-chained log with HMAC seals on sensitive actions; one-click verification detects edits, deletions and re-ordering; database triggers also block UPDATE/DELETE |
| Hit management | Candidate → Under verification → Confirmed → Reported → Closed. Confirmation requires a *different* reviewer and a note naming the independent confirmatory evidence. Every transition is stored in an append-only history |
| Searching | Exact whole-profile lookup (single indexed key), partial profiles with allowed mismatches, moderate-stringency (shared allele), Y-STR counting-method frequency with exact upper confidence limit; RMP (NRC II 4.2, θ-corrected) and LR for the loci shared with a hit |
| Imports | Excel workbooks (horizontal, vertical, two-column layouts), GeneMapper/OSIRIS long tables; duplicate and entry-error detection; automatic backup before every import |
| Kits | Editable catalogue (GlobalFiler, GlobalFiler IQC/Express, VeriFiler Plus, PowerPlex Fusion/Fusion 6C, VersaPlex 27PY, NGM SElect, PowerPlex ESI 17 Fast, Identifiler Plus, PowerPlex 16 HS); internal-quality-control marker columns are ignored; add your own kit |
| Retention | Per-category retention years, due-for-review list, removal with mandatory reason, optional irreversible purge of genotype and identifiers |
| International | Jurisdiction profiles (India, UK, US, EU generic, Other) set regions and terminology; index groups and categories are editable reference data |
| Operations | Encrypted backups (AES-256-GCM, passphrase), restore, health check (integrity, foreign keys, genotype-key consistency, audit chain), de-identified and identity-key exports with SHA-256 manifest |

## Honest limits
See `docs/SECURITY.md` and `docs/KITS.md`. In short: genotype tables are **not** column-encrypted (they must be searchable) — use full-disk encryption and an access-controlled computer; the app is single-user-at-a-time per database file, not a multi-site server; kit marker lists marked *confirm* must be checked against the manufacturer's current documentation.

## Tests
```
python tests/test_core.py <path to a v1.x synthetic database>
python tests/e2e_api.py  <folder with synthetic import_*.xlsx>
python tests/ui_shots.py <output folder>      # needs playwright
```

## Two ways of searching: CODIS and non-CODIS

Every search has a **scope** switch.

| Scope | Autosomal STR | Y-STR |
|---|---|---|
| **CODIS** | Amelogenin + the 20 core loci only. SE33, Penta D, Penta E, D6S1043 and any other locus you enter are ignored (and listed in the result), so the search is comparable with a profile exported from GeneMapper ID-X in CODIS format. RMP/LR use the core loci only. | Only the markers in the *CODIS Y-STR marker set* (Settings; default is the 10-marker set seen in one laboratory's export - set it to match your instrument's CODISMarker file). |
| **Extended (non-CODIS)** | Every locus you enter is compared, including SE33, Penta D, Penta E, D6S1043. Useful for near matches and relatives. | Every marker entered (up to the full 27 of Yfiler Plus when a genotypes-table export was imported). |

CODIS-format exports cannot carry the non-CODIS loci (GeneMapper ID-X drops markers missing from the CODISMarker file), so import a GeneMapper genotypes table as well when the extra loci are needed.

## Starting GenoVault on Windows

Double-click `start_genovault.bat` (Windows warns that the publisher is unknown because the file is not code-signed; choose Run). The first run installs the two required packages (`openpyxl`, `cryptography`) automatically and needs an internet connection. If you prefer to install them yourself, open Command Prompt in this folder and run `py -m pip install openpyxl cryptography`. Python 3.9 or newer is required.

## Importing CODIS XML and .dat files (new in 2.0.1)

GenoVault reads, besides Excel and GeneMapper long tables, the **CODIS import XML** (CODISImportFile schema) and the **CODIS flat .dat** files exported by GeneMapper ID-X. Use the Import page and choose the file.

* The kit comes from the start of the file name (`VFP_` VeriFiler Plus, `PP6_` PowerPlex Fusion 6C, `YFP_` Yfiler Plus, and a few others) or is inferred from the markers.
* These files carry no sample type, analyst, analysis date or case data. Fill in Sample type, Analyst and Analysis date on the Import page.
* The source specimen category is mapped to a GenoVault category (for example Suspect -> Accused, Forensic Partial -> Crime Scene) and the original is kept in Remarks.
* Mixtures and multi-allelic profiles (more than two alleles at a locus) are sent to Review. A locus with one allele is entered as homozygous and flagged, because it may be drop-out.
* A Yfiler (Y-STR only) file is imported as Y-STR-only profiles. A Y-STR record is joined to an autosomal profile only when both are in the same file and the sample names match.
* CODIS exports leave out markers that are not in the instrument's CODIS marker file, so those loci cannot be imported from them.
* XML with a DOCTYPE or entity declaration is refused.

Synthetic examples: `sample_data/VFP_synthetic_codis_demo.xml`, `.dat` and `YFP_synthetic_codis_demo.xml` (made by `tests/make_codis_samples.py`).

## Case details: adding, uploading and searching (2.0.1)

* **Upload:** `sample_data/GenoVault_Simple_Template.xlsx` is the simplest sheet: 13 case and sample columns (case no., FIR, station, district, state, case type, person ID, exhibit, category, sample type, kit, analyst, date), Amelogenin, the 20 core loci and an optional Y-STR column. Delete the two EXAMPLE rows. The 66-column template holds every case field.
* **Add profile page:** type one profile with all case details and alleles; it goes through the same quality control as an upload and is refused if it is a duplicate or breaks a rule.
* **Profiles page:** free-text search across the case fields, plus filters for category, kit, status, sample type, FIR, lab case no., police station, district, state, case type, person ID and an analysis-date range. Roles that see only de-identified data cannot filter or search on case details.
