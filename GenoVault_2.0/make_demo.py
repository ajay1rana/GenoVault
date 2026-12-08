"""Creates a DEMO database from the bundled synthetic workbook.  Demo user: demo_admin / Demo-Passw0rd-2026!  (never use these on real data)."""
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import gv_db, gv_security as sec, dna_import_app as eng
out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "GenoVault_demo.db")
rec = gv_db.create_vault(out, "DEMO", "demo_admin", "Demo-Passw0rd-2026!", "India")
u, dek = sec.Vault(out).authenticate("demo_admin", "Demo-Passw0rd-2026!"); st = gv_db.open_store(out, dek)
res = eng.evaluate(st, gv_db.read_any(os.path.join(HERE, "sample_data", "synthetic_import_450.xlsx"), st.rules), {"Analyst": "Demo Analyst", "Analysis Date": "2026-01-15"})
n, _ = eng.commit_sqlite(st, res, user="demo_admin", source="synthetic_import_450.xlsx")
print(f"Demo database written to {out} with {n} synthetic profiles.\nRecovery key (demo only): {rec}")
