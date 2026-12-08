"""Kit catalogue for GenoVault.  Marker content below was checked against manufacturer / NIST STRBase documents on 2026-12-08
(see 'source'); kits marked verified=0 were NOT re-checked and must be confirmed against the manufacturer's current documentation.
Use Reference data -> Add kit for any kit that is not listed (for example MPS panels or newer chemistries)."""
import json, sqlite3

CORE20 = ["D3S1358", "vWA", "D16S539", "CSF1PO", "TPOX", "D8S1179", "D21S11", "D18S51", "D5S818", "D13S317", "D7S820", "TH01",
          "D12S391", "D19S433", "FGA", "D2S1338", "D10S1248", "D22S1045", "D1S1656", "D2S441"]
CODIS13 = ["CSF1PO", "FGA", "TH01", "TPOX", "vWA", "D3S1358", "D5S818", "D7S820", "D8S1179", "D13S317", "D16S539", "D18S51", "D21S11"]
ESS12 = ["FGA", "TH01", "vWA", "D1S1656", "D2S441", "D3S1358", "D8S1179", "D10S1248", "D12S391", "D18S51", "D21S11", "D22S1045"]
NGM = ["D10S1248", "vWA", "D16S539", "D2S1338", "D8S1179", "D21S11", "D18S51", "D22S1045", "D19S433", "TH01", "FGA", "D2S441", "D3S1358", "D1S1656", "D12S391"]

# name, vendor, kind, autosomal loci, other markers, verified, source / note
AUTOSOMAL_KITS = [
    ("GlobalFiler", "Thermo Fisher", "6-dye", CORE20 + ["SE33"], ["Amelogenin", "DYS391", "Y-indel"], 1,
     "21 autosomal STR + Amelogenin + DYS391 + Y-indel (Thermo Fisher user guide MAN0029970)"),
    ("GlobalFiler IQC", "Thermo Fisher", "6-dye + internal quality control", CORE20 + ["SE33"], ["Amelogenin", "DYS391", "Y-indel", "IQCS", "IQCL"], 1,
     "as GlobalFiler plus two IQC markers (ignored on import)"),
    ("GlobalFiler Express", "Thermo Fisher", "6-dye, direct amplification", CORE20 + ["SE33"], ["Amelogenin", "DYS391", "Y-indel"], 1,
     "same locus content as GlobalFiler (Thermo Fisher)"),
    ("VeriFiler Plus", "Thermo Fisher", "6-dye + internal quality control", CORE20 + ["Penta D", "Penta E", "D6S1043"], ["Amelogenin", "Y-indel", "IQCS", "IQCL"], 1,
     "25 markers: 23 autosomal STR (expanded CODIS 20 + Penta D, Penta E, D6S1043) + 2 gender markers (Thermo Fisher)"),
    ("PowerPlex Fusion 6C", "Promega", "6-dye", CORE20 + ["SE33", "Penta D", "Penta E"], ["Amelogenin", "DYS391", "DYS570", "DYS576"], 1,
     "27 loci: 23 autosomal STR + Amelogenin + DYS391, DYS570, DYS576 (Promega TMD045)"),
    ("PowerPlex Fusion", "Promega", "5-dye", CORE20 + ["Penta D", "Penta E"], ["Amelogenin", "DYS391"], 1,
     "24 loci: expanded CODIS 20 + Penta D, Penta E + Amelogenin + DYS391 (Promega)"),
    ("VersaPlex 27PY", "Promega", "6-dye", CORE20 + ["Penta D", "Penta E", "D6S1043"], ["Amelogenin", "DYS391", "DYS570", "DYS576"], 0,
     "NOT re-checked: marker content carried over from GenoVault 1.x; confirm with Promega"),
    ("NGM SElect", "Thermo Fisher", "5-dye (ESS)", NGM + ["SE33"], ["Amelogenin"], 1,
     "ESS 12 + D2S1338, D19S433, D16S539 + SE33 (NIST STRBase kit comparison; Thermo Fisher locus guide)"),
    ("PowerPlex ESI 17 Fast", "Promega", "5-dye (ESS)", NGM + ["SE33"], ["Amelogenin"], 1,
     "same autosomal content as NGM SElect (NIST STRBase) - kit inference cannot tell the two apart; choose manually"),
    ("Identifiler Plus", "Thermo Fisher", "5-dye (legacy)", CODIS13 + ["D2S1338", "D19S433"], ["Amelogenin"], 1,
     "15 autosomal STR + Amelogenin (Thermo Fisher locus guide)"),
    ("PowerPlex 16 HS", "Promega", "4-dye (legacy)", CODIS13 + ["Penta D", "Penta E"], ["Amelogenin"], 1,
     "CODIS 13 + Penta D + Penta E + Amelogenin (Promega; NIST STRBase)"),
]
AUTOSOMAL_UNIVERSE = CORE20 + ["SE33", "Penta D", "Penta E", "D6S1043"]
OTHER_KIT = "Other / combined kits (specify in Remarks)"

def core_covered(loci): return sum(1 for l in CORE20 if l in loci)

CATALOGUE_SCHEMA = """
CREATE TABLE IF NOT EXISTS kit_catalogue(
    kit TEXT PRIMARY KEY, vendor TEXT, kind TEXT, autosomal_loci TEXT, other_markers TEXT, n_autosomal INTEGER, core_covered INTEGER,
    verified INTEGER NOT NULL DEFAULT 0, source TEXT, custom INTEGER NOT NULL DEFAULT 0, added TEXT);
"""

def apply_catalogue(con, keep_custom=True):
    """(Re)builds ref_kit / ref_kit_rule from the catalogue (built-in kits + custom kits already stored)."""
    con.executescript(CATALOGUE_SCHEMA)
    import datetime
    now = datetime.datetime.now().isoformat(timespec="seconds")
    for name, vendor, kind, loci, other, ver, src in AUTOSOMAL_KITS:
        con.execute("INSERT OR REPLACE INTO kit_catalogue(kit,vendor,kind,autosomal_loci,other_markers,n_autosomal,core_covered,verified,source,custom,added) VALUES (?,?,?,?,?,?,?,?,?,0,?)",
                    (name, vendor, kind, json.dumps(loci), json.dumps(other), len(loci), core_covered(loci), ver, src, now))
    if not keep_custom: con.execute("DELETE FROM kit_catalogue WHERE custom=1 AND kit NOT IN (%s)" % ",".join("?" * len(AUTOSOMAL_KITS)), [k[0] for k in AUTOSOMAL_KITS])
    kits = con.execute("SELECT kit, autosomal_loci, other_markers, core_covered FROM kit_catalogue ORDER BY custom, kit").fetchall()
    # keep the existing order (builder kits first, newest first) - simple and stable: newest chemistries on top
    order = ["GlobalFiler IQC", "GlobalFiler", "GlobalFiler Express", "VeriFiler Plus", "PowerPlex Fusion 6C", "PowerPlex Fusion", "VersaPlex 27PY",
             "NGM SElect", "PowerPlex ESI 17 Fast", "Identifiler Plus", "PowerPlex 16 HS"]
    kits.sort(key=lambda r: (order.index(r[0]) if r[0] in order else 100, r[0]))
    con.execute("DELETE FROM ref_kit"); con.execute("DELETE FROM ref_kit_rule")
    universe = list(AUTOSOMAL_UNIVERSE)
    for k, aj, oj, cov in kits:
        for l in json.loads(aj):
            if l not in universe: universe.append(l)
    for i, (k, aj, oj, cov) in enumerate(kits):
        loci = set(json.loads(aj)); other = json.loads(oj)
        con.execute("INSERT INTO ref_kit(ord, kit, core_loci_covered) VALUES (?,?,?)", (i, k, cov))
        for l in universe:
            if l in AUTOSOMAL_UNIVERSE or l in loci:                    # only loci the engine knows can be tested
                con.execute("INSERT INTO ref_kit_rule(kit, marker, rule) VALUES (?,?,?)", (k, l, "R" if l in loci else "X"))
        con.execute("INSERT INTO ref_kit_rule(kit, marker, rule) VALUES (?,?,?)", (k, "Y-indel", "R" if "Y-indel" in other else "X"))
    con.execute("INSERT INTO ref_kit(ord, kit, core_loci_covered) VALUES (?,?,20)", (len(kits), OTHER_KIT))
    # drop rules that do not discriminate (same on every kit): they cost nothing but clutter the reference table
    for m, in con.execute("SELECT marker FROM ref_kit_rule GROUP BY marker HAVING COUNT(DISTINCT rule)=1").fetchall():
        con.execute("DELETE FROM ref_kit_rule WHERE marker=?", (m,))
    con.commit()

def add_custom_kit(con, name, vendor, kind, autosomal, other, source=""):
    import datetime
    name = (name or "").strip()
    if not name or len(name) > 60: raise ValueError("Kit name required (max 60 characters).")
    unknown = [l for l in autosomal if l not in AUTOSOMAL_UNIVERSE]
    autosomal = [l for l in autosomal if l in AUTOSOMAL_UNIVERSE]
    if len(autosomal) < 8: raise ValueError("A kit needs at least 8 autosomal loci that GenoVault knows: " + ", ".join(AUTOSOMAL_UNIVERSE))
    con.executescript(CATALOGUE_SCHEMA)
    if con.execute("SELECT 1 FROM kit_catalogue WHERE kit=? AND custom=0", (name,)).fetchone(): raise ValueError("That is a built-in kit name.")
    con.execute("INSERT OR REPLACE INTO kit_catalogue(kit,vendor,kind,autosomal_loci,other_markers,n_autosomal,core_covered,verified,source,custom,added) VALUES (?,?,?,?,?,?,?,0,?,1,?)",
                (name, vendor, kind, json.dumps(autosomal), json.dumps(other), len(autosomal), core_covered(autosomal), source or "added by the laboratory",
                 datetime.datetime.now().isoformat(timespec="seconds")))
    apply_catalogue(con)
    return unknown

# Y-STR kit marker lists (kept as in 1.x: NIST STRBase / Thermo Fisher / Promega) -------------------------------------------------
YSTR_NOTE = "Y-STR kit lists carried over from GenoVault 1.x; Yfiler Plus 27 and PowerPlex Y23 content matches NIST STRBase (checked 2026-12-08)."
