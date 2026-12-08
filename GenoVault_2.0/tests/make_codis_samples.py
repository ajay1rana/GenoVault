"""Writes SYNTHETIC CODIS-format sample files (XML and flat .dat) for demonstration and tests. No real data."""
import os, random
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__))); OUT = os.path.join(HERE, "sample_data")
CORE = ["D3S1358","vWA","D16S539","CSF1PO","TPOX","D8S1179","D21S11","D18S51","D5S818","D13S317","D7S820","TH01","D12S391","D19S433","FGA","D2S1338","D10S1248","D22S1045","D1S1656","D2S441"]
RNG = {"D3S1358":(12,19),"vWA":(11,21),"D16S539":(8,15),"CSF1PO":(7,15),"TPOX":(6,13),"D8S1179":(7,18),"D21S11":(24,38),"D18S51":(9,27),"D5S818":(7,16),"D13S317":(7,15),"D7S820":(6,15),"TH01":(5,11),
       "D12S391":(14,27),"D19S433":(9,17),"FGA":(17,30),"D2S1338":(15,28),"D10S1248":(8,18),"D22S1045":(8,19),"D1S1656":(9,18),"D2S441":(8,16)}
YM = {"DYS456":(13,17),"DYS389I":(11,15),"DYS390":(21,26),"DYS389II":(27,32),"DYS458":(14,20),"DYS19":(12,17),"DYS385":(11,19),"DYS393":(11,15),"DYS391":(9,12),"DYS439":(10,14)}
def geno(r, force_single=None):
    g = {"Amelogenin": ["X", "Y"]}
    for l in CORE:
        a, b = r.randint(*RNG[l]), r.randint(*RNG[l]); g[l] = [str(min(a, b))] if (a == b or l == force_single) else [str(min(a, b)), str(max(a, b))]
    return g
def xml(specs, ns="urn:CODISImportFile-schema"):
    s = f'<?xml version="1.0" encoding="utf-8"?>\n<CODISIMPORTFILE xmlns="{ns}"><HEADER><MESSAGETYPE>Import</MESSAGETYPE></HEADER>'
    for sid, cat, g in specs:
        s += f"<SPECIMEN><SPECIMENID>{sid}</SPECIMENID><SPECIMENCATEGORY>{cat}</SPECIMENCATEGORY>"
        for l, al in g.items(): s += f"<LOCUS><LOCUSNAME>{l}</LOCUSNAME>" + "".join(f"<ALLELE><ALLELEVALUE>{a}</ALLELEVALUE></ALLELE>" for a in al) + "</LOCUS>"
        s += "</SPECIMEN>"
    return s + "</CODISIMPORTFILE>\n"
def dat(specs):
    L = ["1.0", str(len(specs)), "IMPORT", "srclab", "destlab", "01-JAN-2026  10:00:00", "AB", "GeneMapper ID-X", str(len(specs))]
    for sid, cat, g in specs:
        L += ["DNA Analysis Result", "1.0", "PCR", sid, "0", cat, "unspecified", "unspecified", "unspecified", str(len(g))]
        for l, al in g.items(): L += [l, "1", "gmidx", "01-JAN-2026  10:00:00", "10:00:00.000", str(len(al))] + al
    return "\r\n".join(L) + "\r\n"
if __name__ == "__main__":
    r = random.Random(20260101); S = []
    for i in range(1, 7): S.append((f"VFP_{i}_26_DEMO", "Suspect" if i % 2 else "Victim", geno(r, "TPOX" if i == 3 else None)))
    mix = geno(r); mix["FGA"] = ["20", "22", "24"]; S.append(("VFP_7_26_DEMO", "Forensic Mixture", mix))
    open(os.path.join(OUT, "VFP_synthetic_codis_demo.xml"), "w").write(xml(S))
    open(os.path.join(OUT, "VFP_synthetic_codis_demo.dat"), "w", newline="").write(dat(S[:3]))
    Y = []
    for i in (1, 2, 8):
        Y.append((f"YFP_{i}_26_DEMO", "Suspect Y profile", {m: [str(r.randint(*v))] for m, v in YM.items()}))
    open(os.path.join(OUT, "YFP_synthetic_codis_demo.xml"), "w").write(xml(Y))
    print("written", os.listdir(OUT))
