"""Readers for CODIS import files exported by GeneMapper ID-X and similar software:
   * CODIS import XML (CODISImportFile schema, any namespace)
   * CODIS flat .dat import files
Both yield the same Record objects as the workbook reader, so they pass through the same quality control.
Notes: these exports carry no sample type, no analyst and no case data; supply them as import defaults.
       Markers missing from the instrument's CODIS marker file are not in the export and so cannot be read."""
import os, re
import xml.etree.ElementTree as ET
import dna_import_app as eng

CATEGORY = {"convicted offender": "Convicted", "multi-allelic offender": "Convicted", "arrestee": "Arrestee", "suspect": "Accused", "victim": "Victim",
            "forensic unknown": "Crime Scene", "forensic partial": "Crime Scene", "forensic mixture": "Crime Scene", "forensic, unknown": "Crime Scene",
            "forensic, partial": "Crime Scene", "forensic, mixture": "Crime Scene", "missing person": "Missing Person",
            "relatives of missing person": "Relative of Missing Person", "relative of missing person": "Relative of Missing Person",
            "unidentified human remains": "Unidentified Remains", "unidentified remains": "Unidentified Remains", "legal": "Reference", "staff elimination": "Staff Elimination"}
KIT_PREFIX = {"VFP": "VeriFiler Plus", "PP6": "PowerPlex Fusion 6C", "YFP": "Yfiler Plus", "GF": "GlobalFiler", "GFE": "GlobalFiler Express", "GFIQC": "GlobalFiler IQC",
              "PPF": "PowerPlex Fusion", "NGM": "NGM SElect", "ESI": "PowerPlex ESI 17 Fast", "IDF": "Identifiler Plus", "PP16": "PowerPlex 16 HS"}
MAX_BYTES = 50 * 1024 * 1024

def _category(txt):
    t = (txt or "").strip().lower()
    if t in CATEGORY: return CATEGORY[t]
    for kw, cat in (("accused", "Accused"), ("suspect", "Accused"), ("victim", "Victim"), ("arrestee", "Arrestee"), ("convict", "Convicted"), ("offender", "Convicted"),
                    ("missing", "Missing Person"), ("remains", "Unidentified Remains"), ("elimination", "Staff Elimination"), ("forensic", "Crime Scene"), ("mixture", "Crime Scene"), ("partial", "Crime Scene")):
        if kw in t: return cat
    return None

def _kit_from_name(name):
    b = re.sub(r"^[0-9a-f]{8}-", "", os.path.basename(name or ""))
    m = re.match(r"^([A-Za-z0-9]+?)[_\-. ]", b)
    return KIT_PREFIX.get(m.group(1).upper()) if m else None

def _is_y(name): return eng.norm(name).startswith(("dys", "dyf", "ygata"))

def parse_xml(path):
    raw = open(path, "rb").read(MAX_BYTES + 1)
    if len(raw) > MAX_BYTES: raise ValueError("XML file is larger than 50 MB.")
    if re.search(rb"<!(DOCTYPE|ENTITY)", raw, re.I): raise ValueError("XML with a DOCTYPE or entity declaration is refused for safety.")
    try: root = ET.fromstring(raw)
    except ET.ParseError as e: raise ValueError(f"Not a valid XML file: {e}")
    loc = lambda e: e.tag.rsplit("}", 1)[-1].upper()
    out = []
    for sp in (e for e in root.iter() if loc(e) == "SPECIMEN"):
        d = {"id": "", "cat": "", "loci": {}}
        for ch in sp:
            t = loc(ch)
            if t == "SPECIMENID": d["id"] = (ch.text or "").strip()
            elif t == "SPECIMENCATEGORY": d["cat"] = (ch.text or "").strip()
            elif t == "LOCUS":
                name, al = "", []
                for x in ch:
                    if loc(x) == "LOCUSNAME": name = (x.text or "").strip()
                    elif loc(x) == "ALLELE":
                        v = next(((y.text or "").strip() for y in x if loc(y) == "ALLELEVALUE"), "")
                        if v: al.append(v)
                if name: d["loci"][name] = al
        if d["id"]: out.append(d)
    if not out: raise ValueError("No SPECIMEN records found: is this a CODIS import XML file?")
    return out

def parse_dat(path):
    L = [x.rstrip("\r\n") for x in open(path, encoding="utf-8", errors="replace")]
    try:
        nspec = int(L[8]); i = 9; out = []
        for _ in range(nspec):
            if L[i] != "DNA Analysis Result": raise ValueError
            sid, cat, nloc = L[i + 3], L[i + 5], int(L[i + 9]); i += 10
            d = {"id": sid.strip(), "cat": cat.strip(), "loci": {}}
            for _l in range(nloc):
                name = L[i].strip(); n = int(L[i + 5]); d["loci"][name] = [a.strip() for a in L[i + 6:i + 6 + n] if a.strip()]; i += 6 + n
            out.append(d)
    except (ValueError, IndexError):
        raise ValueError("This .dat file does not follow the GeneMapper ID-X CODIS flat layout that GenoVault reads.")
    return out

def _ykey(i):
    k = re.sub(r"^(VFP|YFP|PP6)_", "", i); k = re.sub(r"^DNA_", "", k); k = re.sub(r"\s+", "_", k.strip())
    k = re.sub(r"^(\d+)_(\d\d)(?=_|$)", lambda m: f"{m.group(1)}_20{m.group(2)}", k)
    k = re.sub(r"_(\d\d)(?=_|$)", lambda m: "_20" + m.group(1) if m.group(1) in ("25", "26") else m.group(0), k)
    return k.lower()

def _ystr(loci):
    def num(a):
        try: return float(a)
        except ValueError: return 0.0
    return "; ".join(f"{m}={','.join(sorted(v, key=num))}" for m, v in loci.items() if _is_y(m) and v)

def read_codis(path, rules, name=None):
    name = name or path
    specs = parse_xml(path) if name.lower().endswith(".xml") else parse_dat(path)
    kit = _kit_from_name(name); batch = os.path.splitext(re.sub(r"^[0-9a-f]{8}-", "", os.path.basename(name)))[0]
    loci = {eng.norm(n): L["name"] for L in rules.loci for n in L["names"] + [L["name"]]}
    auto, yonly = [], []
    for s in specs:
        (yonly if not any(eng.norm(k) in loci for k in s["loci"]) and any(_is_y(k) for k in s["loci"]) else auto).append(s)
    ymap = {}
    for y in yonly: ymap.setdefault(_ykey(y["id"]), []).append(y)
    recs, used = [], set()
    def base(s, n):
        rec = eng.Record(os.path.basename(name), n); rec.layout = "CODIS " + ("XML" if name.lower().endswith(".xml") else "flat file")
        rec.case["Lab Sample ID"] = s["id"]; rec.case["Person/Source ID"] = s["id"]; rec.case["Batch/Run ID"] = batch
        cat = _category(s["cat"])
        if cat: rec.case["Profile Category"] = cat
        rem = [f"CODIS specimen category: {s['cat'] or 'not stated'}"]
        if "mixture" in s["cat"].lower() or "multi" in s["cat"].lower(): rec.warnings.append(f"Source category '{s['cat']}': mixture or multi-allelic profile, check before use")
        rec.case["Remarks"] = "; ".join(rem)
        if kit: rec.case["Kit/Method"] = kit
        return rec
    for n, s in enumerate(auto, 1):
        rec = base(s, n); singles = []
        for m, al in s["loci"].items():
            key = loci.get(eng.norm(m))
            if key:
                if len(al) == 0: rec.alleles[key] = ("", "", "")
                elif len(al) == 1:
                    if key != "Amelogenin": singles.append(key)
                    rec.alleles[key] = eng.parse_locus(key, "2col", al[0], al[0], False)
                elif len(al) == 2: rec.alleles[key] = eng.parse_locus(key, "2col", al[0], al[1], False)
                else: rec.alleles[key] = (al[0], al[1], "more than 2 alleles")
            elif eng.norm(m) in ("yindel", "yindelmarker"): rec.case["Y-indel"] = al[0] if al else ""
        if singles: rec.warnings.append("One allele in the export, entered as homozygous (check for drop-out): " + ", ".join(singles))
        ys = ymap.get(_ykey(s["id"]))
        if ys:
            rec.case["DYS/Y-STR"] = _ystr(ys[0]["loci"]); used.add(id(ys[0]))
            if len(ys) > 1: rec.warnings.append(f"{len(ys)} Y-STR records share this sample key; the first was used")
        recs.append(rec)
    for n, y in enumerate((y for y in yonly if id(y) not in used), len(auto) + 1):
        rec = base(y, n); rec.case["DYS/Y-STR"] = _ystr(y["loci"]); rec.layout += " (Y-STR only)"; rec.y_only = True
        rec.warnings.append("Y-STR only: no autosomal profile with a matching sample name in this file")
        recs.append(rec)
    return recs
