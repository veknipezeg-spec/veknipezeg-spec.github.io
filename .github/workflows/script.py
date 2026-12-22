#!/usr/bin/env python3
# -*- coding: utf-8 -*-
'''
Cadastral Converter / Conversor Catastral  v1.0.0
Converts ANY survey input (traverse tables, narrative descriptions, bearings,
azimuths, coordinates, JSON) into the municipal cadastral document format:
narrative with numbers spelled out, Datos de Poligonal table, closure/area
verification, plan sketch, and PDF / TXT / CSV / JSON / DXF exports.
Native tkinter window, default styles, instant startup. PDF engine: fpdf2.

Build .exe:
    pip install fpdf2 pyinstaller
    pyinstaller --onefile --noconsole --name CadastralConverter cadastral_converter.py
'''
from __future__ import annotations
import math, re, json, os, sys, unicodedata, datetime

APP_NAME = "CadastralConverter"
APP_VERSION = "1.0.0"
VARA_DEFAULT = 0.835
M2_TO_V2 = 1.0 / (VARA_DEFAULT ** 2)

# ============================ PURE ENGINE ===================================

HONDURAS_DEPTS = ["Atlántida", "Choluteca", "Colón", "Comayagua", "Copán",
    "Cortés", "El Paraíso", "Francisco Morazán", "Gracias a Dios", "Intibucá",
    "Islas de la Bahía", "La Paz", "Lempira", "Ocotepeque", "Olancho",
    "Santa Bárbara", "Valle", "Yoro"]

def strip_accents(s):
    return "".join(c for c in unicodedata.normalize("NFD", s)
                   if unicodedata.category(c) != "Mn")

DEPT_FIX = {strip_accents(d).lower(): d for d in HONDURAS_DEPTS}
WORD_FIX = {"alcaldia": "Alcaldía", "paraiso": "Paraíso", "cortes": "Cortés",
            "colon": "Colón", "copan": "Copán", "atlantida": "Atlántida",
            "intibuca": "Intibucá", "olanchо".replace("о", "o"): "Olancho"}
_FULLWIDTH = str.maketrans({"：": ":", "，": ",", "（": "(", "）": ")",
    "；": ";", "！": "!", "？": "?", "“": '"', "”": '"', "‘": "'", "’": "'",
    "–": "-", "—": "-", "‑": "-", "…": "...", "\u00a0": " ", "\t": " "})

def normalize_text(t):
    return t.translate(_FULLWIDTH)

def parse_num(tok):
    tok = tok.strip().replace(" ", "")
    if "," in tok and "." in tok:
        tok = tok.replace(",", "")
    elif "," in tok:
        a, _, b = tok.partition(",")
        tok = a + b if (len(b) == 3 and len(a) <= 3 and b.isdigit()) else tok.replace(",", ".")
    return float(tok)

NUM_RE = re.compile(r"\d+(?:[.,]\d+)?")
LABEL_RE = re.compile(r"(\d{1,3})(?:\s*[-–>→]\s*|\s+a\s+)(\d{1,3})")
BEARING_RE = re.compile(
    r"(?P<ns>[NS])\s*(?P<d>\d{1,3})\s*(?:[°º*:\-]\s*)?"
    r"(?:(?P<m>\d{1,2})\s*(?:['´′*:\-]\s*)?"
    r"(?:(?P<s>\d{1,2}(?:[.,]\d+)?)\s*(?:[\"″']\s*)?)?)?"
    r"(?P<ew>[EW])", re.IGNORECASE)
BEARING_TRAIL_RE = re.compile(
    r"(?P<d>\d{1,3})\s*[°º*]\s*(?P<m>\d{1,2})\s*['´′*]\s*"
    r"(?P<s>\d{1,2}(?:[.,]\d+)?)\s*[\"″]\s*(?P<ns>[NS])\s*(?P<ew>[EW])", re.IGNORECASE)
PAREN_DIST_RE = re.compile(r"\(\s*(\d+(?:[.,]\d+)?)\s*(?:Mts?|mts?|M|m)\s*\)")
NARR_DIST_RE = re.compile(r"(?:distancia es de|distance is)[^()0-9]{0,90}?(\d+(?:[.,]\d+)?)\s*(?:metros|meters|mts?|m)\b", re.IGNORECASE)
NB_NARR_RE = re.compile(r"(?:colinda con|adjoins)\s+(?:la propiedad de\s+|the property of\s+|el\s+|la\s+|los\s+|las\s+|the\s+)?(.+?)(?=[.;\n]|\s+y del\b|\s+and from\b|$)", re.IGNORECASE)
STOP_RE = re.compile(r"\d|Área|Area|Propietario|Owner|Escala|Scale|Total|Fecha|Date|Hoja|Hojo|Ubicaci|Trabajo|Equipo|Plano|Lado|Distancia|Rumbo|CICH", re.IGNORECASE)
HEADER_WORDS = {"lado", "distancia", "rumbo", "poligonal", "datos", "bearing",
    "distance", "side", "area", "área", "propietario", "escala", "total",
    "fecha", "hoja", "hojo", "ubicacion", "ubicación", "equipo", "plano",
    "trabajo", "mts", "m2", "v2", "q"}

def _quad_azimuth(ns, deg, ew):
    ns, ew = ns.upper(), ew.upper()
    if ns == "N" and ew == "E": return deg % 360
    if ns == "S" and ew == "E": return (180.0 - deg) % 360
    if ns == "S" and ew == "W": return (180.0 + deg) % 360
    return (360.0 - deg) % 360

def find_bearings(t):
    out = []
    for rx in (BEARING_RE, BEARING_TRAIL_RE):
        for m in rx.finditer(t):
            try:
                d = int(m.group("d")); mm = int(m.group("m") or 0)
                ss = parse_num(m.group("s")) if m.group("s") else 0.0
            except (ValueError, TypeError):
                continue
            if d > 90 or mm >= 60 or ss >= 60: continue
            az = _quad_azimuth(m.group("ns"), d + mm / 60.0 + ss / 3600.0, m.group("ew"))
            out.append({"start": m.start(), "end": m.end(), "az": az, "raw": m.group(0)})
    out.sort(key=lambda b: b["start"])
    merged = []
    for b in out:
        if merged and b["start"] < merged[-1]["end"]: continue
        merged.append(b)
    return merged

def fmt_bearing(az):
    az = az % 360.0
    if az < 90: ns, ew, q = "N", "E", az
    elif az < 180: ns, ew, q = "S", "E", 180.0 - az
    elif az < 270: ns, ew, q = "S", "W", az - 180.0
    else: ns, ew, q = "N", "W", 360.0 - az
    h = int(round(q * 360000)); deg, h = divmod(h, 360000)
    minute, h = divmod(h, 6000); sec = h / 100.0
    return "%s%d°%02d'%05.2f\"%s" % (ns, deg, minute, sec, ew)

def fmt_dist(d, dec=2):
    return ("%." + str(dec) + "f") % d

def parse_bearing_str(s):
    bs = find_bearings(normalize_text(s).strip())
    if len(bs) == 1: return bs[0]["az"]
    az = parse_num(s)
    if not (0 <= az <= 360): raise ValueError("bad bearing")
    return az % 360.0

def clean_name(s):
    s = re.sub(r"\s+", " ", s).strip(" .,:;-")
    s = re.sub(r"\b([A-ZÁÉÍÓÚÑ])\1(?=[a-záéíóúñ])", r"\1", s)
    toks = [t for t in s.split(" ") if t]
    while toks and (len(toks[0]) == 1 or toks[0].lower() in ("a", "al", "con", "the", "of", "y")):
        toks.pop(0)
    while toks and len(toks[-1]) == 1:
        toks.pop()
    toks = [t for t in toks if not t.isdigit() and t.lower().strip(":.,") not in ("mts", "m", "m2", "v2")]
    if any(t.lower().strip(":.,") in HEADER_WORDS for t in toks): return ""
    return " ".join(toks)[:80].strip(" .,:;-")

def repair_chain(sides):
    n = len(sides)
    if n == 0: return sides, False
    ok = (sides[0]["a"] == 1 and all(sides[i]["b"] == sides[i + 1]["a"] for i in range(n - 1))
          and sides[-1]["b"] == sides[0]["a"])
    if ok: return sides, False
    return [dict(s, a=i + 1, b=(i + 2) if i < n - 1 else 1) for i, s in enumerate(sides)], True

def parse_traverse(text):
    t = normalize_text(text); bs = find_bearings(t)
    sides, skipped = [], []; prev_end = 0
    for i, b in enumerate(bs):
        pre = t[prev_end:b["start"]]
        nxt = bs[i + 1]["start"] if i + 1 < len(bs) else min(len(t), b["end"] + 700)
        suf = t[b["end"]:nxt]; prev_end = b["end"]
        dist = None; lab_pair = None; pre_rem = ""
        labs = list(LABEL_RE.finditer(pre))
        if labs:
            lab = labs[-1]; lab_pair = (int(lab.group(1)), int(lab.group(2)))
        pm = PAREN_DIST_RE.search(suf) or NARR_DIST_RE.search(suf)
        if pm:
            try: dist = parse_num(pm.group(1))
            except ValueError: dist = None
        if dist is None:
            if labs:
                tail = pre[labs[-1].end():]
                nums = list(NUM_RE.finditer(tail))
                if nums:
                    try: dist = parse_num(nums[-1].group(0))
                    except ValueError: dist = None
                    pre_rem = tail[:nums[-1].start()] + tail[nums[-1].end():]
            else:
                nums = list(NUM_RE.finditer(pre))
                if nums:
                    try: dist = parse_num(nums[-1].group(0))
                    except ValueError: dist = None
        if dist is None or dist <= 0:
            skipped.append(b["raw"]); continue
        nb = ""
        nm = NB_NARR_RE.search(suf)
        if nm: nb = clean_name(nm.group(1))
        if not nb:
            sm = STOP_RE.search(suf)
            nb = clean_name(suf[:sm.start()] if sm else suf)
        if not nb and pre_rem: nb = clean_name(pre_rem)
        a, bb = lab_pair if lab_pair else (len(sides) + 1, len(sides) + 2)
        sides.append({"a": a, "b": bb, "az": b["az"], "dist": dist, "nb": nb})
    sides, ren = repair_chain(sides)
    return sides, {"skipped": skipped, "renumbered": ren}

def parse_coords(text, order="ne"):
    pts = []
    for line in normalize_text(text).splitlines():
        nums = NUM_RE.findall(line)
        if len(nums) < 2: continue
        try: vals = [parse_num(x) for x in nums]
        except ValueError: continue
        if len(vals) >= 3 and vals[0] == int(vals[0]) and 0 < vals[0] < 100000:
            vals = vals[1:3]
        else: vals = vals[:2]
        n, e = (vals[0], vals[1]) if order == "ne" else (vals[1], vals[0])
        pts.append((n, e))
    if len(pts) < 3: return []
    sides = []
    for i in range(len(pts)):
        n1, e1 = pts[i]; n2, e2 = pts[(i + 1) % len(pts)]
        dn, de = n2 - n1, e2 - e1; d = math.hypot(dn, de)
        if d <= 1e-9: continue
        sides.append({"a": i + 1, "b": (i + 2) if i < len(pts) - 1 else 1,
                      "az": math.degrees(math.atan2(de, dn)) % 360,
                      "dist": round(d, 4), "nb": ""})
    return sides

def parse_azimuth(text):
    sides = []
    for line in normalize_text(text).splitlines():
        lab = LABEL_RE.search(line)
        rest = line[lab.end():] if lab else line
        nums = list(NUM_RE.finditer(rest))
        if len(nums) < 2: continue
        try: dist = parse_num(nums[0].group(0)); az = parse_num(nums[1].group(0))
        except ValueError: continue
        if dist <= 0 or not (0 <= az <= 360): continue
        sides.append({"a": 0, "b": 0, "az": az % 360, "dist": dist,
                      "nb": clean_name(rest[nums[1].end():])})
    sides, _ = repair_chain(sides)
    return sides

def detect_kind(text):
    t = normalize_text(text).strip()
    if t[:1] in "{[":
        try: json.loads(t); return "json"
        except Exception: pass
    bs = find_bearings(t)
    if len(bs) >= 2:
        return "narrative" if re.search(r"colinda con|adjoins|distancia es de|distance is", t, re.I) else "table"
    lines = [l for l in t.splitlines() if len(NUM_RE.findall(l)) >= 2]
    if len(lines) >= 3:
        flat = []
        for l in lines:
            for x in NUM_RE.findall(l):
                try: flat.append(parse_num(x))
                except ValueError: pass
        if any(abs(v) > 360 or v < 0 for v in flat): return "coords_ne"
        if re.search(r"azimut|azimuth|\baz\b", t, re.I): return "azimuth"
        return "coords_ne"
    return "table" if len(bs) == 1 else "unknown"

MONTHS_ES = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12}
MONTHS_EN = {"january": 1, "february": 2, "march": 3, "april": 4, "may": 5, "june": 6,
    "july": 7, "august": 8, "september": 9, "october": 10, "november": 11, "december": 12}

def parse_date_any(t):
    m = re.search(r"(\d{1,2})\s+de\s+([A-Za-zÁÉÍÓÚáéíóú]+)\s+(?:de\s+)?(\d{4})", t)
    if m:
        mo = MONTHS_ES.get(strip_accents(m.group(2)).lower())
        if mo: return "%04d-%02d-%02d" % (int(m.group(3)), mo, int(m.group(1)))
    m = re.search(r"([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{4})", t)
    if m:
        mo = MONTHS_EN.get(m.group(1).lower())
        if mo: return "%04d-%02d-%02d" % (int(m.group(3)), mo, int(m.group(2)))
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", t)
    return m.group(0) if m else None

def fix_accents_word(w):
    return WORD_FIX.get(strip_accents(w).lower(), w)

def extract_meta(text):
    t = normalize_text(text); meta = {}
    m = re.search(r"(?:Lote|Lot)\s*(\d{1,4})\s*[,\":]?\s*([A-Za-zÁÉÍÓÚÑáéíóúñ][A-Za-zÁÉÍÓÚÑáéíóúñ ]{0,40}?)?(?=\s*[.,\n\"]|$)", t)
    if m:
        meta["lot_num"] = m.group(1)
        name = (m.group(2) or "").strip()
        if name and not name.lower().startswith("de "): meta["lot_name"] = name
    m2 = v2 = None
    m = re.search(r"\(\s*([\d.,]+)\s*M2\s*\)", t, re.I) or re.search(r"[AÁ]rea\s*:\s*([\d.,]+)\s*m2", t, re.I)
    if m:
        try: m2 = parse_num(m.group(1))
        except ValueError: pass
    m = re.search(r"\(\s*([\d.,]+)\s*V2\s*\)", t, re.I) or re.search(r"[AÁ]rea\s*:\s*([\d.,]+)\s*v2", t, re.I)
    if m:
        try: v2 = parse_num(m.group(1))
        except ValueError: pass
    if m2 and not v2:
        for mm in re.finditer(r"[AÁ]rea\s*:\s*([\d.,]+)", t, re.I):
            try: val = parse_num(mm.group(1))
            except ValueError: continue
            if abs(val - m2 * M2_TO_V2) < max(2.0, m2 * 0.001): v2 = val; break
    if m2: meta["area_m2"] = "%.2f" % m2
    if v2: meta["area_v2"] = "%.2f" % v2
    m = (re.search(r"pertenece a(?:\s+la|\s+el)?\s+(.+?)(?=[.,\n])", t, re.I) or
         re.search(r"belongs to(?:\s+the)?\s+(.+?)(?=[.,\n])", t, re.I) or
         re.search(r"Propietario\s*:\s*(.+?)(?=\s*Total\b|\s*Owner\b|$)", t, re.I))
    owner = m.group(1).strip() if m else ""
    muni = depto = ""
    m = re.search(r"municipio de\s+([A-Za-zÁÉÍÓÚÑáéíóúñ]+)", t, re.I) or re.search(r"municipality of\s+([A-Za-z]+)", t, re.I)
    if m: muni = m.group(1).strip()
    m = re.search(r"Departamento de\s+([A-Za-zÁÉÍÓÚÑáéíóúñ ]+?)(?=[.,\n])", t, re.I) or re.search(r"Department of\s+([A-Za-z ]+?)(?=[.,\n])", t, re.I)
    if m: depto = m.group(1).strip()
    u = re.search(r"Ubicaci[oó]n\s*:\s*([^,\n]+?)\s*,\s*([^\n]+)", t, re.I)
    if u:
        if not muni: muni = u.group(1).strip()
        if not depto: depto = u.group(2).strip()
    if muni: meta["muni"] = fix_accents_word(muni)
    if depto: meta["depto"] = DEPT_FIX.get(strip_accents(depto).lower(), depto)
    if owner:
        owner = " ".join(fix_accents_word(w) for w in re.sub(r"\s+", " ", owner).split(" "))
        if owner.lower().endswith(" de") and muni: owner += " " + meta.get("muni", muni)
        meta["owner"] = owner
    for pat in (r"Ing\.\s*Civil\s+([A-ZÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑáéíóúñ ]+?)(?=\s*,|\s+con\b)",
                r"(?:Trabajo de Campo y oficina|Field and office work)\s*:\s*(?:Ing\.|Eng\.)\s*(.+?)(?=\s*(?:Escala|Scale|CICH|C\.I\.C\.H|$))",
                r"(?:por el|by)\s+(?:Ing\.|Eng\.)\s*(.+?)(?=,|\s+con\b|\s+registered)"):
        m = re.search(pat, t)
        if m:
            meta["surveyor"] = re.sub(r"\s+", " ", m.group(1)).strip()
            meta["title"] = "Ing. Civil" if re.search(r"Ing\.\s*Civil", t) else "Ing."
            break
    if re.search(r"C\.?\s*I\.?\s*C\.?\s*H\.?", t): meta["lic_body"] = "C.I.C.H."
    m = re.search(r"(?:n[uú]mero|number|No\.?|CICH)\s*[:#]?\s*(\d{3,6})", t, re.I)
    if m: meta["lic_no"] = m.group(1)
    m = re.search(r"([A-Za-z0-9]+_wgs84\.sid)", t)
    if m: meta["sheet"] = m.group(1)
    else:
        m = re.search(r"(\d{3,4})_w\s*g\s*s\s*84\s*\.\s*sid", t, re.I)
        if m: meta["sheet"] = m.group(1) + "_wgs84.sid"
    m = re.search(r"(?:Escala|Scale)\s*1\s*:\s*(\d+)", t, re.I)
    if m: meta["scale"] = m.group(1)
    m = re.search(r"Total de Lotes\s*:\s*(\d+)|Total (?:of )?Lots?\s*:\s*(\d+)", t, re.I)
    if m: meta["total_lots"] = m.group(1) or m.group(2)
    equip = ""
    m = re.search(r"utilizando(?:\s+una|\s+un)?\s+(.+?)(?=[.\n])", t, re.I) or re.search(r"using(?:\s+a|\s+an)?\s+(.+?)(?=[.\n])", t, re.I)
    if m: equip = m.group(1).strip()
    else:
        m = re.search(r"GPS\s+([A-Za-z]+)\s+([A-Za-z0-9 ]+?)(?=\d/\d|Hoja|Hojo|Cartogr|$)", t)
        if m:
            brand = "Garmin" if m.group(1).lower() in ("gormin", "garmin") else m.group(1)
            model = re.sub(r"\betrex\b", "eTrex", m.group(2).strip(), flags=re.I)
            equip = ("GPS %s %s" % (brand, model)).strip()
    if equip: meta["equip"] = equip
    m = re.search(r"se referencia por(?:\s+el|\s+la)?\s+(.+?)(?=[.,\n])", t, re.I) or re.search(r"referenced by(?:\s+the)?\s+(.+?)(?=[.,\n])", t, re.I)
    if m: meta["reference"] = m.group(1).strip()
    dm = re.search(r"FECHA\s*:\s*(.+)", t, re.I)
    iso = parse_date_any(dm.group(1) if dm else t)
    if iso: meta["date"] = iso
    streets = []
    if re.search(r"camino de herradura", t, re.I): streets.append("Camino de Herradura")
    for w in ("Calle", "Carretera", "Avenida"):
        if re.search(r"\b%s\b" % w, t, re.I): streets.append(w)
    if streets: meta["streets"] = streets
    return meta

def parse_input(text, mode="auto"):
    warnings = []
    kind = detect_kind(text) if mode == "auto" else mode
    if kind == "json":
        data = json.loads(normalize_text(text))
        if isinstance(data, dict) and "sides" in data:
            sides = [{"a": int(s.get("a", 0)), "b": int(s.get("b", 0)),
                      "az": float(s["az"]) % 360, "dist": float(s["dist"]),
                      "nb": str(s.get("nb", ""))} for s in data["sides"]]
            sides, ren = repair_chain(sides)
            if ren: warnings.append("renumbered")
            return {"kind": "json", "sides": sides, "meta": data.get("meta", {}), "warnings": warnings}
        raise ValueError("JSON without sides")
    if kind in ("table", "narrative"):
        sides, rep = parse_traverse(text)
        if rep["skipped"]: warnings.append("skipped:%d" % len(rep["skipped"]))
        if rep["renumbered"]: warnings.append("renumbered")
        return {"kind": kind, "sides": sides, "meta": extract_meta(text), "warnings": warnings}
    if kind in ("coords_ne", "coords_en"):
        return {"kind": kind, "sides": parse_coords(text, "ne" if kind == "coords_ne" else "en"),
                "meta": extract_meta(text), "warnings": warnings}
    if kind == "azimuth":
        return {"kind": kind, "sides": parse_azimuth(text), "meta": extract_meta(text), "warnings": warnings}
    return {"kind": "unknown", "sides": [], "meta": {}, "warnings": ["none"]}

# ------------------------------ number words --------------------------------
_ES_U = ["cero", "uno", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho",
    "nueve", "diez", "once", "doce", "trece", "catorce", "quince", "dieciséis",
    "diecisiete", "dieciocho", "diecinueve", "veinte", "veintiuno", "veintidós",
    "veintitrés", "veinticuatro", "veinticinco", "veintiséis", "veintisiete",
    "veintiocho", "veintinueve"]
_ES_T = ["", "", "", "treinta", "cuarenta", "cincuenta", "sesenta", "setenta", "ochenta", "noventa"]
_ES_C = ["", "ciento", "doscientos", "trescientos", "cuatrocientos", "quinientos",
    "seiscientos", "setecientos", "ochocientos", "novecientos"]
_EN_U = ["zero", "one", "two", "three", "four", "five", "six", "seven", "eight",
    "nine", "ten", "eleven", "twelve", "thirteen", "fourteen", "fifteen",
    "sixteen", "seventeen", "eighteen", "nineteen"]
_EN_T = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"]

def _es_int(n, apoc=False):
    if n == 0: w = "cero"
    elif n < 30: w = _ES_U[n]
    elif n < 100:
        t, u = divmod(n, 10); w = _ES_T[t] + (" y " + _ES_U[u] if u else "")
    elif n == 100: return "cien"
    elif n < 1000:
        c, r = divmod(n, 100); w = _ES_C[c] + (" " + _es_int(r, apoc) if r else "")
    elif n < 1000000:
        th, r = divmod(n, 1000)
        w = ("mil" if th == 1 else _es_int(th) + " mil") + (" " + _es_int(r, apoc) if r else "")
    else:
        mi, r = divmod(n, 1000000)
        w = ("un millón" if mi == 1 else _es_int(mi) + " millones") + (" " + _es_int(r, apoc) if r else "")
    if apoc:
        if w.endswith("veintiuno"): w = w[:-9] + "veintiún"
        elif w.endswith(" uno"): w = w[:-4] + " un"
        elif w == "uno": w = "un"
    return w

def _en_int(n):
    if n < 20: return _EN_U[n]
    if n < 100:
        t, u = divmod(n, 10); return _EN_T[t] + ("-" + _EN_U[u] if u else "")
    if n < 1000:
        c, r = divmod(n, 100); return _EN_U[c] + " hundred" + (" " + _en_int(r) if r else "")
    if n < 1000000:
        th, r = divmod(n, 1000); return _en_int(th) + " thousand" + (" " + _en_int(r) if r else "")
    mi, r = divmod(n, 1000000)
    return _en_int(mi) + " million" + (" " + _en_int(r) if r else "")

def words_number(value_str, lang, apocope_final=True):
    s = str(value_str).strip()
    ip, _, dp = s.partition(".")
    ip = ip or "0"
    if lang == "es":
        iw = _es_int(int(ip), apocope_final and not dp)
        if dp:
            dw = " ".join(_ES_U[int(c)] for c in dp) if dp.startswith("0") else _es_int(int(dp), apocope_final)
            return iw + " punto " + dw
        return iw
    iw = _en_int(int(ip))
    if dp:
        dw = " ".join(_EN_U[int(c)] for c in dp) if dp.startswith("0") else _en_int(int(dp))
        return iw + " point " + dw
    return iw

# -------------------------------- geometry ----------------------------------
def compute_geometry(sides, n0=1000.0, e0=1000.0):
    verts = [(n0, e0)]; dns = []; des = []
    for s in sides:
        a = math.radians(s["az"])
        dn = s["dist"] * math.cos(a); de = s["dist"] * math.sin(a)
        dns.append(dn); des.append(de)
        verts.append((verts[-1][0] + dn, verts[-1][1] + de))
    per = sum(s["dist"] for s in sides)
    cn = verts[-1][0] - n0; ce = verts[-1][1] - e0
    err = math.hypot(cn, ce)
    prec = (per / err) if err > 1e-9 else float("inf")
    area = 0.0
    for i in range(len(sides)):
        n1, e1 = verts[i]; n2, e2 = verts[i + 1]
        area += e1 * n2 - e2 * n1
    return {"verts": verts, "dn": dns, "de": des, "per": per, "cn": cn, "ce": ce,
            "err": err, "prec": prec, "area": abs(area) / 2.0}

def bowditch_adjust(sides, comp):
    per = comp["per"]
    if per <= 0 or comp["err"] < 1e-9: return [dict(s) for s in sides]
    out = []
    for i, s in enumerate(sides):
        dn = comp["dn"][i] - comp["cn"] * s["dist"] / per
        de = comp["de"][i] - comp["ce"] * s["dist"] / per
        out.append(dict(s, dist=round(math.hypot(dn, de), 4),
                        az=math.degrees(math.atan2(de, dn)) % 360))
    return out

def _orient(a, b, c):
    return (b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0])

def self_intersections(verts):
    n = len(verts) - 1; cnt = 0
    for i in range(n):
        a, b = verts[i], verts[i + 1]
        for j in range(i + 1, n):
            if j == i + 1 or (i == 0 and j == n - 1): continue
            c, d = verts[j], verts[j + 1]
            if _orient(a, b, c) * _orient(a, b, d) < 0 and _orient(c, d, a) * _orient(c, d, b) < 0:
                cnt += 1
    return cnt

# --------------------------- document generation ----------------------------
EQUIP_TRANSLATE = {"estación gps diferencial": "Differential GPS Station",
                   "differential gps station": "Estación GPS Diferencial"}
STREET_EN = {"calle": "Street", "camino de herradura": "Bridle Path",
    "carretera": "Highway", "avenida": "Avenue", "quebrada": "Creek",
    "río": "River", "rio": "River", "cerro": "Hill"}
MONTH_NAMES_ES = ["", "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
MONTH_NAMES_EN = ["", "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"]

def date_display(iso, lang):
    try:
        y, m, d = (int(x) for x in iso.split("-"))
        return "%d de %s %d" % (d, MONTH_NAMES_ES[m], y) if lang == "es" else "%s %d, %d" % (MONTH_NAMES_EN[m], d, y)
    except Exception:
        return iso or ""

def classify_nb(name):
    low = name.lower()
    if low.startswith(("lote", "lot")): return "lote"
    if low.startswith(("camino", "carretera", "sendero", "acceso")): return "camino"
    if low.startswith(("calle", "avenida", "vereda", "autopista")): return "calle"
    if low.startswith("quebrada"): return "quebrada"
    if low.startswith(("río", "rio")): return "rio"
    if low.startswith("cerro"): return "cerro"
    if "predio" in low or "parcela" in low: return "predio"
    return "person"

def nb_phrase(name, lang):
    k = classify_nb(name)
    if lang == "es":
        if k == "person": return "la propiedad de " + name
        return ("la " if k in ("calle", "quebrada") else "el ") + name
    if k == "person": return "the property of " + name
    return "the " + STREET_EN.get(name.lower(), name)

def join_and(items, lang):
    items = [i for i in items if i]
    if not items: return ""
    if len(items) == 1: return items[0]
    return ", ".join(items[:-1]) + (" y " if lang == "es" else " and ") + items[-1]

def street_phrase(names, lang):
    parts = []
    for n in sorted(names):
        if lang == "es":
            parts.append(("una " if classify_nb(n) in ("calle", "quebrada") else "un ") + n)
        else:
            parts.append("a " + STREET_EN.get(n.lower(), n))
    return join_and(parts, lang)

def unique_neighbors(sides):
    seen, out = set(), []
    for s in sides:
        nb = s.get("nb", "").strip()
        if nb and nb.lower() not in seen:
            seen.add(nb.lower()); out.append(nb)
    return out

def effective_areas(meta, comp, vara_len):
    def fv(k):
        try: return float(str(meta.get(k, "")).replace(",", "."))
        except (ValueError, TypeError): return None
    m2 = fv("area_m2"); v2 = fv("area_v2")
    if m2 is None: m2 = comp["area"] if comp else 0.0
    if v2 is None: v2 = m2 / (vara_len ** 2)
    return m2, v2

def _g(meta, key, default="________"):
    v = str(meta.get(key, "") or "").strip()
    return v if v else default

def gen_narrative(meta, sides, comp, lang, dec, vara_len):
    m2, v2 = effective_areas(meta, comp, vara_len)
    m2s, v2s = "%.2f" % m2, "%.2f" % v2
    lot = (_g(meta, "lot_num", "?") + " " + _g(meta, "lot_name", "")).strip()
    equip = _g(meta, "equip")
    if equip != "________": equip = EQUIP_TRANSLATE.get(equip.lower(), equip)
    nbs = unique_neighbors(sides)
    streets = meta.get("streets") or []
    ref = str(meta.get("reference", "") or "").strip()
    if lang == "es":
        p1 = ("Con el plano cartográfico elaborado debidamente firmado y sellado por el %s %s, "
              "con colegiación en el %s número %s, se describe el inmueble conocido como Lote %s." %
              (_g(meta, "title", "Ing."), _g(meta, "surveyor"), _g(meta, "lic_body", "C.I.C.H."),
               _g(meta, "lic_no"), lot))
        p1 += (" Este terreno tiene un área de %s metros cuadrados (%s M2), equivalente a %s "
               "varas cuadradas (%s V2)." % (words_number(m2s, "es"), m2s, words_number(v2s, "es"), v2s))
        p1 += (" La propiedad se encuentra en el municipio de %s, Departamento de %s, y pertenece a %s." %
               (_g(meta, "muni"), _g(meta, "depto"), _g(meta, "owner")))
        if nbs:
            ph = [nb if classify_nb(nb) == "person" else ("la " if classify_nb(nb) in ("calle", "quebrada") else "el ") + nb for nb in nbs]
            p1 += " Sus colindantes generales incluyen a %s." % join_and(ph, "es")
        if streets:
            p1 += " Además, el terreno colinda con %s" % street_phrase(streets, "es")
            p1 += (", y se referencia por el %s." % ref) if ref else "."
        elif ref:
            p1 += " El terreno se referencia por el %s." % ref
        sent = []
        for i, s in enumerate(sides):
            brg = fmt_bearing(s["az"]); ds = fmt_dist(s["dist"], dec)
            txt = ("Del punto (%d-%d), rumbo %s (%s) %s, la distancia es de %s metros (%s Mts)." %
                   (s["a"], s["b"], "Norte" if brg[0] == "N" else "Sur", brg,
                    "Este" if brg[-1] == "E" else "Oeste", words_number(ds, "es"), ds))
            if i == len(sides) - 1: txt = "Y finalmente, " + txt[0].lower() + txt[1:]
            if s.get("nb"): txt += " Este tramo colinda con %s." % nb_phrase(s["nb"], "es")
            sent.append(txt)
        p2 = ("Los detalles de la poligonal, incluyendo rumbos y distancias, son los siguientes: "
              + " ".join(sent))
        p3 = ("Las medidas y datos aquí presentados provienen de un levantamiento topográfico "
              "ejecutado con instrumentos de precisión geodésica, utilizando %s. Se establecieron "
              "coordenadas planas en sistema de proyección local y se verificó que el cierre del "
              "polígono cumpliera con las tolerancias técnicas establecidas para este tipo de "
              "trabajos catastrales. La hoja cartográfica empleada para este levantamiento fue la %s." %
              (equip, _g(meta, "sheet")))
        return p1 + "\n\n" + p2 + "\n\n" + p3
    p1 = ("With the cartographic plan duly prepared, signed and sealed by %s %s, registered with "
          "%s under number %s, the property known as Lot %s is described." %
          (_g(meta, "title", "Eng."), _g(meta, "surveyor"), _g(meta, "lic_body", "C.I.C.H."),
           _g(meta, "lic_no"), lot))
    p1 += (" This land has an area of %s square meters (%s M2), equivalent to %s square varas (%s V2)." %
           (words_number(m2s, "en"), m2s, words_number(v2s, "en"), v2s))
    p1 += (" The property is located in the municipality of %s, Department of %s, and belongs to %s." %
           (_g(meta, "muni"), _g(meta, "depto"), _g(meta, "owner")))
    if nbs:
        ph = [nb if classify_nb(nb) == "person" else "the " + STREET_EN.get(nb.lower(), nb) for nb in nbs]
        p1 += " Its general adjoining owners include %s." % join_and(ph, "en")
    if streets:
        p1 += " In addition, the land adjoins %s" % street_phrase(streets, "en")
        p1 += (", and is referenced by %s." % ref) if ref else "."
    elif ref:
        p1 += " The land is referenced by %s." % ref
    sent = []
    for i, s in enumerate(sides):
        brg = fmt_bearing(s["az"]); ds = fmt_dist(s["dist"], dec)
        txt = ("From point (%d-%d), bearing %s (%s) %s, the distance is %s meters (%s Mts)." %
               (s["a"], s["b"], "North" if brg[0] == "N" else "South", brg,
                "East" if brg[-1] == "E" else "West", words_number(ds, "en"), ds))
        if i == len(sides) - 1: txt = "And finally, " + txt[0].lower() + txt[1:]
        if s.get("nb"): txt += " This segment adjoins %s." % nb_phrase(s["nb"], "en")
        sent.append(txt)
    p2 = "The details of the traverse, including bearings and distances, are as follows: " + " ".join(sent)
    p3 = ("The measurements and data presented herein come from a topographic survey executed with "
          "geodetic-precision instruments, using %s. Plane coordinates were established in a local "
          "projection system and it was verified that the polygon closure met the technical "
          "tolerances established for this type of cadastral work. The cartographic sheet used for "
          "this survey was %s." % (equip, _g(meta, "sheet")))
    return p1 + "\n\n" + p2 + "\n\n" + p3

def gen_plan_text(meta, sides, comp, lang, dec, vara_len):
    m2, v2 = effective_areas(meta, comp, vara_len)
    lot = (_g(meta, "lot_num", "?") + " " + _g(meta, "lot_name", "")).strip()
    if lang == "es":
        H = ("DATOS DE POLIGONAL", "Lado", "Distancia Mts", "Rumbo", "Colindante")
        lbls = ["Propietario", "Área", "Ubicación", "Total de Lotes",
                "Trabajo de Campo y oficina", "Escala", "Equipo usado", "Hoja Cartográfica", "Fecha"]
        calc = "Verificación: Área calculada %s M2 | Perímetro %s m | Cierre lineal %.3f m | Precisión 1:%s"
    else:
        H = ("TRAVERSE DATA", "Side", "Distance (m)", "Bearing", "Adjoining")
        lbls = ["Owner", "Area", "Location", "Total Lots", "Field and office work",
                "Scale", "Equipment used", "Cartographic sheet", "Date"]
        calc = "Verification: Computed area %s M2 | Perimeter %s m | Linear closure %.3f m | Precision 1:%s"
    lines = ["%s — %s %s" % (H[0], "LOTE" if lang == "es" else "LOT", lot), "",
             "%-6s %-14s %-18s %s" % H[1:]]
    for s in sides:
        lines.append("%-6s %-14s %-18s %s" % ("%d-%d" % (s["a"], s["b"]),
                     fmt_dist(s["dist"], dec), fmt_bearing(s["az"]), s.get("nb", "")))
    lines.append("")
    prec = "∞" if (comp and comp["prec"] == float("inf")) else ("%d" % round(comp["prec"]) if comp else "-")
    vals = [_g(meta, "owner"), "%.2f M2   /   %.2f V2" % (m2, v2),
            "%s, %s" % (_g(meta, "muni"), _g(meta, "depto")), _g(meta, "total_lots", "1"),
            "%s %s   %s %s" % (_g(meta, "title", "Ing."), _g(meta, "surveyor"),
                               _g(meta, "lic_body", "C.I.C.H."), _g(meta, "lic_no")),
            "1:%s" % _g(meta, "scale", "1000"), _g(meta, "equip"), _g(meta, "sheet"),
            date_display(str(meta.get("date", "")), lang)]
    for l, v in zip(lbls, vals): lines.append("%s: %s" % (l, v))
    if comp and sides:
        lines += ["", calc % ("%.2f" % comp["area"], "%.2f" % comp["per"], comp["err"], prec)]
    return "\n".join(lines)

def gen_document(meta, sides, comp, style, lang, dec, vara_len):
    if style == "narrative": return gen_narrative(meta, sides, comp, lang, dec, vara_len)
    if style == "plan": return gen_plan_text(meta, sides, comp, lang, dec, vara_len)
    return (gen_plan_text(meta, sides, comp, lang, dec, vara_len) + "\n\n" + "-" * 70 +
            "\n\n" + gen_narrative(meta, sides, comp, lang, dec, vara_len))

# -------------------------------- exporters ---------------------------------
def _pdf_safe(t):
    return t.translate(_FULLWIDTH).encode("latin-1", "replace").decode("latin-1")

def build_pdf(path, meta, sides, comp, style, lang, dec, vara_len):
    from fpdf import FPDF

    class PlanPDF(FPDF):
        def __init__(self, foot):
            super().__init__(format="letter"); self.foot = foot
        def footer(self):
            self.set_y(-14); self.set_font("helvetica", "", 8)
            self.cell(0, 5, _pdf_safe("%s  |  %d/{nb}" % (self.foot, self.page_no())), align="C")

    m2, v2 = effective_areas(meta, comp, vara_len)
    lot = (_g(meta, "lot_num", "?") + " " + _g(meta, "lot_name", "")).strip()
    pdf = PlanPDF("%s - %s" % (_g(meta, "owner", ""), _g(meta, "sheet", "")))
    pdf.alias_nb_pages(); pdf.set_margins(18, 16, 18); pdf.set_auto_page_break(True, margin=18)

    def sketch_page():
        pdf.add_page(); pdf.set_font("helvetica", "B", 13)
        pdf.cell(0, 9, _pdf_safe(("PLANO CATASTRAL — LOTE %s" if lang == "es" else "CADASTRAL PLAN — LOT %s") % lot), align="C")
        pdf.ln(11)
        bx, by, bw, bh = 18, 27, 179, 90
        pdf.set_line_width(0.3); pdf.rect(bx, by, bw, bh)
        if comp and len(sides) >= 2:
            verts = comp["verts"]
            ns = [v[0] for v in verts]; es = [v[1] for v in verts]
            dn = (max(ns) - min(ns)) or 1.0; de = (max(es) - min(es)) or 1.0
            sc = min((bw - 24) / de, (bh - 24) / dn)
            ox = bx + bw / 2 - (min(es) + de / 2) * sc
            oy = by + bh / 2 + (min(ns) + dn / 2) * sc
            pt = lambda n, e: (ox + e * sc, oy - n * sc)
            cn = sum(ns) / len(ns); ce = sum(es) / len(es)
            pdf.set_line_width(0.5)
            for i in range(len(sides)):
                x1, y1 = pt(*verts[i]); x2, y2 = pt(*verts[i + 1]); pdf.line(x1, y1, x2, y2)
            pdf.set_font("helvetica", "", 7)
            for i, (n, e) in enumerate(verts[:-1]):
                x, y = pt(n, e); pdf.text(x + 1.2, y - 1.2, str(sides[i]["a"]))
            pdf.set_font("helvetica", "", 6)
            for i, s in enumerate(sides):
                n1, e1 = verts[i]; n2, e2 = verts[i + 1]
                mn, me = (n1 + n2) / 2, (e1 + e2) / 2
                x, y = pt(mn, me)
                vn, ve = mn - cn, me - ce; vl = math.hypot(vn, ve) or 1.0
                pdf.text(x + (ve / vl) * 3.0, y - (vn / vl) * 3.0, _pdf_safe(fmt_dist(s["dist"], dec)))
            ax, ay = bx + bw - 8, by + 14
            pdf.set_line_width(0.4)
            pdf.line(ax, ay + 8, ax, ay); pdf.line(ax, ay, ax - 1.5, ay + 3); pdf.line(ax, ay, ax + 1.5, ay + 3)
            pdf.set_font("helvetica", "B", 8); pdf.text(ax - 2, ay - 1.5, "N")
            nice = 1.0
            for cand in (1, 2, 5, 10, 20, 50, 100, 200, 500, 1000):
                if cand <= 25.0 / sc: nice = cand
            bar = nice * sc; sx, sy = bx + 6, by + bh - 6
            pdf.set_line_width(0.6)
            pdf.line(sx, sy, sx + bar, sy); pdf.line(sx, sy - 1.5, sx, sy + 1.5); pdf.line(sx + bar, sy - 1.5, sx + bar, sy + 1.5)
            pdf.set_font("helvetica", "", 6)
            pdf.text(sx, sy - 2, _pdf_safe("%g m" % nice))
            pdf.text(sx + bar + 3, sy, _pdf_safe("1:%d" % int(round(1000.0 / sc))))
        pdf.set_y(by + bh + 4); pdf.set_font("helvetica", "B", 10)
        pdf.cell(0, 6, _pdf_safe("Datos de Poligonal" if lang == "es" else "Traverse Data")); pdf.ln(7)
        widths = (16, 26, 46, 91)
        heads = ("Lado", "Distancia Mts", "Rumbo", "Colindante") if lang == "es" else ("Side", "Distance (m)", "Bearing", "Adjoining")
        def table_header():
            pdf.set_font("helvetica", "B", 8)
            for w, h in zip(widths, heads): pdf.cell(w, 6, _pdf_safe(h), border=1)
            pdf.ln(6)
        table_header(); pdf.set_font("helvetica", "", 8)
        for s in sides:
            if pdf.get_y() > 252:
                pdf.add_page(); table_header(); pdf.set_font("helvetica", "", 8)
            for w, v in zip(widths, ("%d-%d" % (s["a"], s["b"]), fmt_dist(s["dist"], dec), fmt_bearing(s["az"]), s.get("nb", ""))):
                pdf.cell(w, 5, _pdf_safe(v), border=1)
            pdf.ln(5)
        if pdf.get_y() > 225: pdf.add_page()
        pdf.ln(3)
        labels = (["Propietario", "Área", "Ubicación", "Total de Lotes", "Trabajo de Campo y oficina",
                   "Colegiación", "Escala", "Equipo usado", "Hoja Cartográfica", "Fecha"] if lang == "es" else
                  ["Owner", "Area", "Location", "Total Lots", "Field and office work", "License",
                   "Scale", "Equipment used", "Cartographic sheet", "Date"])
        vals = [_g(meta, "owner"), "%.2f M2  /  %.2f V2" % (m2, v2),
                "%s, %s" % (_g(meta, "muni"), _g(meta, "depto")), _g(meta, "total_lots", "1"),
                "%s %s" % (_g(meta, "title", "Ing."), _g(meta, "surveyor")),
                "%s %s" % (_g(meta, "lic_body", "C.I.C.H."), _g(meta, "lic_no")),
                "1:%s" % _g(meta, "scale", "1000"), _g(meta, "equip"), _g(meta, "sheet"),
                date_display(str(meta.get("date", "")), lang)]
        for lbl, val in zip(labels, vals):
            if pdf.get_y() > 258: pdf.add_page()
            pdf.set_font("helvetica", "B", 8.5); pdf.cell(52, 5.5, _pdf_safe(lbl + ":"), border=1)
            pdf.set_font("helvetica", "", 8.5); pdf.cell(127, 5.5, _pdf_safe(val), border=1); pdf.ln(5.5)

    def narrative_pages():
        pdf.add_page(); pdf.set_font("helvetica", "B", 12)
        pdf.cell(0, 8, _pdf_safe(("DESCRIPCIÓN CATASTRAL — LOTE %s" if lang == "es" else "CADASTRAL DESCRIPTION — LOT %s") % lot), align="C")
        pdf.ln(10); pdf.set_font("helvetica", "", 10)
        for para in gen_narrative(meta, sides, comp, lang, dec, vara_len).split("\n\n"):
            pdf.multi_cell(0, 5.2, _pdf_safe(para)); pdf.ln(2.5)

    if style in ("plan", "complete"): sketch_page()
    if style in ("narrative", "complete"): narrative_pages()
    pdf.output(path)
    return path

def build_dxf(path, sides, comp):
    lines = ["0", "SECTION", "2", "HEADER", "9", "$ACADVER", "1", "AC1009",
             "0", "ENDSEC", "0", "SECTION", "2", "ENTITIES"]
    verts = comp["verts"]
    for i in range(len(sides)):
        n1, e1 = verts[i]; n2, e2 = verts[i + 1]
        lines += ["0", "LINE", "8", "POLIGONAL", "10", "%.4f" % e1, "20", "%.4f" % n1,
                  "30", "0.0", "11", "%.4f" % e2, "21", "%.4f" % n2, "31", "0.0"]
    for i, (n, e) in enumerate(verts[:-1]):
        lines += ["0", "TEXT", "8", "VERTICES", "10", "%.4f" % (e + 1.0),
                  "20", "%.4f" % (n + 1.0), "30", "0.0", "40", "2.5", "1", str(sides[i]["a"])]
    lines += ["0", "ENDSEC", "0", "EOF"]
    with open(path, "w", encoding="ascii", errors="replace") as f:
        f.write("\n".join(lines) + "\n")
    return path

def build_csv(path, sides, comp, lang, dec):
    import csv
    heads = (["Lado", "Distancia_Mts", "Rumbo", "Azimut", "Colindante", "dN", "dE", "N", "E"]
             if lang == "es" else ["Side", "Distance_m", "Bearing", "Azimuth", "Adjoining", "dN", "dE", "N", "E"])
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f); w.writerow(heads)
        for i, s in enumerate(sides):
            n, e = comp["verts"][i]
            w.writerow(["%d-%d" % (s["a"], s["b"]), fmt_dist(s["dist"], dec), fmt_bearing(s["az"]),
                        "%.6f" % s["az"], s.get("nb", ""), "%.4f" % comp["dn"][i],
                        "%.4f" % comp["de"][i], "%.4f" % n, "%.4f" % e])
    return path

def project_json(meta, sides):
    return {"app": "cadastral-converter", "version": 1, "meta": dict(meta), "sides": [dict(s) for s in sides]}

# --------------------------------- samples ----------------------------------
SAMPLE_L27 = '''Con el plano cartográfico elaborado debidamente firmado y sellado por el Ing. Civil JUVINI EDGARDO GODOY MEDINA, con colegiación en el C.I.C.H. número 3215, se describe el inmueble conocido como Lote 27 La Cortina. Este terreno tiene un área de tres mil trescientos treinta y siete punto cuarenta y seis metros cuadrados(3337.46 M2), equivalente a cuatro mil setecientos ochenta y seis punto setenta y nueve varas cuadradas(4786.79 V2). La propiedad se encuentra en el municipio de Yauyupe, Departamento de El Paraíso, y pertenece a la Alcaldía Municipal de Yauyupe. Sus colindantes generales incluyen a Wilberto Sierra y el Lote 28 de Alcaldía municipal. Además, el terreno colinda con una Calle y un Camino de Herradura, y se referencia por el Cerro Cusmatú.
Los detalles de la poligonal, incluyendo rumbos y distancias, son los siguientes: Del punto(1-2), rumbo Norte(N2°52 ' 27.07"E) Este, la distancia es de ocho punto cero dos metros(8.02 Mts).
Del punto(2-3), rumbo Sur(S31°30 ' 36.19"E) Este, la distancia es de quince punto cincuenta y cinco metros(15.55 Mts). Del punto(3-4), rumbo Sur(S55°58 ' 37.74"E) Este, la distancia es de trece punto cincuenta y tres metros(13.53 Mts). Del punto(4-5), rumbo Norte(N84°44 '
35.83"E)
Este, la distancia es de treinta y siete punto cincuenta y cuatro metros(37.54 Mts). Del punto (5-6), rumbo Sur(S64°06 ' 34.42"E) Este, la distancia es de diecisiete punto cuarenta y ocho metros(17.48 Mts). Del punto(6-7), rumbo Sur(S79°56 ' 40.96"E) Este, la distancia es de cincuenta y ocho punto veinte metros(58.20 Mts). Este tramo colinda con la propiedad de Wilberto Sierra. Del punto(7-8), rumbo Norte(N85°28 ' 16.60"E) Este, la distancia es de catorce punto cincuenta y ocho metros(14.58 Mts). Este tramo también colinda con la propiedad de Wilberto Sierra. Del punto(8-9), rumbo Sur(S84°24 ' 50.39"E) Este, la distancia es de cincuenta y cinco punto treinta y tres metros(55.33 Mts). Este tramo colinda con la propiedad de Wilberto Sierra. Del punto(9-10), rumbo Norte(N84°41 ' 38.47"E) Este, la distancia es de treinta y nueve punto cuarenta y un metros(39.41 Mts). Este tramo colinda con el Lote 28 de Alcaldía municipal. Del punto(10-11), rumbo Sur(S29°51 ' 24.33"W) Oeste, la distancia es de tres punto veintiún metros(3.21 Mts). Este tramo colinda con el Camino de Herradura. Del punto(11-12), rumbo Sur(S79°37 ' 24.02"W) Oeste, la distancia es de noventa y seis punto cero cinco metros (96.05 Mts). Este tramo colinda con el Camino de Herradura. Del punto(12-13), rumbo Norte (N79°15 ' 10.42"W) Oeste, la distancia es de ciento veinticinco punto veintiún metros(125.21 Mts). Este tramo colinda con el Camino de Herradura. Y finalmente, del punto(13-1), rumbo Norte(N39°05 ' 01.23"W) Oeste, la distancia es de treinta y uno punto cincuenta y seis metros (31.56 Mts). Este tramo colinda con la Calle.
Las medidas y datos aquí presentados provienen de un levantamiento topográfico ejecutado
con instrumentos de precisión geodésica, utilizando una Estación GPS Diferencial. Se
establecieron coordenadas planas en sistema de proyección local y se verificó que el cierre del
polígono cumpliera con las tolerancias técnicas establecidas para este tipo de trabajos
catastrales. La hoja cartográfica empleada para este levantamiento fue la 1636_wgs84.sid.'''

SAMPLE_L26 = '''Datos de Poligonal
 
Lado Distancia Mts       Rumbo51-2    78.38    N89°50'28.93"E A     Jose       2-3    20.41    N62° 13'20.99"E3-4    28.89    N2°21'43.02"E4-5    19.34    N69*55'55.15"E5-6    44.59    S32°14'05.37"E6-7    29.17    S80°23'59.06"W7-8    82.03    S18°50*25.89"W Jose FFlores               3                                                                8-9     42.91    S73°13'28.80"W6                         9-10    7.82    N65°47'50.29"W1                                                                   210-11    17.77    N12°17'48.14"E711-12   26.70    N36°31'27.53"W12-13   40.86    N48°15'03.06"W13-113                 Palma         19.26    N19*40'58.22"E Q Area：7788.33m2                             La Montana Predio Municipal Area：11，170.49                                    inea Calle PTelegraf/60011  Nelson Sanchez y NormaLi Poligonal8Propietario： Alcaldia Municipal de Total de Lotes：110                                                                                            Yauyupe9D                                                                           Trabajo de Campo y oficina：Ing. Juvini Edgardo Godoy Medina        Escala 1：1000CICH 3215Plano Equipo usodo GPS Gormin Etrex 20x1/1Hojo Cortografico 1636_wgs84.sid     Ubicacion： Yauyupe， El Paraiso 
FECHA： 21 de Julio 2025'''

SAMPLE_COORDS = '''Vertice  Norte     Este
1  1000.00  1000.00
2  1100.00  1000.00
3  1100.00  1150.00
4  1000.00  1150.00'''

SAMPLE_AZ = '''1-2  100.00  0.0000
2-3  150.00  90.0000
3-4  100.00  180.0000
4-1  150.00  270.0000'''

# ================================ GUI =======================================
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading, queue, logging, traceback

LANG = {"en": {
    "app_title": "Cadastral Converter — Municipal Land Descriptions",
    "m_file": "File", "m_edit": "Edit", "m_examples": "Examples", "m_tools": "Tools",
    "m_language": "Language", "m_help": "Help",
    "mi_new": "New project", "mi_open": "Open project…", "mi_save": "Save project",
    "mi_saveas": "Save project as…", "mi_import": "Import data file…", "mi_export": "Export",
    "mi_pdf_narr": "PDF — Narrative description", "mi_pdf_plan": "PDF — Plan sheet (table + sketch)",
    "mi_pdf_full": "PDF — Complete (plan + narrative)", "mi_txt": "TXT — Document text",
    "mi_csv": "CSV — Traverse data", "mi_json": "JSON — Project", "mi_dxf": "DXF — CAD polygon (R12)",
    "mi_exit": "Exit", "mi_paste": "Paste input from clipboard", "mi_copy": "Copy document to clipboard",
    "mi_clear": "Clear all", "mi_ex27": "Load Lote 27 La Cortina (narrative)",
    "mi_ex26": "Load Lote 26 Copantillo (plan table)", "mi_excoords": "Load coordinate demo",
    "mi_exaz": "Load azimuth demo", "mi_parse": "Detect && parse input", "mi_validate": "Validate project",
    "mi_bowditch": "Adjust closure (Bowditch)", "mi_netdate": "Fetch network date",
    "mi_check": "Check connection", "mi_en": "English", "mi_es": "Español",
    "mi_about": "About", "mi_guide": "Quick guide", "mi_build": "Build .exe instructions",
    "tb_lang": "Language:", "tb_parse": "Parse input", "tb_validate": "Validate", "tb_pdf": "Export PDF",
    "tab_input": "1. Input && Details", "tab_traverse": "2. Traverse && Results", "tab_sketch": "3. Sketch",
    "tab_preview": "4. Document preview", "tab_network": "5. Network", "tab_settings": "6. Settings",
    "in_hint": "Paste ANY data: traverse table, narrative description, bearings, azimuths, coordinates (N E) or a JSON project. Detection is automatic.",
    "in_parse": "Detect && parse", "in_file": "Load file…", "in_paste": "Paste", "in_clear": "Clear",
    "in_mode": "Input mode:", "mode_auto": "Auto-detect", "mode_table": "Traverse table",
    "mode_narr": "Narrative text", "mode_az": "Distance + azimuth", "mode_ne": "Coordinates N,E",
    "mode_en": "Coordinates E,N", "mode_json": "JSON project", "in_detected": "Detected: {kind}",
    "f_prop": "Property", "p_num": "Lot number:", "p_name": "Lot name:", "p_owner": "Owner:",
    "p_muni": "Municipality:", "p_depto": "Department:", "p_country": "Country:",
    "p_ref": "Reference landmark:", "p_streets": "Streets / roads:", "p_lots": "Total lots:",
    "p_m2": "Area m² (override):", "p_v2": "Area v² (override):",
    "p_hint": "Leave areas empty to use the computed polygon area.",
    "f_surv": "Surveyor && plan", "s_title": "Title:", "s_name": "Surveyor:", "s_body": "License body:",
    "s_no": "License No.:", "s_equip": "Equipment:", "s_scale": "Scale 1:", "s_sheet": "Cartographic sheet:",
    "s_date": "Date (YYYY-MM-DD):", "s_today": "Today", "s_net": "Network", "s_doclang": "Document language:",
    "s_style": "Document style:", "dl_auto": "Follow interface", "dl_es": "Español", "dl_en": "English",
    "st_narr": "Narrative description", "st_plan": "Plan sheet (table + sketch)", "st_full": "Complete (both)",
    "f_sides": "Traverse sides (select a row to edit)", "c_side": "Side", "c_brg": "Bearing",
    "c_dist": "Dist (m)", "c_dn": "ΔN", "c_de": "ΔE", "c_n": "N", "c_e": "E", "c_nb": "Adjoining",
    "f_edit": "Edit side", "e_brg": "Bearing:", "e_dist": "Distance (m):", "e_nb": "Adjoining:",
    "b_add": "Add", "b_upd": "Update", "b_del": "Delete", "b_up": "Up", "b_down": "Down",
    "b_reverse": "Reverse order", "b_clearsides": "Clear sides", "f_metrics": "Computed verification",
    "m_sides": "Sides:", "m_per": "Perimeter:", "m_area": "Computed area:", "m_v2": "Area in v²:",
    "m_close": "Closure ΔN / ΔE:", "m_prec": "Linear closure / precision:", "m_tol": "Tolerance 1:{tol}:",
    "m_inter": "Self-intersections:", "v_pass": "PASS", "v_fail": "FAIL", "v_none": "—",
    "b_bowditch": "Adjust closure (Bowditch)", "k_fit": "Fit", "k_zin": "Zoom +", "k_zout": "Zoom −",
    "k_labels": "Distances", "k_nb": "Adjoining names", "k_grid": "Grid",
    "k_hint": "Drag to pan · mouse wheel to zoom · north is up",
    "pv_regen": "Regenerate", "pv_copy": "Copy", "pv_save": "Save TXT…", "pv_pdf": "Export PDF…",
    "pv_hint": "Live preview of the generated document.",
    "n_conn": "Connection", "n_status": "Status:", "n_check": "Check now",
    "n_geo": "Geocoding (OpenStreetMap Nominatim)", "n_query": "Place:", "n_search": "Search",
    "n_apply": "Apply selected to fields", "n_lat": "Latitude:", "n_lon": "Longitude:",
    "n_rev": "Reverse geocode", "n_time": "Official date", "n_fetch": "Fetch network date (Tegucigalpa)",
    "n_lib": "PDF engine", "n_libbtn": "Check fpdf2 version online", "n_hook": "Webhook delivery",
    "n_url": "Endpoint URL:", "n_token": "Bearer token (optional):", "n_test": "Send test ping",
    "n_upload": "Upload last exported PDF",
    "n_note": "Privacy: only the place text you search is sent to Nominatim; PDF upload goes only to the URL you configure. Everything else works fully offline.",
    "st_online": "Online", "st_offline": "Offline", "st_unknown": "Unknown", "st_checking": "Checking…",
    "f_opts": "Options", "o_tol": "Closure tolerance 1:", "o_vara": "Vara length (m):",
    "o_n0": "Start North:", "o_e0": "Start East:", "o_dec": "Decimals:",
    "o_autoparse": "Auto-parse after paste / file load", "o_autopreview": "Live document preview",
    "o_openafter": "Open file after export", "o_autosave": "Restore session on startup",
    "o_save": "Save settings", "o_reset": "Reset defaults", "o_folder": "Open data folder",
    "o_datafolder": "Data folder: {path}", "ready": "Ready.",
    "msg_parsed": "Parsed {n} sides ({kind}). Metadata auto-filled where found.",
    "msg_parsed_skip": "Parsed {n} sides. Some invalid bearings skipped; labels renumbered sequentially.",
    "msg_none": "No usable survey data found. Check the quick guide for supported formats.",
    "msg_exported": "Exported: {path}", "msg_exporterr": "Export failed: {e}",
    "msg_needsides": "At least 3 sides are required to compute an area and export.",
    "msg_needfpdf": "The fpdf2 library is required for PDF export.\nInstall it with:\n\npip install fpdf2\n\n(Install it before running PyInstaller so it is bundled into the .exe.)",
    "msg_missing": "Missing fields: {fields}",
    "msg_closure": "Closure precision 1:{prec} is below the tolerance 1:{tol}.",
    "msg_inter": "The polygon self-intersects ({n} crossing(s)).",
    "msg_areadiff": "Manual area differs from computed area by {d}%.",
    "msg_validok": "Validation passed. Closure 1:{prec}, area {area} m².",
    "msg_askcontinue": "Issues were found:\n\n{issues}\n\nContinue anyway?",
    "msg_saved": "Project saved: {path}", "msg_loaded": "Project loaded: {path}",
    "msg_new": "New project created.", "msg_cleared": "Cleared.", "msg_copied": "Document copied to clipboard.",
    "msg_netok": "Connection OK ({host}).", "msg_netfail": "Network error: {e}",
    "msg_geonone": "No results for that place.",
    "msg_geoapplied": "Location applied: {place} (lat {lat}, lon {lon}). UTM zone {zone}{hem}.",
    "msg_timeok": "Network date applied: {date}", "msg_timefail": "Could not fetch network time: {e}",
    "msg_libok": "fpdf2 installed: {cur} · latest on PyPI: {latest}", "msg_libfail": "Version check failed: {e}",
    "msg_hookok": "Webhook test OK — HTTP {code}. {body}", "msg_hookfail": "Webhook test failed: {e}",
    "msg_nopdf": "Export a PDF first, then upload it.", "msg_uploadok": "PDF uploaded — HTTP {code}. {body}",
    "msg_uploadfail": "Upload failed: {e}", "msg_settsaved": "Settings saved.",
    "msg_setreset": "Settings reset to defaults.",
    "msg_adj": "Bowditch adjustment applied. Closure {before} m → {after} m.",
    "msg_adjnone": "Closure is already within numerical precision; nothing to adjust.",
    "msg_confirmnew": "Discard the current project and start a new one?",
    "msg_confirmclear": "Remove all traverse sides?",
    "msg_err": "Error", "msg_info": "Information", "msg_warn": "Warning", "msg_ok": "Done",
    "msg_badbearing": "Invalid bearing. Use N/S d°m's\" E/W or an azimuth 0–360.",
    "msg_baddist": "Invalid distance. Use a positive number.", "msg_selectside": "Select a side in the table first.",
    "about_title": "About", "guide_title": "Quick guide", "build_title": "Build a standalone .exe",
    "about_text": "Cadastral Converter {ver}\n\nConverts any survey input into the municipal cadastral\ndocument format: narrative description with numbers spelled\nout, Datos de Poligonal table, closure and area verification,\nplan sketch and exports.\n\nPDF engine: fpdf2 (pure Python, PyInstaller-friendly).\nNetwork: connection check, OSM Nominatim geocoding,\nnetwork date, PyPI version check, webhook upload.\n\nSettings and session are stored in your user data folder,\nso the packaged .exe works from any location.",
    "guide_text": "SUPPORTED INPUTS (auto-detected)\n\n1) Traverse table — one row per side, any separators:\n   1-2  78.38  N89°50'28.93\"E  Jose Flores\n   Bearing styles: N89°50'28.93\"E · N89-50-28.93E ·\n   N 89 50 28.93 E · 89°50'28.93\"NE · azimuth 89.8414\n   Degree marks °, º or * and comma decimals accepted.\n   Trailing text after the bearing becomes the adjoining owner.\n\n2) Narrative description — paste a full document like the\n   Lote 27 example; sides, owners, areas and metadata are\n   extracted automatically (Spanish or English).\n\n3) Distance + azimuth — one side per line:\n   1-2  100.00  90.0\n\n4) Vertex coordinates — one point per line (N E or E N):\n   1  1000.00  1000.00\n   Sides, bearings and distances are derived and auto-closed.\n\n5) JSON project saved by this app.\n\nWORKFLOW\nPaste → Parse → review Traverse & Results → edit sides or\nmetadata → Preview → Export PDF / TXT / CSV / JSON / DXF.\nBowditch adjusts closure proportionally to side length.\n1 vara = configurable (default 0.835 m).",
    "build_text": "Build a single-file Windows executable:\n\n1) Install dependencies:\n   pip install fpdf2 pyinstaller\n\n2) Build:\n   pyinstaller --onefile --noconsole --name CadastralConverter cadastral_converter.py\n\n3) Find the .exe in the dist folder.\n\nNotes:\n· fpdf2 is pure Python and is bundled automatically.\n· Settings, session and log live in %APPDATA%/CadastralConverter,\n  so the .exe needs no writable install folder and no assets.\n· Network features use only the Python standard library.\n· DPI awareness is enabled automatically on Windows.",
    "lang_en": "English", "lang_es": "Español",
    "kind_table": "traverse table", "kind_narrative": "narrative", "kind_coords_ne": "coordinates N,E",
    "kind_coords_en": "coordinates E,N", "kind_azimuth": "distance + azimuth", "kind_json": "JSON project",
    "kind_unknown": "unknown"},
"es": {
    "app_title": "Conversor Catastral — Descripciones Municipales",
    "m_file": "Archivo", "m_edit": "Editar", "m_examples": "Ejemplos", "m_tools": "Herramientas",
    "m_language": "Idioma", "m_help": "Ayuda",
    "mi_new": "Nuevo proyecto", "mi_open": "Abrir proyecto…", "mi_save": "Guardar proyecto",
    "mi_saveas": "Guardar proyecto como…", "mi_import": "Importar archivo de datos…", "mi_export": "Exportar",
    "mi_pdf_narr": "PDF — Descripción narrativa", "mi_pdf_plan": "PDF — Plano (tabla + croquis)",
    "mi_pdf_full": "PDF — Completo (plano + narrativa)", "mi_txt": "TXT — Texto del documento",
    "mi_csv": "CSV — Datos de poligonal", "mi_json": "JSON — Proyecto", "mi_dxf": "DXF — Polígono CAD (R12)",
    "mi_exit": "Salir", "mi_paste": "Pegar entrada del portapapeles", "mi_copy": "Copiar documento al portapapeles",
    "mi_clear": "Limpiar todo", "mi_ex27": "Cargar Lote 27 La Cortina (narrativa)",
    "mi_ex26": "Cargar Lote 26 Copantillo (tabla de plano)", "mi_excoords": "Cargar demo de coordenadas",
    "mi_exaz": "Cargar demo de azimuts", "mi_parse": "Detectar y analizar entrada", "mi_validate": "Validar proyecto",
    "mi_bowditch": "Ajustar cierre (Bowditch)", "mi_netdate": "Obtener fecha de red",
    "mi_check": "Verificar conexión", "mi_en": "English", "mi_es": "Español",
    "mi_about": "Acerca de", "mi_guide": "Guía rápida", "mi_build": "Instrucciones para crear .exe",
    "tb_lang": "Idioma:", "tb_parse": "Analizar entrada", "tb_validate": "Validar", "tb_pdf": "Exportar PDF",
    "tab_input": "1. Entrada y Detalles", "tab_traverse": "2. Poligonal y Resultados", "tab_sketch": "3. Croquis",
    "tab_preview": "4. Vista del documento", "tab_network": "5. Red", "tab_settings": "6. Ajustes",
    "in_hint": "Pegue CUALQUIER dato: tabla de poligonal, descripción narrativa, rumbos, azimuts, coordenadas (N E) o un proyecto JSON. La detección es automática.",
    "in_parse": "Detectar y analizar", "in_file": "Cargar archivo…", "in_paste": "Pegar", "in_clear": "Limpiar",
    "in_mode": "Modo de entrada:", "mode_auto": "Detección automática", "mode_table": "Tabla de poligonal",
    "mode_narr": "Texto narrativo", "mode_az": "Distancia + azimut", "mode_ne": "Coordenadas N,E",
    "mode_en": "Coordenadas E,N", "mode_json": "Proyecto JSON", "in_detected": "Detectado: {kind}",
    "f_prop": "Propiedad", "p_num": "Número de lote:", "p_name": "Nombre del lote:", "p_owner": "Propietario:",
    "p_muni": "Municipio:", "p_depto": "Departamento:", "p_country": "País:",
    "p_ref": "Referencia:", "p_streets": "Calles / caminos:", "p_lots": "Total de lotes:",
    "p_m2": "Área m² (manual):", "p_v2": "Área v² (manual):",
    "p_hint": "Deje las áreas vacías para usar el área calculada del polígono.",
    "f_surv": "Topógrafo y plano", "s_title": "Título:", "s_name": "Topógrafo:", "s_body": "Colegiación:",
    "s_no": "No. de colegiación:", "s_equip": "Equipo:", "s_scale": "Escala 1:", "s_sheet": "Hoja cartográfica:",
    "s_date": "Fecha (AAAA-MM-DD):", "s_today": "Hoy", "s_net": "Red", "s_doclang": "Idioma del documento:",
    "s_style": "Estilo del documento:", "dl_auto": "Seguir interfaz", "dl_es": "Español", "dl_en": "English",
    "st_narr": "Descripción narrativa", "st_plan": "Plano (tabla + croquis)", "st_full": "Completo (ambos)",
    "f_sides": "Lados de la poligonal (seleccione una fila para editar)", "c_side": "Lado", "c_brg": "Rumbo",
    "c_dist": "Dist (m)", "c_dn": "ΔN", "c_de": "ΔE", "c_n": "N", "c_e": "E", "c_nb": "Colindante",
    "f_edit": "Editar lado", "e_brg": "Rumbo:", "e_dist": "Distancia (m):", "e_nb": "Colindante:",
    "b_add": "Agregar", "b_upd": "Actualizar", "b_del": "Eliminar", "b_up": "Subir", "b_down": "Bajar",
    "b_reverse": "Invertir orden", "b_clearsides": "Limpiar lados", "f_metrics": "Verificación calculada",
    "m_sides": "Lados:", "m_per": "Perímetro:", "m_area": "Área calculada:", "m_v2": "Área en v²:",
    "m_close": "Cierre ΔN / ΔE:", "m_prec": "Cierre lineal / precisión:", "m_tol": "Tolerancia 1:{tol}:",
    "m_inter": "Auto-intersecciones:", "v_pass": "CUMPLE", "v_fail": "NO CUMPLE", "v_none": "—",
    "b_bowditch": "Ajustar cierre (Bowditch)", "k_fit": "Encuadrar", "k_zin": "Acercar", "k_zout": "Alejar",
    "k_labels": "Distancias", "k_nb": "Colindantes", "k_grid": "Cuadrícula",
    "k_hint": "Arrastre para mover · rueda para zoom · el norte es arriba",
    "pv_regen": "Regenerar", "pv_copy": "Copiar", "pv_save": "Guardar TXT…", "pv_pdf": "Exportar PDF…",
    "pv_hint": "Vista en vivo del documento generado.",
    "n_conn": "Conexión", "n_status": "Estado:", "n_check": "Verificar ahora",
    "n_geo": "Geocodificación (OpenStreetMap Nominatim)", "n_query": "Lugar:", "n_search": "Buscar",
    "n_apply": "Aplicar selección a los campos", "n_lat": "Latitud:", "n_lon": "Longitud:",
    "n_rev": "Geocodificación inversa", "n_time": "Fecha oficial", "n_fetch": "Obtener fecha de red (Tegucigalpa)",
    "n_lib": "Motor PDF", "n_libbtn": "Verificar versión de fpdf2 en línea", "n_hook": "Entrega por webhook",
    "n_url": "URL del endpoint:", "n_token": "Token Bearer (opcional):", "n_test": "Enviar ping de prueba",
    "n_upload": "Subir el último PDF exportado",
    "n_note": "Privacidad: solo el texto del lugar buscado se envía a Nominatim; el PDF se sube únicamente a la URL que usted configure. Todo lo demás funciona sin conexión.",
    "st_online": "En línea", "st_offline": "Sin conexión", "st_unknown": "Desconocido", "st_checking": "Verificando…",
    "f_opts": "Opciones", "o_tol": "Tolerancia de cierre 1:", "o_vara": "Longitud de vara (m):",
    "o_n0": "Norte inicial:", "o_e0": "Este inicial:", "o_dec": "Decimales:",
    "o_autoparse": "Analizar automáticamente tras pegar / cargar", "o_autopreview": "Vista previa en vivo",
    "o_openafter": "Abrir archivo tras exportar", "o_autosave": "Restaurar sesión al iniciar",
    "o_save": "Guardar ajustes", "o_reset": "Restaurar predeterminados", "o_folder": "Abrir carpeta de datos",
    "o_datafolder": "Carpeta de datos: {path}", "ready": "Listo.",
    "msg_parsed": "Se analizaron {n} lados ({kind}). Metadatos completados donde se encontraron.",
    "msg_parsed_skip": "Se analizaron {n} lados. Algunos rumbos inválidos omitidos; lados renumerados.",
    "msg_none": "No se encontraron datos topográficos utilizables. Consulte la guía rápida.",
    "msg_exported": "Exportado: {path}", "msg_exporterr": "Error al exportar: {e}",
    "msg_needsides": "Se requieren al menos 3 lados para calcular el área y exportar.",
    "msg_needfpdf": "La biblioteca fpdf2 es necesaria para exportar PDF.\nInstálela con:\n\npip install fpdf2\n\n(Instálela antes de ejecutar PyInstaller para incluirla en el .exe.)",
    "msg_missing": "Campos faltantes: {fields}",
    "msg_closure": "La precisión de cierre 1:{prec} es inferior a la tolerancia 1:{tol}.",
    "msg_inter": "El polígono se auto-interseca ({n} cruce(s)).",
    "msg_areadiff": "El área manual difiere del área calculada en {d}%.",
    "msg_validok": "Validación aprobada. Cierre 1:{prec}, área {area} m².",
    "msg_askcontinue": "Se encontraron problemas:\n\n{issues}\n\n¿Continuar de todos modos?",
    "msg_saved": "Proyecto guardado: {path}", "msg_loaded": "Proyecto cargado: {path}",
    "msg_new": "Nuevo proyecto creado.", "msg_cleared": "Limpio.", "msg_copied": "Documento copiado al portapapeles.",
    "msg_netok": "Conexión OK ({host}).", "msg_netfail": "Error de red: {e}",
    "msg_geonone": "Sin resultados para ese lugar.",
    "msg_geoapplied": "Ubicación aplicada: {place} (lat {lat}, lon {lon}). Zona UTM {zone}{hem}.",
    "msg_timeok": "Fecha de red aplicada: {date}", "msg_timefail": "No se pudo obtener la hora de red: {e}",
    "msg_libok": "fpdf2 instalado: {cur} · último en PyPI: {latest}", "msg_libfail": "Falló la verificación de versión: {e}",
    "msg_hookok": "Prueba de webhook OK — HTTP {code}. {body}", "msg_hookfail": "Falló la prueba de webhook: {e}",
    "msg_nopdf": "Exporte primero un PDF y luego súbalo.", "msg_uploadok": "PDF subido — HTTP {code}. {body}",
    "msg_uploadfail": "Falló la subida: {e}", "msg_settsaved": "Ajustes guardados.",
    "msg_setreset": "Ajustes restaurados.",
    "msg_adj": "Ajuste Bowditch aplicado. Cierre {before} m → {after} m.",
    "msg_adjnone": "El cierre ya está dentro de la precisión numérica; nada que ajustar.",
    "msg_confirmnew": "¿Descartar el proyecto actual y crear uno nuevo?",
    "msg_confirmclear": "¿Eliminar todos los lados de la poligonal?",
    "msg_err": "Error", "msg_info": "Información", "msg_warn": "Advertencia", "msg_ok": "Listo",
    "msg_badbearing": "Rumbo inválido. Use N/S d°m's\" E/W o un azimut 0–360.",
    "msg_baddist": "Distancia inválida. Use un número positivo.", "msg_selectside": "Seleccione primero un lado de la tabla.",
    "about_title": "Acerca de", "guide_title": "Guía rápida", "build_title": "Crear un .exe independiente",
    "about_text": "Conversor Catastral {ver}\n\nConvierte cualquier dato topográfico al formato de\ndocumento catastral municipal: descripción narrativa con\nnúmeros en palabras, tabla de Datos de Poligonal,\nverificación de cierre y área, croquis y exportaciones.\n\nMotor PDF: fpdf2 (Python puro, compatible con PyInstaller).\nRed: verificación de conexión, geocodificación Nominatim,\nfecha de red, verificación de versión, subida por webhook.\n\nLos ajustes y la sesión se guardan en su carpeta de datos,\npor lo que el .exe funciona desde cualquier ubicación.",
    "guide_text": "ENTRADAS SOPORTADAS (detección automática)\n\n1) Tabla de poligonal — una fila por lado, cualquier separador:\n   1-2  78.38  N89°50'28.93\"E  Jose Flores\n   Estilos de rumbo: N89°50'28.93\"E · N89-50-28.93E ·\n   N 89 50 28.93 E · 89°50'28.93\"NE · azimut 89.8414\n   Se aceptan grados °, º o * y decimales con coma.\n   El texto tras el rumbo se toma como colindante.\n\n2) Descripción narrativa — pegue un documento completo como\n   el ejemplo del Lote 27; lados, colindantes, áreas y\n   metadatos se extraen automáticamente (español o inglés).\n\n3) Distancia + azimut — un lado por línea:\n   1-2  100.00  90.0\n\n4) Coordenadas de vértices — un punto por línea (N E o E N):\n   1  1000.00  1000.00\n   Los lados, rumbos y distancias se derivan y cierran solos.\n\n5) Proyecto JSON guardado por esta app.\n\nFLUJO\nPegar → Analizar → revisar Poligonal y Resultados → editar\nlados o metadatos → Vista previa → Exportar PDF/TXT/CSV/JSON/DXF.\nBowditch ajusta el cierre proporcionalmente a la longitud.\n1 vara = configurable (predeterminado 0.835 m).",
    "build_text": "Crear un ejecutable de Windows de un solo archivo:\n\n1) Instalar dependencias:\n   pip install fpdf2 pyinstaller\n\n2) Compilar:\n   pyinstaller --onefile --noconsole --name CadastralConverter cadastral_converter.py\n\n3) El .exe queda en la carpeta dist.\n\nNotas:\n· fpdf2 es Python puro y se incluye automáticamente.\n· Ajustes, sesión y registro viven en %APPDATA%/CadastralConverter,\n  por lo que el .exe no necesita carpeta de instalación escribible.\n· Las funciones de red usan solo la biblioteca estándar.\n· La conciencia DPI se activa automáticamente en Windows.",
    "lang_en": "English", "lang_es": "Español",
    "kind_table": "tabla de poligonal", "kind_narrative": "narrativa", "kind_coords_ne": "coordenadas N,E",
    "kind_coords_en": "coordenadas E,N", "kind_azimuth": "distancia + azimut", "kind_json": "proyecto JSON",
    "kind_unknown": "desconocido"}}

META_KEYS = ["lot_num", "lot_name", "owner", "muni", "depto", "country", "reference",
             "streets", "total_lots", "area_m2", "area_v2", "title", "surveyor",
             "lic_body", "lic_no", "equip", "scale", "sheet", "date"]
MODE_KEYS = ["auto", "table", "narrative", "azimuth", "coords_ne", "coords_en", "json"]
MODE_TR = ["mode_auto", "mode_table", "mode_narr", "mode_az", "mode_ne", "mode_en", "mode_json"]
STYLE_KEYS = ["narrative", "plan", "complete"]
STYLE_TR = ["st_narr", "st_plan", "st_full"]
DL_KEYS = ["auto", "es", "en"]
DL_TR = ["dl_auto", "dl_es", "dl_en"]

def default_settings():
    return {"lang": "en", "doc_lang": "es", "style": "complete", "tol": 5000,
            "vara": VARA_DEFAULT, "n0": 1000.0, "e0": 1000.0, "dec": 2,
            "autoparse": True, "autopreview": True, "openafter": True,
            "autosave": True, "hook_url": "", "hook_token": "", "geo": ""}

def data_dir():
    if os.name == "nt":
        base = os.environ.get("APPDATA", os.path.expanduser("~"))
        d = os.path.join(base, APP_NAME)
    else:
        d = os.path.join(os.path.expanduser("~"), ".cadastral_converter")
    try: os.makedirs(d, exist_ok=True)
    except Exception: pass
    return d

def _http(url, data=None, headers=None, timeout=8):
    import urllib.request
    h = {"User-Agent": "CadastralConverter/1.0 (tkinter desktop app)"}
    if headers: h.update(headers)
    req = urllib.request.Request(url, data=data, headers=h)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.status, r.read()

class App:
    def __init__(self, root):
        self.root = root
        self.reg = []
        self.q = queue.Queue()
        self._cbs = {}
        self.busy = set()
        self.sides = []
        self.comp = None
        self.last_pdf = None
        self.project_path = None
        self.geo_results = []
        self.net_state = "unknown"
        self._pv_job = None
        self._parsing = False
        self._drag = None
        self.data_dir = data_dir()
        self.settings = default_settings()
        self._load_settings()
        self.lang = self.settings.get("lang", "en")
        self.mode_key = "auto"
        self.style_key = self.settings.get("style", "complete")
        self.doclang_key = self.settings.get("doc_lang", "es")
        self.sk = {"zoom": 1.0, "px": 0.0, "py": 0.0}
        self.vars = {k: tk.StringVar() for k in META_KEYS}
        self.ov = {
            "tol": tk.StringVar(value=str(self.settings["tol"])),
            "vara": tk.StringVar(value=str(self.settings["vara"])),
            "n0": tk.StringVar(value=str(self.settings["n0"])),
            "e0": tk.StringVar(value=str(self.settings["e0"])),
            "dec": tk.StringVar(value=str(self.settings["dec"])),
            "autoparse": tk.BooleanVar(value=self.settings["autoparse"]),
            "autopreview": tk.BooleanVar(value=self.settings["autopreview"]),
            "openafter": tk.BooleanVar(value=self.settings["openafter"]),
            "autosave": tk.BooleanVar(value=self.settings["autosave"]),
            "hook_url": tk.StringVar(value=self.settings["hook_url"]),
            "hook_token": tk.StringVar(value=self.settings["hook_token"]),
            "k_labels": tk.BooleanVar(value=True),
            "k_nb": tk.BooleanVar(value=False),
            "k_grid": tk.BooleanVar(value=False)}
        self.e_brg = tk.StringVar(); self.e_dist = tk.StringVar(); self.e_nb = tk.StringVar()
        self.geo_query = tk.StringVar(); self.lat_v = tk.StringVar(); self.lon_v = tk.StringVar()
        self._defaults()
        try:
            logging.basicConfig(filename=os.path.join(self.data_dir, "app.log"),
                                level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
        except Exception: pass
        self._build()
        self._binds()
        self.retranslate()
        restored = self._restore_session() if self.settings["autosave"] else False
        if not restored:
            self.load_example("l27", silent=True)
        self.root.after(80, self._poll)
        self.root.after(400, self.check_conn)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ------------------------------ helpers --------------------------------
    def tr(self, key, **kw):
        s = LANG[self.lang].get(key, LANG["en"].get(key, key))
        try: return s.format(**kw) if kw else s
        except Exception: return s

    def lab(self, parent, key, **kw):
        w = tk.Label(parent, text=self.tr(key), **kw); self.reg.append((w, key)); return w

    def btn(self, parent, key, cmd, **kw):
        w = tk.Button(parent, text=self.tr(key), command=cmd, **kw); self.reg.append((w, key)); return w

    def _defaults(self):
        d = {"country": "Honduras", "title": "Ing. Civil", "lic_body": "C.I.C.H.",
             "scale": "1000", "total_lots": "1", "date": datetime.date.today().isoformat()}
        for k in META_KEYS: self.vars[k].set(d.get(k, ""))

    def get_meta(self):
        m = {k: self.vars[k].get().strip() for k in META_KEYS}
        m["streets"] = [s.strip() for s in m.get("streets", "").split(",") if s.strip()]
        return m

    def apply_meta(self, d):
        for k in META_KEYS:
            if k in d and d[k]:
                v = d[k]
                if k == "streets" and isinstance(v, list): v = ", ".join(v)
                self.vars[k].set(str(v))

    def opt_float(self, key, default):
        try: return float(self.ov[key].get().replace(",", "."))
        except Exception: return default

    def opt_int(self, key, default):
        try: return int(float(self.ov[key].get()))
        except Exception: return default

    def doc_lang(self):
        return self.lang if self.doclang_key == "auto" else self.doclang_key

    def status(self, msg):
        self.status_lbl.config(text=msg)

    # ------------------------------- build UI ------------------------------
    def _build(self):
        self.root.title(self.tr("app_title"))
        self.root.geometry(self.settings.get("geo") or "1220x800")
        self.root.minsize(1000, 660)
        tb = tk.Frame(self.root); tb.pack(fill="x")
        self.lab(tb, "tb_lang").pack(side="left", padx=(6, 2), pady=4)
        self.lang_cb = ttk.Combobox(tb, state="readonly", width=10,
                                    values=[self.tr("lang_en"), self.tr("lang_es")])
        self.lang_cb.current(0 if self.lang == "en" else 1)
        self.lang_cb.pack(side="left", padx=2)
        self.lang_cb.bind("<<ComboboxSelected>>", lambda e: self.set_language("en" if self.lang_cb.current() == 0 else "es"))
        self.btn(tb, "tb_parse", self.do_parse).pack(side="left", padx=6)
        self.btn(tb, "tb_validate", self.validate).pack(side="left", padx=2)
        self.btn(tb, "tb_pdf", lambda: self.export_pdf(self.style_key)).pack(side="left", padx=2)
        self.nb = ttk.Notebook(self.root); self.nb.pack(fill="both", expand=True)
        self.tab1 = tk.Frame(self.nb); self.tab2 = tk.Frame(self.nb); self.tab3 = tk.Frame(self.nb)
        self.tab4 = tk.Frame(self.nb); self.tab5 = tk.Frame(self.nb); self.tab6 = tk.Frame(self.nb)
        for f in (self.tab1, self.tab2, self.tab3, self.tab4, self.tab5, self.tab6):
            self.nb.add(f, text="")
        self._build_input()
        self._build_traverse()
        self._build_sketch()
        self._build_preview()
        self._build_network()
        self._build_settings()
        sb = tk.Frame(self.root); sb.pack(fill="x", side="bottom")
        self.status_lbl = tk.Label(sb, text=self.tr("ready"), anchor="w")
        self.status_lbl.pack(side="left", fill="x", expand=True, padx=6)
        self.sum_lbl = tk.Label(sb, text="", anchor="e"); self.sum_lbl.pack(side="right", padx=6)
        self.net_lbl = tk.Label(sb, text=""); self.net_lbl.pack(side="right", padx=6)
        self.build_menus()

    def _build_input(self):
        pw = tk.PanedWindow(self.tab1, orient="horizontal", sashwidth=6)
        pw.pack(fill="both", expand=True)
        left = tk.Frame(pw); right = tk.Frame(pw)
        pw.add(left, minsize=380); pw.add(right, minsize=430)
        self.lab(left, "in_hint", wraplength=430, justify="left").pack(fill="x", padx=6, pady=(6, 2))
        row = tk.Frame(left); row.pack(fill="x", padx=6)
        self.lab(row, "in_mode").pack(side="left")
        self.mode_cb = ttk.Combobox(row, state="readonly", width=22,
                                    values=[self.tr(k) for k in MODE_TR])
        self.mode_cb.current(0); self.mode_cb.pack(side="left", padx=4)
        self.mode_cb.bind("<<ComboboxSelected>>", lambda e: setattr(self, "mode_key", MODE_KEYS[self.mode_cb.current()]))
        tf = tk.Frame(left); tf.pack(fill="both", expand=True, padx=6, pady=4)
        self.input = tk.Text(tf, wrap="none", undo=True, font="TkFixedFont")
        ys = tk.Scrollbar(tf, command=self.input.yview); xs = tk.Scrollbar(tf, orient="horizontal", command=self.input.xview)
        self.input.config(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side="right", fill="y"); xs.pack(side="bottom", fill="x")
        self.input.pack(side="left", fill="both", expand=True)
        br = tk.Frame(left); br.pack(fill="x", padx=6, pady=(0, 4))
        self.btn(br, "in_parse", self.do_parse).pack(side="left")
        self.btn(br, "in_file", self.import_file).pack(side="left", padx=4)
        self.btn(br, "in_paste", self.paste_input).pack(side="left")
        self.btn(br, "in_clear", lambda: self.input.delete("1.0", "end")).pack(side="left", padx=4)
        self.det_lbl = tk.Label(left, text="", anchor="w"); self.det_lbl.pack(fill="x", padx=6, pady=(0, 6))
        fp = tk.LabelFrame(right, text=self.tr("f_prop")); self.reg.append((fp, "f_prop"))
        fp.pack(fill="x", padx=6, pady=(6, 2))
        pairs1 = [("p_num", "lot_num"), ("p_name", "lot_name"), ("p_owner", "owner"),
                  ("p_muni", "muni"), ("p_depto", "depto"), ("p_country", "country"),
                  ("p_ref", "reference"), ("p_streets", "streets"), ("p_lots", "total_lots"),
                  ("p_m2", "area_m2"), ("p_v2", "area_v2")]
        self._grid_pairs(fp, pairs1)
        self.lab(fp, "p_hint", wraplength=420, justify="left").grid(row=6, column=0, columnspan=4, sticky="w", padx=4, pady=(0, 4))
        fs = tk.LabelFrame(right, text=self.tr("f_surv")); self.reg.append((fs, "f_surv"))
        fs.pack(fill="x", padx=6, pady=2)
        pairs2 = [("s_title", "title"), ("s_name", "surveyor"), ("s_body", "lic_body"),
                  ("s_no", "lic_no"), ("s_equip", "equip"), ("s_scale", "scale"),
                  ("s_sheet", "sheet"), ("s_date", "date")]
        self._grid_pairs(fs, pairs2)
        dr = tk.Frame(fs); dr.grid(row=4, column=0, columnspan=4, sticky="w", padx=4, pady=2)
        self.btn(dr, "s_today", lambda: self.vars["date"].set(datetime.date.today().isoformat())).pack(side="left")
        self.btn(dr, "s_net", self.fetch_time).pack(side="left", padx=4)
        sr = tk.Frame(fs); sr.grid(row=5, column=0, columnspan=4, sticky="w", padx=4, pady=2)
        self.lab(sr, "s_doclang").pack(side="left")
        self.dl_cb = ttk.Combobox(sr, state="readonly", width=16, values=[self.tr(k) for k in DL_TR])
        self.dl_cb.current(DL_KEYS.index(self.doclang_key)); self.dl_cb.pack(side="left", padx=4)
        self.dl_cb.bind("<<ComboboxSelected>>", self._on_doclang)
        self.lab(sr, "s_style").pack(side="left", padx=(8, 0))
        self.st_cb = ttk.Combobox(sr, state="readonly", width=24, values=[self.tr(k) for k in STYLE_TR])
        self.st_cb.current(STYLE_KEYS.index(self.style_key)); self.st_cb.pack(side="left", padx=4)
        self.st_cb.bind("<<ComboboxSelected>>", self._on_style)

    def _grid_pairs(self, parent, pairs):
        for i, (lk, vk) in enumerate(pairs):
            r, c = divmod(i, 2)
            self.lab(parent, lk).grid(row=r, column=c * 2, sticky="w", padx=4, pady=2)
            tk.Entry(parent, textvariable=self.vars[vk], width=20).grid(row=r, column=c * 2 + 1, sticky="we", padx=4, pady=2)
        parent.columnconfigure(1, weight=1); parent.columnconfigure(3, weight=1)

    def _build_traverse(self):
        top = tk.LabelFrame(self.tab2, text=self.tr("f_sides")); self.reg.append((top, "f_sides"))
        top.pack(fill="both", expand=True, padx=6, pady=(6, 2))
        cols = ("side", "brg", "dist", "dn", "de", "n", "e", "nb")
        self.tree = ttk.Treeview(top, columns=cols, show="headings", height=11)
        widths = (55, 130, 80, 80, 80, 95, 95, 220)
        for c, w in zip(cols, widths):
            self.tree.column(c, width=w, anchor="w")
        ys = tk.Scrollbar(top, command=self.tree.yview); self.tree.config(yscrollcommand=ys.set)
        ys.pack(side="right", fill="y"); self.tree.pack(fill="both", expand=True, padx=4, pady=4)
        self.tree.bind("<<TreeviewSelect>>", self.on_tree_select)
        ef = tk.LabelFrame(self.tab2, text=self.tr("f_edit")); self.reg.append((ef, "f_edit"))
        ef.pack(fill="x", padx=6, pady=2)
        self.lab(ef, "e_brg").grid(row=0, column=0, sticky="w", padx=4, pady=3)
        tk.Entry(ef, textvariable=self.e_brg, width=20).grid(row=0, column=1, padx=4)
        self.lab(ef, "e_dist").grid(row=0, column=2, sticky="w", padx=4)
        tk.Entry(ef, textvariable=self.e_dist, width=10).grid(row=0, column=3, padx=4)
        self.lab(ef, "e_nb").grid(row=0, column=4, sticky="w", padx=4)
        tk.Entry(ef, textvariable=self.e_nb, width=24).grid(row=0, column=5, padx=4)
        for i, (k, cmd) in enumerate([("b_add", self.add_side), ("b_upd", self.update_side),
                                      ("b_del", self.delete_side), ("b_up", lambda: self.move_side(-1)),
                                      ("b_down", lambda: self.move_side(1))]):
            self.btn(ef, k, cmd).grid(row=0, column=6 + i, padx=2)
        self.btn(ef, "b_reverse", self.reverse_sides).grid(row=1, column=6, padx=2, pady=2)
        self.btn(ef, "b_clearsides", self.clear_sides).grid(row=1, column=7, padx=2, pady=2)
        mf = tk.LabelFrame(self.tab2, text=self.tr("f_metrics")); self.reg.append((mf, "f_metrics"))
        mf.pack(fill="x", padx=6, pady=(2, 6))
        self.mv = {}
        keys = ["m_sides", "m_per", "m_area", "m_v2", "m_close", "m_prec", "m_tol", "m_inter"]
        for i, k in enumerate(keys):
            r, c = divmod(i, 2)
            l = tk.Label(mf, text=self.tr(k)); l.grid(row=r, column=c * 2, sticky="w", padx=6, pady=2)
            if k != "m_tol": self.reg.append((l, k))
            else: self.tol_lbl = l
            v = tk.Label(mf, text="—", anchor="w"); v.grid(row=r, column=c * 2 + 1, sticky="w", padx=6)
            self.mv[k] = v
        self.btn(mf, "b_bowditch", self.do_bowditch).grid(row=4, column=0, columnspan=2, sticky="w", padx=6, pady=4)

    def _build_sketch(self):
        bar = tk.Frame(self.tab3); bar.pack(fill="x", padx=6, pady=4)
        self.btn(bar, "k_fit", self.sk_fit).pack(side="left")
        self.btn(bar, "k_zin", lambda: self.sk_zoom(1.25)).pack(side="left", padx=2)
        self.btn(bar, "k_zout", lambda: self.sk_zoom(0.8)).pack(side="left")
        for k in ("k_labels", "k_nb", "k_grid"):
            c = tk.Checkbutton(bar, text=self.tr(k), variable=self.ov[k], command=self.draw_sketch)
            self.reg.append((c, k)); c.pack(side="left", padx=6)
        self.lab(bar, "k_hint").pack(side="right")
        self.canvas = tk.Canvas(self.tab3, bg="white")
        self.canvas.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.canvas.bind("<ButtonPress-1>", lambda e: setattr(self, "_drag", (e.x, e.y)))
        self.canvas.bind("<B1-Motion>", self._sk_drag)
        self.canvas.bind("<MouseWheel>", self._sk_wheel)
        self.canvas.bind("<Button-4>", lambda e: self.sk_zoom(1.15))
        self.canvas.bind("<Button-5>", lambda e: self.sk_zoom(0.87))
        self.canvas.bind("<Configure>", lambda e: self.draw_sketch())

    def _build_preview(self):
        bar = tk.Frame(self.tab4); bar.pack(fill="x", padx=6, pady=4)
        self.btn(bar, "pv_regen", self.refresh_preview).pack(side="left")
        self.btn(bar, "pv_copy", self.copy_doc).pack(side="left", padx=4)
        self.btn(bar, "pv_save", self.export_txt).pack(side="left")
        self.btn(bar, "pv_pdf", lambda: self.export_pdf(self.style_key)).pack(side="left", padx=4)
        self.lab(bar, "pv_hint").pack(side="right")
        self.preview = scrolledtext.ScrolledText(self.tab4, wrap="word", font="TkFixedFont", state="disabled")
        self.preview.pack(fill="both", expand=True, padx=6, pady=(0, 6))

    def _build_network(self):
        left = tk.Frame(self.tab5); left.pack(side="left", fill="both", expand=True, padx=6, pady=6)
        right = tk.Frame(self.tab5); right.pack(side="left", fill="both", expand=True, padx=6, pady=6)
        fc = tk.LabelFrame(left, text=self.tr("n_conn")); self.reg.append((fc, "n_conn"))
        fc.pack(fill="x")
        self.lab(fc, "n_status").pack(side="left", padx=4, pady=4)
        self.conn_lbl = tk.Label(fc, text=self.tr("st_unknown")); self.conn_lbl.pack(side="left")
        self.btn(fc, "n_check", self.check_conn).pack(side="left", padx=8)
        fg = tk.LabelFrame(left, text=self.tr("n_geo")); self.reg.append((fg, "n_geo"))
        fg.pack(fill="both", expand=True, pady=6)
        r = tk.Frame(fg); r.pack(fill="x", padx=4, pady=3)
        self.lab(r, "n_query").pack(side="left")
        tk.Entry(r, textvariable=self.geo_query).pack(side="left", fill="x", expand=True, padx=4)
        self.btn(r, "n_search", self.geocode).pack(side="left")
        self.geo_lb = tk.Listbox(fg, height=6); self.geo_lb.pack(fill="both", expand=True, padx=4, pady=3)
        self.btn(fg, "n_apply", self.apply_geo).pack(anchor="w", padx=4, pady=2)
        r2 = tk.Frame(fg); r2.pack(fill="x", padx=4, pady=3)
        self.lab(r2, "n_lat").pack(side="left"); tk.Entry(r2, textvariable=self.lat_v, width=12).pack(side="left", padx=4)
        self.lab(r2, "n_lon").pack(side="left"); tk.Entry(r2, textvariable=self.lon_v, width=12).pack(side="left", padx=4)
        self.btn(r2, "n_rev", self.reverse_geo).pack(side="left", padx=6)
        ft = tk.LabelFrame(left, text=self.tr("n_time")); self.reg.append((ft, "n_time"))
        ft.pack(fill="x")
        self.btn(ft, "n_fetch", self.fetch_time).pack(side="left", padx=4, pady=4)
        fl = tk.LabelFrame(right, text=self.tr("n_lib")); self.reg.append((fl, "n_lib"))
        fl.pack(fill="x")
        self.btn(fl, "n_libbtn", self.lib_check).pack(side="left", padx=4, pady=4)
        fh = tk.LabelFrame(right, text=self.tr("n_hook")); self.reg.append((fh, "n_hook"))
        fh.pack(fill="x", pady=6)
        self.lab(fh, "n_url").grid(row=0, column=0, sticky="w", padx=4, pady=3)
        tk.Entry(fh, textvariable=self.ov["hook_url"], width=40).grid(row=0, column=1, sticky="we", padx=4)
        self.lab(fh, "n_token").grid(row=1, column=0, sticky="w", padx=4, pady=3)
        tk.Entry(fh, textvariable=self.ov["hook_token"], width=40, show="*").grid(row=1, column=1, sticky="we", padx=4)
        fh.columnconfigure(1, weight=1)
        self.btn(fh, "n_test", self.hook_test).grid(row=2, column=0, sticky="w", padx=4, pady=4)
        self.btn(fh, "n_upload", self.hook_upload).grid(row=2, column=1, sticky="w", padx=4, pady=4)
        self.lab(right, "n_note", wraplength=430, justify="left").pack(fill="x", pady=8)

    def _build_settings(self):
        f = tk.LabelFrame(self.tab6, text=self.tr("f_opts")); self.reg.append((f, "f_opts"))
        f.pack(fill="x", padx=8, pady=8)
        rows = [("o_tol", "tol"), ("o_vara", "vara"), ("o_n0", "n0"), ("o_e0", "e0"), ("o_dec", "dec")]
        for i, (lk, vk) in enumerate(rows):
            self.lab(f, lk).grid(row=i, column=0, sticky="w", padx=6, pady=3)
            tk.Entry(f, textvariable=self.ov[vk], width=14).grid(row=i, column=1, sticky="w", padx=6)
        for i, k in enumerate(("o_autoparse", "o_autopreview", "o_openafter", "o_autosave")):
            key = k[2:]
            c = tk.Checkbutton(f, text=self.tr(k), variable=self.ov[key])
            self.reg.append((c, k)); c.grid(row=i, column=2, sticky="w", padx=12)
        br = tk.Frame(self.tab6); br.pack(fill="x", padx=8)
        self.btn(br, "o_save", self.save_settings).pack(side="left", padx=4)
        self.btn(br, "o_reset", self.reset_settings).pack(side="left", padx=4)
        self.btn(br, "o_folder", self.open_folder).pack(side="left", padx=4)
        self.folder_lbl = tk.Label(self.tab6, text=self.tr("o_datafolder", path=self.data_dir), anchor="w")
        self.folder_lbl.pack(fill="x", padx=8, pady=8)

    def _binds(self):
        self.input.bind("<<Paste>>", lambda e: self.root.after(80, self._auto_paste))
        self.root.bind("<Control-Return>", lambda e: self.do_parse())
        self.root.bind("<Control-e>", lambda e: self.export_pdf(self.style_key))
        self.root.bind("<Control-s>", lambda e: self.save_project(False))
        self.root.bind("<Control-o>", lambda e: self.open_project())
        self.root.bind("<Control-n>", lambda e: self.new_project())
        self.root.bind("<F1>", lambda e: self.show_text("guide_title", "guide_text"))
        for k in META_KEYS:
            self.vars[k].trace_add("write", lambda *a: self.schedule_refresh())

    def build_menus(self):
        m = tk.Menu(self.root)
        fm = tk.Menu(m, tearoff=0)
        fm.add_command(label=self.tr("mi_new"), command=self.new_project)
        fm.add_command(label=self.tr("mi_open"), command=self.open_project)
        fm.add_command(label=self.tr("mi_save"), command=lambda: self.save_project(False))
        fm.add_command(label=self.tr("mi_saveas"), command=lambda: self.save_project(True))
        fm.add_command(label=self.tr("mi_import"), command=self.import_file)
        ex = tk.Menu(fm, tearoff=0)
        ex.add_command(label=self.tr("mi_pdf_narr"), command=lambda: self.export_pdf("narrative"))
        ex.add_command(label=self.tr("mi_pdf_plan"), command=lambda: self.export_pdf("plan"))
        ex.add_command(label=self.tr("mi_pdf_full"), command=lambda: self.export_pdf("complete"))
        ex.add_separator()
        ex.add_command(label=self.tr("mi_txt"), command=self.export_txt)
        ex.add_command(label=self.tr("mi_csv"), command=self.export_csv)
        ex.add_command(label=self.tr("mi_json"), command=lambda: self.save_project(True))
        ex.add_command(label=self.tr("mi_dxf"), command=self.export_dxf)
        fm.add_cascade(label=self.tr("mi_export"), menu=ex)
        fm.add_separator(); fm.add_command(label=self.tr("mi_exit"), command=self.on_close)
        m.add_cascade(label=self.tr("m_file"), menu=fm)
        em = tk.Menu(m, tearoff=0)
        em.add_command(label=self.tr("mi_paste"), command=self.paste_input)
        em.add_command(label=self.tr("mi_copy"), command=self.copy_doc)
        em.add_command(label=self.tr("mi_clear"), command=self.new_project)
        m.add_cascade(label=self.tr("m_edit"), menu=em)
        xm = tk.Menu(m, tearoff=0)
        xm.add_command(label=self.tr("mi_ex27"), command=lambda: self.load_example("l27"))
        xm.add_command(label=self.tr("mi_ex26"), command=lambda: self.load_example("l26"))
        xm.add_command(label=self.tr("mi_excoords"), command=lambda: self.load_example("coords"))
        xm.add_command(label=self.tr("mi_exaz"), command=lambda: self.load_example("az"))
        m.add_cascade(label=self.tr("m_examples"), menu=xm)
        tm = tk.Menu(m, tearoff=0)
        tm.add_command(label=self.tr("mi_parse"), command=self.do_parse)
        tm.add_command(label=self.tr("mi_validate"), command=self.validate)
        tm.add_command(label=self.tr("mi_bowditch"), command=self.do_bowditch)
        tm.add_command(label=self.tr("mi_netdate"), command=self.fetch_time)
        tm.add_command(label=self.tr("mi_check"), command=self.check_conn)
        m.add_cascade(label=self.tr("m_tools"), menu=tm)
        lm = tk.Menu(m, tearoff=0)
        self._lang_var = tk.StringVar(value=self.lang)
        lm.add_radiobutton(label=self.tr("mi_en"), variable=self._lang_var, value="en", command=lambda: self.set_language("en"))
        lm.add_radiobutton(label=self.tr("mi_es"), variable=self._lang_var, value="es", command=lambda: self.set_language("es"))
        m.add_cascade(label=self.tr("m_language"), menu=lm)
        hm = tk.Menu(m, tearoff=0)
        hm.add_command(label=self.tr("mi_guide"), command=lambda: self.show_text("guide_title", "guide_text"))
        hm.add_command(label=self.tr("mi_build"), command=lambda: self.show_text("build_title", "build_text"))
        hm.add_command(label=self.tr("mi_about"), command=lambda: self.show_text("about_title", "about_text", ver=APP_VERSION))
        m.add_cascade(label=self.tr("m_help"), menu=hm)
        self.root.config(menu=m)

    # ----------------------------- language --------------------------------
    def set_language(self, lang):
        self.lang = lang
        self.settings["lang"] = lang
        self.retranslate()

    def retranslate(self):
        self.root.title(self.tr("app_title"))
        for w, k in self.reg:
            try: w.config(text=self.tr(k))
            except Exception: pass
        titles = ["tab_input", "tab_traverse", "tab_sketch", "tab_preview", "tab_network", "tab_settings"]
        for i, k in enumerate(titles): self.nb.tab(i, text=self.tr(k))
        for c, k in zip(("side", "brg", "dist", "dn", "de", "n", "e", "nb"),
                        ("c_side", "c_brg", "c_dist", "c_dn", "c_de", "c_n", "c_e", "c_nb")):
            self.tree.heading(c, text=self.tr(k))
        self.lang_cb.config(values=[self.tr("lang_en"), self.tr("lang_es")])
        self.lang_cb.current(0 if self.lang == "en" else 1)
        self.mode_cb.config(values=[self.tr(k) for k in MODE_TR]); self.mode_cb.current(MODE_KEYS.index(self.mode_key))
        self.dl_cb.config(values=[self.tr(k) for k in DL_TR]); self.dl_cb.current(DL_KEYS.index(self.doclang_key))
        self.st_cb.config(values=[self.tr(k) for k in STYLE_TR]); self.st_cb.current(STYLE_KEYS.index(self.style_key))
        self.folder_lbl.config(text=self.tr("o_datafolder", path=self.data_dir))
        if hasattr(self, "_lang_var"): self._lang_var.set(self.lang)
        self.build_menus()
        self.refresh_metrics()
        self.refresh_status()
        self.refresh_preview()
        self._net_label()

    def _on_doclang(self, e):
        self.doclang_key = DL_KEYS[self.dl_cb.current()]; self.schedule_refresh()

    def _on_style(self, e):
        self.style_key = STYLE_KEYS[self.st_cb.current()]; self.schedule_refresh()

    # ------------------------------ parsing --------------------------------
    def _auto_paste(self):
        if self.ov["autoparse"].get() and not self._parsing:
            if len(self.input.get("1.0", "end").strip()) > 20: self.do_parse(silent=True)

    def paste_input(self):
        try:
            txt = self.root.clipboard_get()
            self.input.delete("1.0", "end"); self.input.insert("1.0", txt)
            if self.ov["autoparse"].get(): self.do_parse(silent=True)
        except Exception: pass

    def do_parse(self, silent=False):
        if self._parsing: return
        txt = self.input.get("1.0", "end").strip()
        if not txt:
            if not silent: messagebox.showinfo(self.tr("msg_info"), self.tr("msg_none"))
            return
        self._parsing = True
        try:
            res = parse_input(txt, self.mode_key)
            if not res["sides"]:
                self.det_lbl.config(text=self.tr("in_detected", kind=self.tr("kind_unknown")))
                if not silent: messagebox.showinfo(self.tr("msg_info"), self.tr("msg_none"))
                return
            self.sides = res["sides"]
            self.apply_meta(res["meta"])
            self.det_lbl.config(text=self.tr("in_detected", kind=self.tr("kind_" + res["kind"])))
            self.refresh_all()
            if res["warnings"] and not silent:
                messagebox.showinfo(self.tr("msg_info"), self.tr("msg_parsed_skip", n=len(self.sides)))
            self.status(self.tr("msg_parsed", n=len(self.sides), kind=self.tr("kind_" + res["kind"])))
        except Exception as ex:
            logging.exception("parse")
            if not silent: messagebox.showerror(self.tr("msg_err"), str(ex))
        finally:
            self._parsing = False

    def load_example(self, which, silent=False):
        samples = {"l27": SAMPLE_L27, "l26": SAMPLE_L26, "coords": SAMPLE_COORDS, "az": SAMPLE_AZ}
        self._defaults()
        self.input.delete("1.0", "end"); self.input.insert("1.0", samples[which])
        self.mode_key = "auto"; self.mode_cb.current(0)
        self.do_parse(silent=silent)

    def import_file(self):
        p = filedialog.askopenfilename(filetypes=[("Data", "*.txt *.csv *.json *.dat"), ("All", "*.*")])
        if not p: return
        try:
            with open(p, "r", encoding="utf-8-sig", errors="replace") as f: txt = f.read()
            self.input.delete("1.0", "end"); self.input.insert("1.0", txt)
            self.mode_key = "auto"; self.mode_cb.current(0)
            self.do_parse()
        except Exception as ex:
            messagebox.showerror(self.tr("msg_err"), str(ex))

    # ---------------------------- side editing -----------------------------
    def _sel_index(self):
        s = self.tree.selection()
        return int(s[0]) if s else None

    def on_tree_select(self, e):
        i = self._sel_index()
        if i is None or i >= len(self.sides): return
        s = self.sides[i]
        self.e_brg.set(fmt_bearing(s["az"])); self.e_dist.set(fmt_dist(s["dist"], self.opt_int("dec", 2)))
        self.e_nb.set(s.get("nb", ""))

    def _read_side_entries(self):
        try: az = parse_bearing_str(self.e_brg.get())
        except Exception:
            messagebox.showerror(self.tr("msg_err"), self.tr("msg_badbearing")); return None
        try:
            d = parse_num(self.e_dist.get())
            if d <= 0: raise ValueError
        except Exception:
            messagebox.showerror(self.tr("msg_err"), self.tr("msg_baddist")); return None
        return {"a": 0, "b": 0, "az": az, "dist": d, "nb": self.e_nb.get().strip()}

    def add_side(self):
        s = self._read_side_entries()
        if not s: return
        self.sides.append(s); self.sides, _ = repair_chain(self.sides); self.refresh_all()

    def update_side(self):
        i = self._sel_index()
        if i is None: messagebox.showinfo(self.tr("msg_info"), self.tr("msg_selectside")); return
        s = self._read_side_entries()
        if not s: return
        self.sides[i] = s; self.sides, _ = repair_chain(self.sides); self.refresh_all()

    def delete_side(self):
        i = self._sel_index()
        if i is None: messagebox.showinfo(self.tr("msg_info"), self.tr("msg_selectside")); return
        self.sides.pop(i); self.sides, _ = repair_chain(self.sides); self.refresh_all()

    def move_side(self, delta):
        i = self._sel_index()
        if i is None: return
        j = i + delta
        if 0 <= j < len(self.sides):
            self.sides[i], self.sides[j] = self.sides[j], self.sides[i]
            self.sides, _ = repair_chain(self.sides); self.refresh_all()

    def reverse_sides(self):
        self.sides = [dict(s, az=(s["az"] + 180) % 360) for s in reversed(self.sides)]
        self.sides, _ = repair_chain(self.sides); self.refresh_all()

    def clear_sides(self):
        if self.sides and messagebox.askyesno(self.tr("msg_warn"), self.tr("msg_confirmclear")):
            self.sides = []; self.refresh_all(); self.status(self.tr("msg_cleared"))

    # ------------------------------ refresh --------------------------------
    def schedule_refresh(self):
        if self._pv_job:
            try: self.root.after_cancel(self._pv_job)
            except Exception: pass
        self._pv_job = self.root.after(250, self.refresh_all)

    def refresh_all(self):
        self._pv_job = None
        n0 = self.opt_float("n0", 1000.0); e0 = self.opt_float("e0", 1000.0)
        self.comp = compute_geometry(self.sides, n0, e0) if self.sides else None
        self.refresh_tree(); self.refresh_metrics(); self.draw_sketch()
        self.refresh_preview(); self.refresh_status()

    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        if not self.comp: return
        dec = self.opt_int("dec", 2)
        for i, s in enumerate(self.sides):
            n, e = self.comp["verts"][i]
            self.tree.insert("", "end", iid=str(i), values=(
                "%d-%d" % (s["a"], s["b"]), fmt_bearing(s["az"]), fmt_dist(s["dist"], dec),
                "%.3f" % self.comp["dn"][i], "%.3f" % self.comp["de"][i],
                "%.3f" % n, "%.3f" % e, s.get("nb", "")))

    def refresh_metrics(self):
        dec = self.opt_int("dec", 2); vara = self.opt_float("vara", VARA_DEFAULT)
        tol = self.opt_int("tol", 5000)
        self.tol_lbl.config(text=self.tr("m_tol", tol=tol))
        if not self.comp or not self.sides:
            for v in self.mv.values(): v.config(text=self.tr("v_none"))
            return
        c = self.comp
        prec = "∞" if c["prec"] == float("inf") else "%d" % round(c["prec"])
        self.mv["m_sides"].config(text=str(len(self.sides)))
        self.mv["m_per"].config(text="%.2f m" % c["per"])
        self.mv["m_area"].config(text="%.2f m²" % c["area"])
        self.mv["m_v2"].config(text="%.2f v²" % (c["area"] / vara ** 2))
        self.mv["m_close"].config(text="%+.3f / %+.3f m" % (c["cn"], c["ce"]))
        self.mv["m_prec"].config(text="%.3f m  ·  1:%s" % (c["err"], prec))
        ok = c["prec"] >= tol
        self.mv["m_tol"].config(text=self.tr("v_pass") if ok else self.tr("v_fail"))
        self.mv["m_inter"].config(text=str(self_intersections(c["verts"])))

    def refresh_status(self):
        if self.comp and self.sides:
            prec = "∞" if self.comp["prec"] == float("inf") else "%d" % round(self.comp["prec"])
            self.sum_lbl.config(text="%d  |  %.2f m²  |  1:%s" % (len(self.sides), self.comp["area"], prec))
        else:
            self.sum_lbl.config(text="")

    def refresh_preview(self):
        if not self.ov["autopreview"].get(): return
        meta = self.get_meta()
        txt = gen_document(meta, self.sides, self.comp, self.style_key, self.doc_lang(),
                           self.opt_int("dec", 2), self.opt_float("vara", VARA_DEFAULT)) if self.sides else ""
        self.preview.config(state="normal"); self.preview.delete("1.0", "end")
        self.preview.insert("1.0", txt); self.preview.config(state="disabled")

    def copy_doc(self):
        txt = self.preview.get("1.0", "end").strip()
        if txt:
            self.root.clipboard_clear(); self.root.clipboard_append(txt)
            self.status(self.tr("msg_copied"))

    # ------------------------------- sketch --------------------------------
    def sk_fit(self):
        self.sk.update(zoom=1.0, px=0.0, py=0.0); self.draw_sketch()

    def sk_zoom(self, f):
        self.sk["zoom"] = max(0.05, min(50.0, self.sk["zoom"] * f)); self.draw_sketch()

    def _sk_drag(self, e):
        if self._drag:
            self.sk["px"] += e.x - self._drag[0]; self.sk["py"] += e.y - self._drag[1]
            self._drag = (e.x, e.y); self.draw_sketch()

    def _sk_wheel(self, e):
        self.sk_zoom(1.15 if e.delta > 0 else 0.87)

    def draw_sketch(self):
        c = self.canvas; c.delete("all")
        if not self.comp or len(self.sides) < 2: return
        w = max(c.winfo_width(), 50); h = max(c.winfo_height(), 50)
        verts = self.comp["verts"]
        ns = [v[0] for v in verts]; es = [v[1] for v in verts]
        dn = (max(ns) - min(ns)) or 1.0; de = (max(es) - min(es)) or 1.0
        base = min((w - 90) / de, (h - 90) / dn)
        sc = base * self.sk["zoom"]
        ox = w / 2 - (min(es) + de / 2) * sc + self.sk["px"]
        oy = h / 2 + (min(ns) + dn / 2) * sc + self.sk["py"]
        pt = lambda n, e: (ox + e * sc, oy - n * sc)
        if self.ov["k_grid"].get():
            step = 10 ** math.floor(math.log10(max(dn, de) / 5 or 1))
            x0 = math.floor(min(es) / step) * step; x1 = math.ceil(max(es) / step) * step
            y0 = math.floor(min(ns) / step) * step; y1 = math.ceil(max(ns) / step) * step
            gx = x0
            while gx <= x1:
                x, _ = pt(0, gx); c.create_line(x, 0, x, h, fill="#dddddd"); gx += step
            gy = y0
            while gy <= y1:
                _, y = pt(gy, 0); c.create_line(0, y, w, y, fill="#dddddd"); gy += step
        cn = sum(ns) / len(ns); ce = sum(es) / len(es)
        dec = self.opt_int("dec", 2)
        for i in range(len(self.sides)):
            x1, y1 = pt(*verts[i]); x2, y2 = pt(*verts[i + 1])
            c.create_line(x1, y1, x2, y2, width=2)
            if self.ov["k_labels"].get():
                mn, me = (verts[i][0] + verts[i + 1][0]) / 2, (verts[i][1] + verts[i + 1][1]) / 2
                x, y = pt(mn, me)
                vn, ve = mn - cn, me - ce; vl = math.hypot(vn, ve) or 1.0
                c.create_text(x + (ve / vl) * 16, y - (vn / vl) * 16, text=fmt_dist(self.sides[i]["dist"], dec), font=("TkDefaultFont", 8))
                if self.ov["k_nb"].get() and self.sides[i].get("nb"):
                    c.create_text(x + (ve / vl) * 32, y - (vn / vl) * 32, text=self.sides[i]["nb"], font=("TkDefaultFont", 8))
        for i, (n, e) in enumerate(verts[:-1]):
            x, y = pt(n, e)
            c.create_oval(x - 3, y - 3, x + 3, y + 3, fill="black")
            c.create_text(x + 9, y - 9, text=str(self.sides[i]["a"]), font=("TkDefaultFont", 9))
        tol = self.opt_int("tol", 5000)
        if self.comp["err"] > self.comp["per"] / max(tol, 1):
            x1, y1 = pt(*verts[-1]); x2, y2 = pt(*verts[0])
            c.create_line(x1, y1, x2, y2, fill="red", dash=(4, 3), width=2)
        ax, ay = w - 30, 40
        c.create_line(ax, ay + 26, ax, ay, width=2, arrow="last")
        c.create_text(ax, ay - 12, text="N", font=("TkDefaultFont", 10, "bold"))
        nice = 1.0
        for cand in (1, 2, 5, 10, 20, 50, 100, 200, 500, 1000, 2000):
            if cand * sc <= 120: nice = cand
        bar = nice * sc; sx, sy = 20, h - 24
        c.create_line(sx, sy, sx + bar, sy, width=3)
        c.create_line(sx, sy - 5, sx, sy + 5); c.create_line(sx + bar, sy - 5, sx + bar, sy + 5)
        c.create_text(sx + bar / 2, sy - 12, text="%g m" % nice, font=("TkDefaultFont", 8))

    # ----------------------------- validation ------------------------------
    def _issues(self):
        issues = []
        meta = self.get_meta()
        missing = [self.tr(k) for k, mk in [("p_owner", "owner"), ("s_name", "surveyor"),
                   ("s_no", "lic_no"), ("p_num", "lot_num"), ("p_muni", "muni"), ("p_depto", "depto")]
                   if not meta.get(mk)]
        if missing: issues.append(self.tr("msg_missing", fields=", ".join(missing)))
        if self.comp and len(self.sides) >= 3:
            tol = self.opt_int("tol", 5000)
            if self.comp["prec"] < tol:
                issues.append(self.tr("msg_closure", prec="%d" % round(self.comp["prec"]), tol=tol))
            ni = self_intersections(self.comp["verts"])
            if ni: issues.append(self.tr("msg_inter", n=ni))
            try:
                man = float(str(meta.get("area_m2", "")).replace(",", "."))
                if self.comp["area"] > 0 and abs(man - self.comp["area"]) / self.comp["area"] > 0.005:
                    issues.append(self.tr("msg_areadiff", d="%.2f" % (100 * abs(man - self.comp["area"]) / self.comp["area"])))
            except (ValueError, TypeError): pass
        return issues

    def validate(self):
        if len(self.sides) < 3:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        issues = self._issues()
        if issues:
            messagebox.showwarning(self.tr("msg_warn"), "\n".join("• " + i for i in issues))
        else:
            prec = "∞" if self.comp["prec"] == float("inf") else "%d" % round(self.comp["prec"])
            messagebox.showinfo(self.tr("msg_ok"), self.tr("msg_validok", prec=prec, area="%.2f" % self.comp["area"]))

    def do_bowditch(self):
        if not self.comp or len(self.sides) < 3:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        before = self.comp["err"]
        if before < 1e-9:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_adjnone")); return
        self.sides = bowditch_adjust(self.sides, self.comp)
        self.refresh_all()
        self.status(self.tr("msg_adj", before="%.3f" % before, after="%.6f" % self.comp["err"]))

    # ------------------------------- exports -------------------------------
    def _default_name(self, ext):
        meta = self.get_meta()
        base = ("Lote_%s_%s" % (meta.get("lot_num") or "X", meta.get("lot_name") or "")).strip("_ ")
        base = re.sub(r"[^\w\-]+", "_", base) or "proyecto"
        return base + "." + ext

    def _ask_save(self, ext, ftypes):
        return filedialog.asksaveasfilename(defaultextension="." + ext, initialfile=self._default_name(ext), filetypes=ftypes)

    def _after_export(self, path):
        self.status(self.tr("msg_exported", path=path))
        if self.ov["openafter"].get():
            try:
                if hasattr(os, "startfile"): os.startfile(path)
                else:
                    import subprocess
                    subprocess.Popen(["xdg-open", path])
            except Exception: pass

    def export_pdf(self, style):
        if len(self.sides) < 3:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        issues = self._issues()
        if issues and not messagebox.askyesno(self.tr("msg_warn"), self.tr("msg_askcontinue", issues="\n".join("• " + i for i in issues))):
            return
        p = self._ask_save("pdf", [("PDF", "*.pdf")])
        if not p: return
        try:
            build_pdf(p, self.get_meta(), self.sides, self.comp, style, self.doc_lang(),
                      self.opt_int("dec", 2), self.opt_float("vara", VARA_DEFAULT))
            self.last_pdf = p
            self._after_export(p)
        except ImportError:
            messagebox.showerror(self.tr("msg_err"), self.tr("msg_needfpdf"))
        except Exception as ex:
            logging.exception("pdf")
            messagebox.showerror(self.tr("msg_err"), self.tr("msg_exporterr", e=str(ex)))

    def export_txt(self):
        if not self.sides:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        p = self._ask_save("txt", [("Text", "*.txt")])
        if not p: return
        try:
            txt = gen_document(self.get_meta(), self.sides, self.comp, self.style_key,
                               self.doc_lang(), self.opt_int("dec", 2), self.opt_float("vara", VARA_DEFAULT))
            with open(p, "w", encoding="utf-8") as f: f.write(txt)
            self._after_export(p)
        except Exception as ex:
            messagebox.showerror(self.tr("msg_err"), self.tr("msg_exporterr", e=str(ex)))

    def export_csv(self):
        if not self.sides:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        p = self._ask_save("csv", [("CSV", "*.csv")])
        if not p: return
        try:
            build_csv(p, self.sides, self.comp, self.doc_lang(), self.opt_int("dec", 2))
            self._after_export(p)
        except Exception as ex:
            messagebox.showerror(self.tr("msg_err"), self.tr("msg_exporterr", e=str(ex)))

    def export_dxf(self):
        if not self.sides:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        p = self._ask_save("dxf", [("DXF", "*.dxf")])
        if not p: return
        try:
            build_dxf(p, self.sides, self.comp); self._after_export(p)
        except Exception as ex:
            messagebox.showerror(self.tr("msg_err"), self.tr("msg_exporterr", e=str(ex)))

    # ------------------------------ projects -------------------------------
    def new_project(self):
        if self.sides and not messagebox.askyesno(self.tr("msg_warn"), self.tr("msg_confirmnew")): return
        self._defaults(); self.sides = []; self.project_path = None
        self.input.delete("1.0", "end"); self.refresh_all(); self.status(self.tr("msg_new"))

    def save_project(self, ask):
        p = self.project_path if (not ask and self.project_path) else self._ask_save("json", [("JSON", "*.json")])
        if not p: return
        try:
            with open(p, "w", encoding="utf-8") as f:
                json.dump(project_json(self.get_meta(), self.sides), f, ensure_ascii=False, indent=1)
            self.project_path = p; self.status(self.tr("msg_saved", path=p))
        except Exception as ex:
            messagebox.showerror(self.tr("msg_err"), str(ex))

    def open_project(self):
        p = filedialog.askopenfilename(filetypes=[("JSON", "*.json"), ("All", "*.*")])
        if not p: return
        try:
            with open(p, "r", encoding="utf-8-sig") as f: data = json.load(f)
            sides = [{"a": int(s.get("a", 0)), "b": int(s.get("b", 0)), "az": float(s["az"]) % 360,
                      "dist": float(s["dist"]), "nb": str(s.get("nb", ""))} for s in data["sides"]]
            self.sides, _ = repair_chain(sides)
            self._defaults(); self.apply_meta(data.get("meta", {}))
            self.project_path = p; self.refresh_all(); self.status(self.tr("msg_loaded", path=p))
        except Exception as ex:
            messagebox.showerror(self.tr("msg_err"), str(ex))

    # ------------------------------ settings -------------------------------
    def _gather_settings(self):
        s = dict(self.settings)
        s.update(lang=self.lang, doc_lang=self.doclang_key, style=self.style_key,
                 tol=self.opt_int("tol", 5000), vara=self.opt_float("vara", VARA_DEFAULT),
                 n0=self.opt_float("n0", 1000.0), e0=self.opt_float("e0", 1000.0),
                 dec=self.opt_int("dec", 2),
                 autoparse=self.ov["autoparse"].get(), autopreview=self.ov["autopreview"].get(),
                 openafter=self.ov["openafter"].get(), autosave=self.ov["autosave"].get(),
                 hook_url=self.ov["hook_url"].get().strip(), hook_token=self.ov["hook_token"].get().strip())
        try: s["geo"] = self.root.geometry()
        except Exception: pass
        return s

    def save_settings(self):
        self.settings = self._gather_settings()
        try:
            with open(os.path.join(self.data_dir, "settings.json"), "w", encoding="utf-8") as f:
                json.dump(self.settings, f, ensure_ascii=False, indent=1)
            self.status(self.tr("msg_settsaved"))
        except Exception as ex:
            messagebox.showerror(self.tr("msg_err"), str(ex))

    def _load_settings(self):
        try:
            with open(os.path.join(self.data_dir, "settings.json"), "r", encoding="utf-8") as f:
                self.settings.update(json.load(f))
        except Exception: pass

    def reset_settings(self):
        self.settings = default_settings()
        self.ov["tol"].set(str(self.settings["tol"])); self.ov["vara"].set(str(self.settings["vara"]))
        self.ov["n0"].set(str(self.settings["n0"])); self.ov["e0"].set(str(self.settings["e0"]))
        self.ov["dec"].set(str(self.settings["dec"]))
        for k in ("autoparse", "autopreview", "openafter", "autosave"): self.ov[k].set(self.settings[k])
        self.ov["hook_url"].set(""); self.ov["hook_token"].set("")
        self.style_key = self.settings["style"]; self.doclang_key = self.settings["doc_lang"]
        self.retranslate(); self.refresh_all(); self.status(self.tr("msg_setreset"))

    def open_folder(self):
        try:
            if hasattr(os, "startfile"): os.startfile(self.data_dir)
            else:
                import subprocess
                subprocess.Popen(["xdg-open", self.data_dir])
        except Exception: pass

    def _restore_session(self):
        try:
            with open(os.path.join(self.data_dir, "session.json"), "r", encoding="utf-8") as f:
                d = json.load(f)
            self._defaults(); self.apply_meta(d.get("meta", {}))
            self.sides, _ = repair_chain([dict(s) for s in d.get("sides", [])])
            self.input.delete("1.0", "end"); self.input.insert("1.0", d.get("input", ""))
            self.refresh_all()
            return bool(self.sides)
        except Exception:
            return False

    def on_close(self):
        try:
            self.settings = self._gather_settings()
            with open(os.path.join(self.data_dir, "settings.json"), "w", encoding="utf-8") as f:
                json.dump(self.settings, f, ensure_ascii=False, indent=1)
            if self.settings["autosave"]:
                with open(os.path.join(self.data_dir, "session.json"), "w", encoding="utf-8") as f:
                    json.dump({"meta": self.get_meta(), "sides": self.sides,
                               "input": self.input.get("1.0", "end")}, f, ensure_ascii=False)
        except Exception: pass
        self.root.destroy()

    # ------------------------------- dialogs -------------------------------
    def show_text(self, title_key, text_key, **kw):
        w = tk.Toplevel(self.root); w.title(self.tr(title_key)); w.geometry("620x520")
        t = scrolledtext.ScrolledText(w, wrap="word", font="TkFixedFont")
        t.pack(fill="both", expand=True, padx=8, pady=8)
        t.insert("1.0", self.tr(text_key, **kw)); t.config(state="disabled")
        tk.Button(w, text=self.tr("msg_ok"), command=w.destroy).pack(pady=(0, 8))
        w.transient(self.root)

    # ------------------------------- network -------------------------------
    def _run(self, name, fn, ok, err):
        if name in self.busy: return
        self.busy.add(name); self._cbs[name] = (ok, err)
        def worker():
            try: payload = fn()
            except Exception as ex: self.q.put((name, False, str(ex)))
            else: self.q.put((name, True, payload))
        threading.Thread(target=worker, daemon=True).start()

    def _poll(self):
        try:
            while True:
                name, okflag, payload = self.q.get_nowait()
                self.busy.discard(name)
                ok, err = self._cbs.get(name, (None, None))
                cb = ok if okflag else err
                if cb:
                    try: cb(payload)
                    except Exception: logging.exception("callback")
        except queue.Empty:
            pass
        self.root.after(80, self._poll)

    def _net_label(self):
        txt = self.tr({"online": "st_online", "offline": "st_offline",
                       "checking": "st_checking"}.get(self.net_state, "st_unknown"))
        self.net_lbl.config(text=txt)
        if hasattr(self, "conn_lbl"): self.conn_lbl.config(text=txt)

    def check_conn(self):
        self.net_state = "checking"; self._net_label()
        def work():
            for host, url in (("google.com", "https://www.google.com/generate_204"),
                              ("pypi.org", "https://pypi.org/simple/")):
                try:
                    st, _ = _http(url, timeout=6)
                    if st in (200, 204): return host
                except Exception: continue
            raise RuntimeError("no connection")
        def ok(host):
            self.net_state = "online"; self._net_label(); self.status(self.tr("msg_netok", host=host))
        def err(e):
            self.net_state = "offline"; self._net_label(); self.status(self.tr("msg_netfail", e=e))
        self._run("conn", work, ok, err)

    def geocode(self):
        q = self.geo_query.get().strip()
        if not q: return
        def work():
            import urllib.parse
            url = ("https://nominatim.openstreetmap.org/search?format=jsonv2&addressdetails=1&limit=5&accept-language="
                   + self.lang + "&q=" + urllib.parse.quote(q))
            st, body = _http(url, timeout=8)
            return json.loads(body.decode("utf-8"))
        def ok(res):
            self.geo_results = res
            self.geo_lb.delete(0, "end")
            if not res: self.status(self.tr("msg_geonone")); return
            for r in res: self.geo_lb.insert("end", r.get("display_name", "")[:110])
            self.net_state = "online"; self._net_label()
        def err(e):
            self.net_state = "offline"; self._net_label(); self.status(self.tr("msg_netfail", e=e))
        self._run("geo", work, ok, err)

    def apply_geo(self):
        sel = self.geo_lb.curselection()
        if not sel or not self.geo_results:
            self.status(self.tr("msg_geonone")); return
        r = self.geo_results[sel[0]]
        addr = r.get("address", {})
        muni = (addr.get("city") or addr.get("town") or addr.get("village") or
                addr.get("municipality") or addr.get("hamlet") or addr.get("county") or "")
        depto = addr.get("state", "")
        if muni: self.vars["muni"].set(muni)
        if depto: self.vars["depto"].set(DEPT_FIX.get(strip_accents(depto).lower(), depto))
        if addr.get("country"): self.vars["country"].set(addr["country"])
        lat = float(r.get("lat", 0)); lon = float(r.get("lon", 0))
        self.lat_v.set("%.6f" % lat); self.lon_v.set("%.6f" % lon)
        zone = int((lon + 180) / 6) + 1; hem = "N" if lat >= 0 else "S"
        self.refresh_all()
        self.status(self.tr("msg_geoapplied", place=muni or r.get("display_name", "")[:40],
                            lat="%.5f" % lat, lon="%.5f" % lon, zone=zone, hem=hem))

    def reverse_geo(self):
        try: lat = float(self.lat_v.get()); lon = float(self.lon_v.get())
        except ValueError: return
        def work():
            url = ("https://nominatim.openstreetmap.org/reverse?format=jsonv2&addressdetails=1&accept-language="
                   + self.lang + "&lat=%f&lon=%f" % (lat, lon))
            st, body = _http(url, timeout=8)
            return [json.loads(body.decode("utf-8"))]
        def ok(res):
            self.geo_results = res; self.geo_lb.delete(0, "end")
            self.geo_lb.insert("end", res[0].get("display_name", "")[:110])
            self.geo_lb.selection_set(0); self.apply_geo()
        def err(e): self.status(self.tr("msg_netfail", e=e))
        self._run("rev", work, ok, err)

    def fetch_time(self):
        def work():
            try:
                st, body = _http("https://worldtimeapi.org/api/timezone/America/Tegucigalpa", timeout=6)
                return json.loads(body.decode("utf-8"))["datetime"][:10]
            except Exception:
                st, body = _http("https://timeapi.io/api/Time/current/zone?timeZone=America/Tegucigalpa", timeout=6)
                return json.loads(body.decode("utf-8"))["dateTime"][:10]
        def ok(d):
            self.vars["date"].set(d); self.status(self.tr("msg_timeok", date=d))
        def err(e): self.status(self.tr("msg_timefail", e=e))
        self._run("time", work, ok, err)

    def lib_check(self):
        def work():
            try:
                import fpdf
                cur = getattr(fpdf, "__version__", "?")
            except ImportError:
                cur = "not installed"
            st, body = _http("https://pypi.org/pypi/fpdf2/json", timeout=8)
            latest = json.loads(body.decode("utf-8"))["info"]["version"]
            return cur, latest
        def ok(r):
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_libok", cur=r[0], latest=r[1]))
        def err(e): self.status(self.tr("msg_libfail", e=e))
        self._run("lib", work, ok, err)

    def _hook_headers(self, ctype):
        h = {"Content-Type": ctype}
        tok = self.ov["hook_token"].get().strip()
        if tok: h["Authorization"] = "Bearer " + tok
        return h

    def hook_test(self):
        url = self.ov["hook_url"].get().strip()
        if not url: return
        def work():
            data = json.dumps({"event": "test", "app": APP_NAME, "version": APP_VERSION}).encode("utf-8")
            st, body = _http(url, data=data, headers=self._hook_headers("application/json"), timeout=10)
            return st, body[:200].decode("utf-8", "replace")
        def ok(r): messagebox.showinfo(self.tr("msg_ok"), self.tr("msg_hookok", code=r[0], body=r[1]))
        def err(e): messagebox.showerror(self.tr("msg_err"), self.tr("msg_hookfail", e=e))
        self._run("hook", work, ok, err)

    def hook_upload(self):
        url = self.ov["hook_url"].get().strip()
        if not url: return
        if not self.last_pdf or not os.path.exists(self.last_pdf):
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_nopdf")); return
        path = self.last_pdf
        def work():
            boundary = "----CadastralConverterBoundary7ma4d9"
            fname = os.path.basename(path)
            with open(path, "rb") as f: content = f.read()
            body = (("--%s\r\nContent-Disposition: form-data; name=\"file\"; filename=\"%s\"\r\n"
                     "Content-Type: application/pdf\r\n\r\n" % (boundary, fname)).encode("utf-8")
                    + content + ("\r\n--%s--\r\n" % boundary).encode("utf-8"))
            st, resp = _http(url, data=body,
                             headers=self._hook_headers("multipart/form-data; boundary=" + boundary), timeout=20)
            return st, resp[:200].decode("utf-8", "replace")
        def ok(r): messagebox.showinfo(self.tr("msg_ok"), self.tr("msg_uploadok", code=r[0], body=r[1]))
        def err(e): messagebox.showerror(self.tr("msg_err"), self.tr("msg_uploadfail", e=e))
        self._run("upload", work, ok, err)


def main():
    if os.name == "nt":
        try:
            import ctypes
            try: ctypes.windll.shcore.SetProcessDpiAwareness(1)
            except Exception:
                try: ctypes.windll.user32.SetProcessDPIAware()
                except Exception: pass
        except Exception: pass
    root = tk.Tk()
    App(root)
    root.mainloop()

if __name__ == "__main__":
    try:
        main()
    except Exception:
        err = traceback.format_exc()
        try:
            logging.error(err)
        except Exception:
            pass
        try:
            messagebox.showerror(APP_NAME, err)
        except Exception:
            sys.stderr.write(err)
