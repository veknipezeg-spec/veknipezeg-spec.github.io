#!/usr/bin/env python3
# -*- coding: utf-8 -*-
'''
Cadastral Converter / Conversor Catastral  v2.1.1
Smart survey-text understanding + municipal cadastral document generator.
Native tkinter window, default styles, instant startup.

PDF: fpdf2 (auto-installed on first use, incl. inside a frozen .exe).
     If fpdf2 cannot be obtained, a built-in zero-dependency PDF writer is used,
     so plan + narrative export always works, even fully offline.
PDF text import: built-in stdlib extractor (zlib); PyMuPDF used only as backup.

Understands (auto-detected, Spanish & English):
  garbled/OCR traverse tables in any column order, station/target pairs,
  metes-and-bounds narrative, curves (radius/arc/delta/chord), 15+ bearing
  notations, compact DDMMSS, trailing NE, gons, spelled-out numbers,
  azimuths, coordinates N/E, E/N, UTM, lat/lon, JSON/GeoJSON,
  feet/varas/chains/links/yards, m2/v2/ha/manzanas/acres/tareas,
  Honduras municipality gazetteer repair, vara inferred from m2/v2 pair,
  closure-driven OCR repair, multi-lot block splitting + batch export.

Build .exe:
  pip install pyinstaller
  pyinstaller --onefile --noconsole --name CadastralConverter cadastral_converter.py
'''
from __future__ import annotations
import math, re, json, os, sys, io, zlib, unicodedata, datetime, difflib

APP_NAME = "CadastralConverter"
APP_VERSION = "2.1.1"
VARA_DEFAULT = 0.835

# ============================ TEXT NORMALIZATION ============================
def strip_accents(s):
    return "".join(c for c in unicodedata.normalize("NFD", str(s))
                   if unicodedata.category(c) != "Mn")

def fold(s):
    return strip_accents(str(s)).lower().strip()

_FULLWIDTH = str.maketrans({
    "：": ":", "，": ",", "（": "(", "）": ")", "；": ";", "！": "!", "？": "?",
    "“": '"', "”": '"', "„": '"', "‘": "'", "’": "'", "´": "'", "′": "'",
    "″": '"', "–": "-", "—": "-", "‑": "-", "−": "-", "…": "...",
    "\u00a0": " ", "\t": " ", "\u200b": "", "\u200c": "", "\u200d": "", "\ufeff": ""})
_DEGREE_CHARS = "ºª˚∘⁰"

def normalize_text(t):
    t = str(t)
    for ch in _DEGREE_CHARS:
        t = t.replace(ch, "°")
    t = t.translate(_FULLWIDTH)
    t = unicodedata.normalize("NFKC", t)
    t = t.translate(_FULLWIDTH)
    for ch in _DEGREE_CHARS:
        t = t.replace(ch, "°")
    return t.replace("\r\n", "\n").replace("\r", "\n")

# ============================ NUMBER PARSING ================================
def parse_num(tok):
    s = str(tok).strip().replace("\u00a0", " ")
    s = re.sub(r"[A-Za-z°º'\"()]+", "", s).strip().replace(" ", "")
    if not s or s in ".-,+-":
        raise ValueError("empty number")
    if re.fullmatch(r"[+-]?\d{1,3}(,\d{3})+(\.\d+)?", s):
        s = s.replace(",", "")
    elif re.fullmatch(r"[+-]?\d{1,3}(\.\d{3})+(,\d+)?", s):
        s = s.replace(".", "").replace(",", ".")
    elif "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        a, _, b = s.partition(",")
        if len(b) == 3 and b.isdigit() and a.lstrip("+-").isdigit() and 0 < len(a.lstrip("+-")) <= 3 and s.count(",") == 1:
            s = a + b
        else:
            s = s.replace(",", ".")
    return float(s)

NUM_RE = re.compile(r"\d+(?:[.,]\d+)?")
SNUM_RE = re.compile(r"[+-]?\d+(?:[.,]\d+)?")

_ES_SMALL = {"cero": 0, "un": 1, "uno": 1, "una": 1, "dos": 2, "tres": 3, "cuatro": 4,
    "cinco": 5, "seis": 6, "siete": 7, "ocho": 8, "nueve": 9, "diez": 10, "once": 11,
    "doce": 12, "trece": 13, "catorce": 14, "quince": 15, "dieciseis": 16, "diecisiete": 17,
    "dieciocho": 18, "diecinueve": 19, "veinte": 20, "veintiun": 21, "veintiuno": 21,
    "veintidos": 22, "veintitres": 23, "veinticuatro": 24, "veinticinco": 25,
    "veintiseis": 26, "veintisiete": 27, "veintiocho": 28, "veintinueve": 29,
    "treinta": 30, "cuarenta": 40, "cincuenta": 50, "sesenta": 60, "setenta": 70,
    "ochenta": 80, "noventa": 90}
_ES_HUND = {"cien": 100, "ciento": 100, "doscientos": 200, "doscientas": 200,
    "trescientos": 300, "trescientas": 300, "cuatrocientos": 400, "cuatrocientas": 400,
    "quinientos": 500, "quinientas": 500, "seiscientos": 600, "seiscientas": 600,
    "setecientos": 700, "setecientas": 700, "ochocientos": 800, "ochocientas": 800,
    "novecientos": 900, "novecientas": 900}
_EN_SMALL = {"zero": 0, "one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6,
    "seven": 7, "eight": 8, "nine": 9, "ten": 10, "eleven": 11, "twelve": 12,
    "thirteen": 13, "fourteen": 14, "fifteen": 15, "sixteen": 16, "seventeen": 17,
    "eighteen": 18, "nineteen": 19, "twenty": 20, "thirty": 30, "forty": 40, "fourty": 40,
    "fifty": 50, "sixty": 60, "seventy": 70, "eighty": 80, "ninety": 90}
_DIGIT_WORDS = {"cero": "0", "uno": "1", "un": "1", "dos": "2", "tres": "3", "cuatro": "4",
    "cinco": "5", "seis": "6", "siete": "7", "ocho": "8", "nueve": "9",
    "zero": "0", "one": "1", "two": "2", "three": "3", "four": "4", "five": "5",
    "six": "6", "seven": "7", "eight": "8", "nine": "9"}

def _w2i(tokens, lang):
    small = _ES_SMALL if lang == "es" else _EN_SMALL
    acc = 0; cur = 0; got = False
    for w in tokens:
        w = fold(w)
        if not w or w in ("y", "con", "de", "and"):
            continue
        if w.isdigit():
            cur += int(w); got = True; continue
        if w in small:
            cur += small[w]; got = True
        elif lang == "es" and w in _ES_HUND:
            cur += _ES_HUND[w]; got = True
        elif lang == "en" and w == "hundred":
            cur = (cur or 1) * 100; got = True
        elif w in ("mil", "thousand"):
            acc += (cur or 1) * 1000; cur = 0; got = True
        elif w in ("millon", "millones", "million"):
            acc += (cur or 1) * 1000000; cur = 0; got = True
        else:
            return None
    return acc + cur if got else None

def words_to_number(s, lang=None):
    toks = re.findall(r"[a-z]+|\d+", fold(str(s)).replace("-", " ").replace(",", " "))
    if not toks:
        return None
    dec_kw = {"punto", "coma", "point", "dot"}
    for lg in ([lang] if lang in ("es", "en") else ["es", "en"]):
        ip = []; dp = []; in_dec = False
        for t in toks:
            if t in dec_kw:
                in_dec = True; continue
            (dp if in_dec else ip).append(t)
        iv = _w2i(ip, lg) if ip else 0
        if iv is None:
            continue
        if not in_dec:
            return float(iv)
        if dp and all(t in _DIGIT_WORDS or t.isdigit() for t in dp):
            dstr = "".join(t if t.isdigit() else _DIGIT_WORDS[t] for t in dp)
        else:
            dv = _w2i(dp, lg)
            if dv is None:
                continue
            dstr = str(dv)
        if not dstr:
            return float(iv)
        return iv + int(dstr) / (10 ** len(dstr))
    return None

# ============================ UNITS =========================================
_LEN = {"m": 1, "metro": 1, "metros": 1, "mts": 1, "mt": 1, "meter": 1, "meters": 1,
    "ft": 0.3048, "pie": 0.3048, "pies": 0.3048, "feet": 0.3048, "foot": 0.3048,
    "chain": 20.1168, "chains": 20.1168, "cadena": 20.1168, "cadenas": 20.1168, "ch": 20.1168,
    "link": 0.201168, "links": 0.201168, "yd": 0.9144, "yard": 0.9144, "yards": 0.9144,
    "yarda": 0.9144, "yardas": 0.9144, "km": 1000, "cm": 0.01, "mm": 0.001}

def len_to_m(val, unit, vara=VARA_DEFAULT):
    u = fold(unit).rstrip(".")
    if u in ("vara", "varas", "vrs", "vr", "v"):
        return val * vara
    return val * _LEN.get(u, 1.0)

def area_to_m2(val, unit, vara=VARA_DEFAULT):
    u = fold(unit).replace(" ", "").rstrip(".")
    v2 = vara * vara
    if u in ("m2", "mt2", "mts2", "m²", "metroscuadrados", "squaremeters", "sqm"):
        return val
    if u in ("v2", "v²", "varascuadradas", "squarevaras"):
        return val * v2
    if u in ("ha", "hectarea", "hectareas", "hectare", "hectares"):
        return val * 10000.0
    if u in ("mz", "manzana", "manzanas"):
        return val * 10000.0 * v2
    if u in ("ac", "acre", "acres"):
        return val * 4046.8564224
    if u in ("ft2", "pie2", "piescuadrados", "squarefeet", "sqft"):
        return val * 0.09290304
    if u in ("km2", "km²"):
        return val * 1e6
    if u in ("tarea", "tareas"):
        return val * 625.0 * v2
    if u in ("caballeria", "caballerias"):
        return val * 640000.0 * v2
    return val

# ============================ GAZETTEER =====================================
HONDURAS_DEPTS = ["Atlántida", "Choluteca", "Colón", "Comayagua", "Copán", "Cortés",
    "El Paraíso", "Francisco Morazán", "Gracias a Dios", "Intibucá", "Islas de la Bahía",
    "La Paz", "Lempira", "Ocotepeque", "Olancho", "Santa Bárbara", "Valle", "Yoro"]
DEPT_FIX = {fold(d): d for d in HONDURAS_DEPTS}
_MUNI_RAW = {
 "Atlántida": "La Ceiba|Arizona|El Porvenir|Esparta|Jutiapa|La Masica|San Francisco|Tela",
 "Colón": "Trujillo|Balfate|Iriona|Limón|Sabá|Santa Fe|Santa Rosa de Aguán|Sonaguera|Tocoa|Bonito Oriental",
 "Comayagua": "Comayagua|Ajuterique|El Rosario|Esquías|Humuya|La Libertad|La Trinidad|Lejamaní|Meámbar|Minas de Oro|Ojos de Agua|San Jerónimo|San José de Comayagua|San José del Potrero|San Luis|San Sebastián|Siguatepeque|Villa de San Antonio|Las Lajas|Taulabé",
 "Copán": "Santa Rosa de Copán|Cabañas|Concepción|Copán Ruinas|Corquín|Cucuyagua|Dolores|Dulce Nombre|El Paraíso|Florida|La Jigua|La Unión|Nueva Arcadia|San Agustín|San Antonio|San Jerónimo|San José|San Juan de Opoa|San Nicolás|San Pedro|Santa Rita|Trinidad de Copán|Veracruz",
 "Cortés": "San Pedro Sula|Choloma|Omoa|Pimienta|Potrerillos|Puerto Cortés|San Antonio de Cortés|San Francisco de Yojoa|San Manuel|Santa Cruz de Yojoa|Villanueva|La Lima",
 "Choluteca": "Choluteca|Apacilagua|Concepción de María|Duyure|El Corpus|El Triunfo|Marcovia|Morolica|Namasigüe|Orocuina|Pespire|San Antonio de Flores|San Isidro|Santa Ana de Yusguare",
 "El Paraíso": "Yuscarán|Alauca|Danlí|El Paraíso|Güinope|Jacaleapa|Liure|Morocelí|Oropolí|Potrerillos|San Antonio de Flores|San Lucas|San Matías|Soledad|Teupasenti|Texiguat|Vado Ancho|Yauyupe|Trojes",
 "Francisco Morazán": "Tegucigalpa|Distrito Central|Alubarén|Cedros|Curarén|El Porvenir|Guaimaca|La Libertad|La Venta|Lepaterique|Maraita|Marale|Nueva Armenia|Ojojona|Orica|Reitoca|Sabanagrande|San Antonio de Oriente|San Buenaventura|San Ignacio|San Juan de Flores|San Miguelito|Santa Ana|Santa Lucía|Talanga|Tatumbla|Valle de Ángeles|Villa de San Francisco|Vallecillo",
 "Gracias a Dios": "Puerto Lempira|Brus Laguna|Ahuas|Juan Francisco Bulnes|Ramón Villeda Morales|Wampusirpi",
 "Intibucá": "La Esperanza|Camasca|Colomoncagua|Concepción|Dolores|Intibucá|Jesús de Otoro|Magdalena|Masaguara|San Antonio|San Isidro|San Juan|San Marcos de la Sierra|San Miguelito|Santa Lucía|Yamaranguila|San Francisco de Opalaca",
 "Islas de la Bahía": "Roatán|Guanaja|José Santos Guardiola|Utila",
 "La Paz": "La Paz|Aguanqueterique|Cabañas|Cane|Chinacla|Guajiquiro|Lauterique|Marcala|Mercedes de Oriente|Opatoro|San Antonio del Norte|San José|San Juan|San Pedro de Tutule|Santa Ana|Santa Elena|Santa María|Santiago de Puringla|Yarula",
 "Lempira": "Gracias|Belén|Candelaria|Cololaca|Erandique|Gualcince|Guarita|La Campa|La Iguala|La Unión|La Virtud|Lepaera|Mapulaca|Piraera|San Andrés|San Francisco|San Juan Guarita|San Manuel Colohete|San Rafael|San Sebastián|Santa Cruz|Talgua|Tambla|Tomalá|Valladolid|Virginia|San Marcos de Caiquín",
 "Ocotepeque": "Ocotepeque|Nueva Ocotepeque|Belén Gualcho|Concepción|Dolores Merendón|Fraternidad|La Encarnación|La Labor|Lucerna|Mercedes|San Fernando|San Francisco del Valle|San Jorge|San Marcos|Santa Fe|Sensenti|Sinuapa",
 "Olancho": "Juticalpa|Campamento|Catacamas|Concordia|Dulce Nombre de Culmí|El Rosario|Esquipulas del Norte|Gualaco|Guarizama|Guata|Guayape|Jano|La Unión|Mangulile|Manto|Salamá|San Esteban|San Francisco de Becerra|San Francisco de la Paz|Santa María del Real|Silca|Yocón|Patuca",
 "Santa Bárbara": "Santa Bárbara|Atima|Azacualpa|Ceguaca|Chinda|Concepción del Norte|Concepción del Sur|El Níspero|Gualala|Ilama|Las Vegas|Macuelizo|Naranjito|Nuevo Celilac|Petoa|Protección|Quimistán|San Francisco de Ojuera|San José de Colinas|San Luis|San Marcos|San Nicolás|San Pedro Zacapa|San Vicente Centenario|Santa Rita|Trinidad|Las Flores",
 "Valle": "Nacaome|Alianza|Amapala|Aramecina|Caridad|Goascorán|Langue|San Francisco de Coray|San Lorenzo",
 "Yoro": "Yoro|Arenal|El Negrito|El Progreso|Jocón|Morazán|Olanchito|Santa Rita|Sulaco|Victoria|Yorito"}
MUNI_DEPT = {}
for _d, _s in _MUNI_RAW.items():
    for _n in _s.split("|"):
        MUNI_DEPT[fold(_n)] = (_n, _d)
_MUNI_KEYS = list(MUNI_DEPT.keys())
WORD_FIX = {"alcaldia": "Alcaldía", "paraiso": "Paraíso", "cortes": "Cortés",
    "colon": "Colón", "copan": "Copán", "atlantida": "Atlántida", "intibuca": "Intibucá",
    "yauyupe": "Yauyupe", "municipal": "Municipal", "gormin": "Garmin", "danli": "Danlí",
    "estacion": "Estación", "cartografico": "Cartográfico", "cartografica": "Cartográfica"}

def _lev(a, b):
    if a == b:
        return 0
    la, lb = len(a), len(b)
    if abs(la - lb) > 3:
        return 99
    prev = list(range(lb + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[lb]

def fuzzy_place(name, kind="muni"):
    f = fold(name)
    if not f:
        return name, False, None
    if kind == "depto":
        if f in DEPT_FIX:
            return DEPT_FIX[f], DEPT_FIX[f] != name, None
        m = difflib.get_close_matches(f, list(DEPT_FIX.keys()), n=1, cutoff=0.84)
        return (DEPT_FIX[m[0]], True, None) if m else (name, False, None)
    if f in MUNI_DEPT:
        canon, dept = MUNI_DEPT[f]
        return canon, canon != name, dept
    m = difflib.get_close_matches(f, _MUNI_KEYS, n=1, cutoff=0.86)
    if not m and len(f) >= 6:
        best = None; bd = 3
        for k in _MUNI_KEYS:
            d = _lev(f, k)
            if d < bd:
                bd = d; best = k
        if best and bd <= 2:
            m = [best]
    if m:
        canon, dept = MUNI_DEPT[m[0]]
        return canon, True, dept
    return name, False, None

def fix_word(w):
    return WORD_FIX.get(fold(w), w)

# ============================ DATES =========================================
MONTHS = {}
for _i, _n in enumerate(["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
        "agosto", "septiembre", "octubre", "noviembre", "diciembre"], 1):
    MONTHS[_n] = _i; MONTHS[_n[:3]] = _i
MONTHS["setiembre"] = 9; MONTHS["set"] = 9
for _i, _n in enumerate(["january", "february", "march", "april", "may", "june", "july",
        "august", "september", "october", "november", "december"], 1):
    MONTHS[_n] = _i; MONTHS[_n[:3]] = _i

def parse_date_any(t):
    t = normalize_text(str(t))
    if re.search(r"\b(hoy|today)\b", t, re.I):
        return datetime.date.today().isoformat()
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", t)
    if m:
        return "%04d-%02d-%02d" % (int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.search(r"(\d{1,2})\s+de\s+([A-Za-zÁÉÍÓÚáéíóúñ]+)\.?\s+(?:de\s+|del\s+)?(\d{4})", t)
    if m:
        mo = MONTHS.get(fold(m.group(2)))
        if mo:
            return "%04d-%02d-%02d" % (int(m.group(3)), mo, int(m.group(1)))
    m = re.search(r"([A-Za-z]+)\.?\s+(\d{1,2}),?\s+(\d{4})", t)
    if m:
        mo = MONTHS.get(fold(m.group(1)))
        if mo:
            return "%04d-%02d-%02d" % (int(m.group(3)), mo, int(m.group(2)))
    m = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})", t)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        d, mo = (a, b) if not (b > 12 and a <= 12) else (b, a)
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return "%04d-%02d-%02d" % (y, mo, d)
    return None

# ============================ BEARINGS ======================================
def _quad_azimuth(ns, deg, ew):
    ns = str(ns).upper()[0]; ew = str(ew).upper()[0]
    if ns == "N" and ew == "E":
        return deg % 360
    if ns == "S" and ew == "E":
        return (180.0 - deg) % 360
    if ns == "S" and ew == "W":
        return (180.0 + deg) % 360
    return (360.0 - deg) % 360

_DEG = r"(?:[°ºª*:]|grados?|degrees?|deg\.?|-)"
_MIN = r"(?:['´′*:]|min(?:utos?|utes?)?\.?|m(?=\s*\d)|-)"
_SEC = r"(?:[\"″]|''|seg(?:undos?)?\.?|seconds?\.?|s(?=\s*[EOWeow])|-)"
_NS = r"(?P<ns>N(?:orte|orth)?|S(?:ur|outh)?)"
_EW = r"(?P<ew>E(?:ste|ast)?|O(?:este)?|W(?:est)?)"
QUAD_RE = re.compile(
    r"(?<![A-Za-z0-9])" + _NS + r"\s*"
    r"(?P<d>\d{1,3}(?:[.,]\d+)?)\s*(?:" + _DEG + r"\s*)?"
    r"(?:(?P<m>\d{1,2})\s*(?:" + _MIN + r"\s*)?"
    r"(?:(?P<s>\d{1,2}(?:[.,]\d+)?)\s*(?:" + _SEC + r"\s*)?)?)?"
    + _EW + r"(?![a-záéíóúñ])", re.I)
TRAIL_RE = re.compile(
    r"(?<![A-Za-z0-9])(?P<d>\d{1,3})\s*" + _DEG + r"\s*(?P<m>\d{1,2})\s*" + _MIN +
    r"\s*(?P<s>\d{1,2}(?:[.,]\d+)?)\s*" + _SEC + r"\s*(?P<ns>[NS])\s*(?P<ew>[EOW])(?![A-Za-z])", re.I)
COMPACT_RE = re.compile(
    r"(?<![A-Za-z0-9])(?P<ns>[NS])\s*(?P<d>\d{1,2})(?P<m>\d{2})(?P<s>\d{2}(?:[.,]\d+)?)\s*(?P<ew>[EOW])(?![A-Za-z0-9])", re.I)
WORD_BEAR_RE = re.compile(
    r"(?<![A-Za-z])(?P<ns>Norte|North|Sur|South)\s+(?P<body>[^.;\n]{3,90}?)\s+(?P<ew>Este|East|Oeste|West)(?![A-Za-z])", re.I)
AZ_RE = re.compile(
    r"(?<![A-Za-z])az(?:imut|imuth)?\.?\s*[:=]?\s*(?P<d>\d{1,3}(?:[.,]\d+)?)"
    r"(?:\s*(?:°|grados?|deg)\s*(?P<m>\d{1,2})\s*(?:'|min)\s*(?P<s>\d{1,2}(?:[.,]\d+)?)\s*(?:\"|seg)?)?", re.I)
GON_TOKEN = r"(?:gon(?:es)?|grad(?:ianes|s)?|grades?)"
GON_RE = re.compile(r"(?<![A-Za-z0-9])(?P<v>\d{1,3}(?:[.,]\d+)?)\s*" + GON_TOKEN + r"\b", re.I)
GON_WORD_RE = re.compile(r"\b" + GON_TOKEN + r"\b", re.I)

def _mk_quad(m, style, conf):
    try:
        d = parse_num(m.group("d"))
        mm = parse_num(m.group("m")) if m.groupdict().get("m") else 0.0
        ss = parse_num(m.group("s")) if m.groupdict().get("s") else 0.0
    except Exception:
        return None
    if d < 0 or d > 90 or mm >= 60 or ss >= 60 or (d == 90 and (mm or ss)):
        return None
    if ("," in m.group("d") or "." in m.group("d")) and (mm or ss):
        return None
    return {"start": m.start(), "end": m.end(), "conf": conf, "style": style,
            "raw": m.group(0),
            "az": _quad_azimuth(m.group("ns"), d + mm / 60.0 + ss / 3600.0, m.group("ew"))}

def _word_body_dms(body):
    if re.search(r"colinda|punto|distancia|adjoin|point|distance|\bcon\b", body, re.I):
        return None
    unit_re = r"(grados?|degrees?|deg|°|minutos?|minutes?|min|'|segundos?|seconds?|sec|\")"
    vals = {"d": None, "m": None, "s": None}; cur = ""
    for tok in re.split(unit_re, body, flags=re.I):
        if not tok:
            continue
        if re.fullmatch(unit_re, tok, re.I):
            f = fold(tok)[0]
            key = "d" if f in ("g", "d") or tok == "°" else ("m" if f == "m" or tok == "'" else "s")
            v = words_to_number(cur) if cur.strip() else None
            if v is None:
                return None
            vals[key] = v; cur = ""
        else:
            cur += tok
    if cur.strip():
        for k in ("d", "m", "s"):
            if vals[k] is None:
                v = words_to_number(cur)
                if v is None:
                    return None
                vals[k] = v
                break
        else:
            return None
    if vals["d"] is None:
        return None
    d = vals["d"]; mm = vals["m"] or 0.0; ss = vals["s"] or 0.0
    if d > 90 or mm >= 60 or ss >= 60:
        return None
    return d + mm / 60.0 + ss / 3600.0

def find_bearings(t):
    out = []
    for m in QUAD_RE.finditer(t):
        b = _mk_quad(m, "quad", 0.95)
        if b:
            out.append(b)
    for m in TRAIL_RE.finditer(t):
        b = _mk_quad(m, "trail", 0.9)
        if b:
            out.append(b)
    for m in COMPACT_RE.finditer(t):
        b = _mk_quad(m, "compact", 0.7)
        if b:
            out.append(b)
    for m in WORD_BEAR_RE.finditer(t):
        deg = _word_body_dms(m.group("body"))
        if deg is not None:
            out.append({"start": m.start(), "end": m.end(), "conf": 0.85, "style": "words",
                        "raw": m.group(0), "az": _quad_azimuth(m.group("ns"), deg, m.group("ew"))})
    for m in AZ_RE.finditer(t):
        try:
            d = parse_num(m.group("d"))
            mm = parse_num(m.group("m")) if m.groupdict().get("m") else 0.0
            ss = parse_num(m.group("s")) if m.groupdict().get("s") else 0.0
        except Exception:
            continue
        out.append({"start": m.start(), "end": m.end(), "conf": 0.9, "style": "azimuth",
                    "raw": m.group(0), "az": (d + mm / 60.0 + ss / 3600.0) % 360})
    for m in GON_RE.finditer(t):
        try:
            v = parse_num(m.group("v"))
        except Exception:
            continue
        out.append({"start": m.start(), "end": m.end(), "conf": 0.8, "style": "gons",
                    "raw": m.group(0), "az": (v * 0.9) % 360})
    out.sort(key=lambda b: (b["start"], -b["conf"], -(b["end"] - b["start"])))
    merged = []
    for b in out:
        if merged and b["start"] < merged[-1]["end"]:
            continue
        merged.append(b)
    return merged

def fmt_bearing(az):
    az = az % 360.0
    if az < 90:
        ns, ew, q = "N", "E", az
    elif az < 180:
        ns, ew, q = "S", "E", 180.0 - az
    elif az < 270:
        ns, ew, q = "S", "W", az - 180.0
    else:
        ns, ew, q = "N", "W", 360.0 - az
    h = int(round(q * 360000)); deg, h = divmod(h, 360000)
    minute, h = divmod(h, 6000)
    return "%s%d°%02d'%05.2f\"%s" % (ns, deg, minute, h / 100.0, ew)

def fmt_dist(d, dec=2):
    return ("%." + str(dec) + "f") % d

def parse_bearing_str(s, angle_unit="deg"):
    bs = find_bearings(normalize_text(s).strip())
    if bs:
        return bs[0]["az"]
    az = parse_num(s)
    if angle_unit == "gons":
        az *= 0.9
    if not (0 <= az <= 400):
        raise ValueError("bad bearing")
    return az % 360.0

# ============================ LABELS ========================================
_PT = r"(?:punto|point|v[eé]rtice|vertex|est(?:aci[oó]n)?|sta)\.?\s*"
LABEL_RE = re.compile(
    r"(?<![\w.])(?:" + _PT + r")?(?P<a>\d{1,3}|[A-Z]{1,2}\d{0,2}|P\d{1,3}|E\d{1,3})"
    r"\s*(?:[-–—>→/]|->|\ba(?:l)?\b|\bto\b)\s*(?:" + _PT + r")?"
    r"(?P<b>\d{1,3}|[A-Z]{1,2}\d{0,2}|P\d{1,3}|E\d{1,3})(?![\w.])", re.I)
STATION_RE = re.compile(r"(?m)^[ \t]*(\d{1,3})[ \t]+(\d{1,3})(?![\d.])[ \t]+(?=\d)")

def _lab_int(s):
    s = str(s).strip().upper()
    m = re.fullmatch(r"[PE]?(\d{1,3})", s)
    if m:
        return int(m.group(1))
    if re.fullmatch(r"[A-Z]{1,2}", s):
        n = 0
        for ch in s:
            n = n * 26 + (ord(ch) - 64)
        return n
    return None

def find_labels(t):
    out = []
    for m in LABEL_RE.finditer(t):
        a = _lab_int(m.group("a")); b = _lab_int(m.group("b"))
        if a is not None and b is not None:
            out.append({"start": m.start(), "end": m.end(), "a": a, "b": b})
    for m in STATION_RE.finditer(t):
        out.append({"start": m.start(), "end": m.end(),
                    "a": int(m.group(1)), "b": int(m.group(2))})
    out.sort(key=lambda l: l["start"])
    return out

def repair_chain(sides):
    n = len(sides)
    if n == 0:
        return sides, False
    if (sides[0]["a"] == 1 and all(sides[i]["b"] == sides[i + 1]["a"] for i in range(n - 1))
            and sides[-1]["b"] == sides[0]["a"]):
        return sides, False
    return [dict(s, a=i + 1, b=(i + 2) if i < n - 1 else 1) for i, s in enumerate(sides)], True

# ============================ METADATA ======================================
STOP_RE = re.compile(r"\d|Área|Area|Propietario|Owner|Escala|Scale|Total|Fecha|Date|Hoja|Hojo|Ubicaci|Trabajo|Equipo|Plano|Lado|Distancia|Rumbo|CICH", re.I)
HEADER_WORDS = {"lado", "distancia", "rumbo", "poligonal", "datos", "bearing", "distance",
    "side", "area", "área", "propietario", "escala", "total", "fecha", "hoja", "hojo",
    "ubicacion", "ubicación", "equipo", "plano", "trabajo", "mts", "m2", "v2", "q"}
_OWNER_PREFIX = re.compile(r"^(?:(?:the|la|el|los|las)\s+)?(?:property|propiedad)\s+(?:of|de)\s+", re.I)

def clean_name(s):
    s = re.sub(r"\s+", " ", str(s)).strip(" .,:;-()")
    s = re.sub(r"\b([A-ZÁÉÍÓÚÑ])\1(?=[a-záéíóúñ])", r"\1", s)
    toks = [t for t in s.split(" ") if t]
    while toks and (len(toks[0]) == 1 or fold(toks[0]) in ("a", "al", "con", "the", "of", "y")):
        toks.pop(0)
    while toks and len(toks[-1]) == 1:
        toks.pop()
    toks = [t for t in toks if not t.isdigit() and fold(t.strip(":.,()")) not in ("mts", "m", "m2", "v2", "ft", "varas")]
    if any(fold(t.strip(":.,()")) in HEADER_WORDS for t in toks):
        return ""
    return " ".join(fix_word(t) for t in toks)[:80].strip(" .,:;-")

def nb_clean(s):
    return clean_name(_OWNER_PREFIX.sub("", str(s).strip()))

_AREA_RX = re.compile(r"([\d.,]+)\s*(m2|mt2|mts2|m²|metros\s+cuadrados|square\s+meters|v2|v²|varas\s+cuadradas|square\s+varas|ha|hect[aá]reas?|hectares?|mz|manzanas?|acres?|ac|ft2|pies\s+cuadrados|square\s+feet|km2|tareas?|caballer[ií]as?)\b", re.I)

def extract_meta(text):
    t = normalize_text(text)
    meta = {}; notes = []
    m = re.search(r"(?:Lote|Lot|Parcela|Parcel)\s*#?\s*(\d{1,4})\s*[,\":]?\s*([A-Za-zÁÉÍÓÚÑáéíóúñ][A-Za-zÁÉÍÓÚÑáéíóúñ ]{0,40}?)?(?=\s*[.,\n\"]|$)", t)
    if m:
        meta["lot_num"] = m.group(1)
        name = (m.group(2) or "").strip()
        if name and not fold(name).startswith("de "):
            meta["lot_name"] = name
    m2 = v2 = None; got_m2 = got_v2 = False
    for am in _AREA_RX.finditer(t):
        try:
            val = parse_num(am.group(1))
        except Exception:
            continue
        u = fold(am.group(2))
        if u in ("v2", "v²", "varascuadradas", "squarevaras"):
            if v2 is None:
                v2 = val; got_v2 = True
        elif m2 is None:
            m2 = area_to_m2(val, u); got_m2 = True
            if u not in ("m2", "mt2", "mts2", "m²", "metroscuadrados", "squaremeters"):
                notes.append({"code": "area_conv", "unit": am.group(2)})
    am = re.search(r"[AÁ]rea\s*:\s*([\d.,]+)", t, re.I)
    if am and m2 is None:
        try:
            m2 = parse_num(am.group(1)); got_m2 = True
        except Exception:
            pass
    if got_m2 and got_v2 and v2 > 0 and m2 > 0:
        vv = math.sqrt(m2 / v2)
        if 0.70 < vv < 0.95:
            meta["_vara"] = "%.5f" % vv
            if abs(vv - VARA_DEFAULT) > 0.0008:
                notes.append({"code": "vara_inferred", "v": "%.5f" % vv})
    if m2 is not None:
        meta["area_m2"] = "%.2f" % m2
    if v2 is not None:
        meta["area_v2"] = "%.2f" % v2
    m = (re.search(r"pertenece a(?:\s+la|\s+el)?\s+(.+?)(?=[.,\n])", t, re.I) or
         re.search(r"(?:es\s+)?propiedad de\s+(.+?)(?=[.,\n])", t, re.I) or
         re.search(r"a nombre de\s+(.+?)(?=[.,\n])", t, re.I) or
         re.search(r"belongs to(?:\s+the)?\s+(.+?)(?=[.,\n])", t, re.I) or
         re.search(r"owned by\s+(.+?)(?=[.,\n])", t, re.I) or
         re.search(r"\bPropietario\s*:\s*(.+?)(?=\s*Total\b|\s*Owner\b|[.,\n]|$)", t, re.I) or
         re.search(r"\bOwner\s*:\s*(.+?)(?=\s*Total\b|[.,\n]|$)", t, re.I))
    owner = m.group(1).strip() if m else ""
    muni = depto = ""
    m = re.search(r"municipio de\s+([A-Za-zÁÉÍÓÚÑáéíóúñ ]+?)(?=[.,\n]| Departamento)", t, re.I) or \
        re.search(r"municipality of\s+([A-Za-z ]+?)(?=[.,\n]| Department)", t, re.I)
    if m:
        muni = m.group(1).strip()
    m = re.search(r"Departamento de\s+([A-Za-zÁÉÍÓÚÑáéíóúñ ]+?)(?=[.,\n])", t, re.I) or \
        re.search(r"Department of\s+([A-Za-z ]+?)(?=[.,\n])", t, re.I)
    if m:
        depto = m.group(1).strip()
    u = re.search(r"Ubicaci[oó]n\s*:\s*([^,\n]+?)\s*,\s*([^\n]+)", t, re.I) or \
        re.search(r"Location\s*:\s*([^,\n]+?)\s*,\s*([^\n]+)", t, re.I)
    if u:
        if not muni:
            muni = u.group(1).strip()
        if not depto:
            depto = u.group(2).strip()
    if muni:
        fx, changed, dept = fuzzy_place(muni, "muni")
        if changed:
            notes.append({"code": "gaz_fix", "old": muni, "new": fx})
        meta["muni"] = fx
        if dept and not depto:
            depto = dept
            notes.append({"code": "dept_infer", "dept": dept})
    if depto:
        fx, changed, _ = fuzzy_place(depto, "depto")
        if changed:
            notes.append({"code": "gaz_fix", "old": depto, "new": fx})
        meta["depto"] = fx
    if owner:
        owner = " ".join(fix_word(w) for w in re.sub(r"\s+", " ", owner).split(" "))
        if owner.lower().endswith(" de") and muni:
            owner += " " + meta.get("muni", muni)
        meta["owner"] = owner
    for pat in (r"Ing\.\s*Civil\s+([A-ZÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑáéíóúñ ]+?)(?=\s*,|\s+con\b)",
                r"Ingeniero\s+([A-ZÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑáéíóúñ ]+?)(?=\s*,|\s+con\b)",
                r"(?:Trabajo de Campo y oficina|Field and office work)\s*:\s*(?:Ing\.|Eng\.)\s*(.+?)(?=\s*(?:Escala|Scale|CICH|C\.I\.C\.H|$))",
                r"(?:por el|by)\s+(?:Ing\.|Eng\.)\s+(.+?)(?=,|\s+con\b|\s+registered)",
                r"(?:Top[oó]grafo|Surveyor)\s*:\s*(.+?)(?=[.,\n]|$)"):
        m = re.search(pat, t)
        if m:
            sv = re.sub(r"\s+", " ", m.group(1)).strip()
            tm = re.match(r"(Ing(?:eniero)?\.?(?:\s*Civil)?|Eng\.?|Top[oó]grafo|Surveyor)\s+", sv, re.I)
            if tm:
                pre = tm.group(0)
                meta["title"] = ("Ing. Civil" if re.search(r"civil", pre, re.I)
                                 else "Eng." if re.search(r"eng", pre, re.I) else "Ing.")
                sv = sv[tm.end():].strip()
            else:
                meta["title"] = "Ing. Civil" if re.search(r"Ing\.\s*Civil", t) else "Ing."
            if sv:
                meta["surveyor"] = sv
            break
    if re.search(r"C\.?\s*I\.?\s*C\.?\s*H\.?", t):
        meta["lic_body"] = "C.I.C.H."
    m = re.search(r"(?:n[uú]mero|number|No\.?|CICH|colegiaci[oó]n|registro|license)\s*[:#]?\s*(\d{3,6})", t, re.I)
    if m:
        meta["lic_no"] = m.group(1)
    m = re.search(r"([A-Za-z0-9]+_wgs84\.sid)", t)
    if m:
        meta["sheet"] = m.group(1)
    else:
        m = re.search(r"(\d{3,4})_w\s*g\s*s\s*84\s*\.\s*sid", t, re.I) or \
            re.search(r"(?:Hoja|Hojo|Sheet)\s*(?:Cartogr[aá]fica)?\s*(?:No\.?)?\s*[:#]?\s*(\d{3,4})", t, re.I)
        if m:
            meta["sheet"] = m.group(1) + "_wgs84.sid"
    m = re.search(r"(?:Escala|Scale)\s*1\s*:\s*(\d+)", t, re.I)
    if m:
        meta["scale"] = m.group(1)
    m = re.search(r"Total de Lotes\s*:\s*(\d+)|Total (?:of )?Lots?\s*:\s*(\d+)", t, re.I)
    if m:
        meta["total_lots"] = m.group(1) or m.group(2)
    equip = ""
    m = re.search(r"utilizando(?:\s+una|\s+un)?\s+(.+?)(?=[.\n])", t, re.I) or \
        re.search(r"using(?:\s+a|\s+an)?\s+(.+?)(?=[.\n])", t, re.I) or \
        re.search(r"(?:Equipo usado|Equipo usodo|Equipment used)\s*:\s*(.+?)(?=[.\n]|Hoja|Hojo|Sheet|$)", t, re.I)
    if m:
        equip = m.group(1).strip()
    else:
        m = re.search(r"GPS\s+([A-Za-z]+)\s+([A-Za-z0-9 ]+?)(?=\d/\d|Hoja|Hojo|Cartogr|$)", t)
        if m:
            brand = "Garmin" if fold(m.group(1)) in ("gormin", "garmin") else m.group(1)
            model = re.sub(r"\betrex\b", "eTrex", m.group(2).strip(), flags=re.I)
            equip = ("GPS %s %s" % (brand, model)).strip()
    if equip:
        equip = re.sub(r"\bestacion\b", "Estación", equip, flags=re.I)
        meta["equip"] = re.sub(r"\bestaci[oó]n\s+total\b", "Estación Total", equip, flags=re.I)
    m = re.search(r"se referencia por(?:\s+el|\s+la)?\s+(.+?)(?=[.,\n])", t, re.I) or \
        re.search(r"referenced by(?:\s+the)?\s+(.+?)(?=[.,\n])", t, re.I)
    if m:
        meta["reference"] = m.group(1).strip()
    dm = re.search(r"FECHA\s*:\s*(.+)", t, re.I) or re.search(r"DATE\s*:\s*(.+)", t, re.I)
    iso = parse_date_any(dm.group(1) if dm else t)
    if iso:
        meta["date"] = iso
    streets = []
    if re.search(r"camino de herradura", t, re.I):
        streets.append("Camino de Herradura")
    for w in ("Calle", "Carretera", "Avenida", "Quebrada", "Río"):
        for sm in re.finditer(r"\b%s\s+([A-ZÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑáéíóúñ ]{1,30})" % w, t):
            nm = nb_clean(sm.group(1))
            if nm:
                streets.append(w + " " + nm)
        if re.search(r"\b%s\b" % w, t, re.I) and not any(s.startswith(w) for s in streets):
            streets.append(w)
    if streets:
        meta["streets"] = streets
    cards = {}
    cmap = {"norte": "N", "north": "N", "sur": "S", "south": "S",
            "este": "E", "east": "E", "oeste": "W", "west": "W"}
    for cm in re.finditer(r"al\s+(Norte|Sur|Este|Oeste)\s+(?:con|colinda con|limita con)\s+(.+?)(?=[,;.\n]|\s+y\s+al\b|$)", t, re.I):
        nm = nb_clean(cm.group(2))
        if nm:
            cards[cmap[fold(cm.group(1))]] = nm
    for cm in re.finditer(r"(?:on|to)\s+the\s+(North|South|East|West)\s*(?:by|with|adjoins|bounded by)?\s+(.+?)(?=[,;.\n]|\s+and\s+|$)", t, re.I):
        nm = nb_clean(cm.group(2))
        if nm:
            cards[cmap[fold(cm.group(1))]] = nm
    if cards:
        meta["_cardinals"] = cards
    return meta, notes

# ============================ DISTANCE HELPERS ==============================
PAREN_DIST_RE = re.compile(r"\(\s*(\d+(?:[.,]\d+)?)\s*(metros?|meters?|mts?\.?|m|pies?|feet|ft\.?|varas?|vrs?\.?)\s*\)", re.I)
NARR_DIST_RE = re.compile(
    r"(?:distancia(?:\s+es)?\s+de|distance\s+is|a\s+distance\s+of|distancia\s+de)\s+(.+?)\s*"
    r"(?:\(\s*[\d.,]+\s*\w*\s*\)\s*)?(metros?|meters?|mts?\.?|m\b|pies?|feet|foot|ft\.?|varas?|vrs?\.?)", re.I)
UNIT_AFTER_RE = re.compile(r"^\s*\(?\s*(metros?|meters?|mts?\.?|m\b|pies?|feet|foot|ft\.?|varas?|vrs?\.?|cadenas?|chains?|ch\.?)", re.I)
NB_RE = re.compile(r"(?:colinda con|adjoins|bounded by|along)\s+(?:la propiedad de\s+|the property of\s+|el\s+|la\s+|los\s+|las\s+|the\s+)?(.+?)(?=[.;\n]|\s+y\s+del\b|\s+and\s+from\b|$)", re.I)

def _dist_from_match(valstr, unit, vara):
    try:
        v = parse_num(valstr)
    except Exception:
        v = words_to_number(valstr)
    if v is None or v <= 0:
        return None
    u = unit or ""
    return len_to_m(v, u, vara), u

def _nums_in_region(region, vara):
    out = []
    for m in NUM_RE.finditer(region):
        try:
            v = parse_num(m.group(0))
        except Exception:
            continue
        um = UNIT_AFTER_RE.match(region[m.end():m.end() + 12])
        unit = um.group(1) if um else ""
        val = len_to_m(v, unit, vara) if unit else v
        score = (2 if unit else 0) + (1 if ("." in m.group(0) or "," in m.group(0)) else 0)
        score += 0.5 if 0.3 < val < 5000 else -1.0
        out.append({"val": val, "unit": unit, "score": score,
                    "start": m.start(), "end": m.end(), "raw": m.group(0)})
    return out

# ============================ TRAVERSE TABLE ================================
def parse_traverse(text, opts=None):
    opts = opts or {}
    vara = opts.get("vara", VARA_DEFAULT); assume = opts.get("assume_unit", "m")
    t = normalize_text(text)
    bs = find_bearings(t)
    if not bs:
        return [], {"skipped": [], "renumbered": False, "notes": []}
    labs = [l for l in find_labels(t)
            if not any(b["start"] < l["end"] and l["start"] < b["end"] for b in bs)]
    before_ct = after_ct = 0
    for b in bs:
        if NUM_RE.search(t[max(0, b["start"] - 30):b["start"]]):
            before_ct += 1
        if NUM_RE.search(t[b["end"]:b["end"] + 30]):
            after_ct += 1
    order = "after" if after_ct > before_ct * 1.4 else "before"
    sides = []; skipped = []; notes = []; prev_end = 0
    for i, b in enumerate(bs):
        nxt = bs[i + 1]["start"] if i + 1 < len(bs) else len(t)
        lab = None
        for l in labs:
            if prev_end <= l["start"] and l["end"] <= b["start"]:
                lab = l
        pre = t[(lab["end"] if lab else prev_end):b["start"]]
        next_lab = None
        for l in labs:
            if b["end"] <= l["start"] < nxt:
                next_lab = l; break
        suf = t[b["end"]:(next_lab["start"] if next_lab else nxt)]
        dist = None; unit = ""; dist_end = None
        pm = PAREN_DIST_RE.search(suf) or NARR_DIST_RE.search(suf)
        if pm:
            r = _dist_from_match(pm.group(1), pm.group(2), vara)
            if r:
                dist, unit = r; dist_end = pm.end()
                if pm.re is NARR_DIST_RE and not NUM_RE.search(pm.group(1)):
                    notes.append({"code": "words_num"})
        if dist is None:
            cpre = _nums_in_region(pre, vara); csuf = _nums_in_region(suf, vara)
            pick = None; src = None
            if order == "before":
                if cpre:
                    pick = max(cpre, key=lambda c: c["score"]); src = "pre"
                elif csuf:
                    pick = max(csuf[:2], key=lambda c: c["score"]); src = "suf"
            else:
                if csuf:
                    pick = max(csuf[:2], key=lambda c: c["score"]); src = "suf"
                elif cpre:
                    pick = max(cpre, key=lambda c: c["score"]); src = "pre"
            if pick:
                dist = pick["val"]; unit = pick["unit"]
                if src == "suf":
                    dist_end = pick["end"]
                if not unit and assume != "m":
                    dist = len_to_m(dist, assume, vara)
                    notes.append({"code": "units_conv", "unit": assume})
        if dist is None or dist <= 0:
            skipped.append(b["raw"]); prev_end = b["end"]; continue
        if unit and fold(unit).rstrip(".") not in ("m", "metro", "metros", "mts", "mt", "meter", "meters"):
            notes.append({"code": "units_conv", "unit": unit})
        tail = suf[dist_end:] if dist_end is not None else suf
        nb = ""
        nm = NB_RE.search(tail)
        if nm:
            nb = nb_clean(nm.group(1))
        if not nb:
            sm = STOP_RE.search(tail)
            nb = clean_name(tail[:sm.start()] if sm else tail)
        if not nb and lab:
            nb = clean_name(re.sub(NUM_RE, " ", pre))
        a, bb = (lab["a"], lab["b"]) if lab else (len(sides) + 1, len(sides) + 2)
        sides.append({"a": a, "b": bb, "az": b["az"], "dist": dist, "nb": nb, "conf": b["conf"]})
        prev_end = b["end"]
    ded = []
    for s in sides:
        if ded and abs(ded[-1]["az"] - s["az"]) < 1e-6 and abs(ded[-1]["dist"] - s["dist"]) < 1e-6:
            notes.append({"code": "dup_removed"}); continue
        ded.append(s)
    sides, ren = repair_chain(ded)
    if any(x["style"] == "gons" for x in bs):
        notes.append({"code": "gons"})
    return sides, {"skipped": skipped, "renumbered": ren, "notes": notes}

# ============================ NARRATIVE =====================================
CURVE_RE = re.compile(
    r"(?:curva|curve)\s*(?:hacia|a|to)?\s*(?:la\s+)?(?P<dir>derecha|right|izquierda|left)?"
    r".{0,60}?(?:radio|radius)\s*(?:de|of)?\s*(?P<r>[\d.,]+)\s*(?P<ru>mts?|m|feet|ft|pies|varas?)?"
    r".{0,80}?(?:(?:longitud\s+de\s+arco|arco|desarrollo|arc\s+length|arc)\s*(?:de|of)?\s*(?P<arc>[\d.,]+)"
    r"|(?:[aá]ngulo\s+(?:central|delta)|central\s+angle|delta)\s*(?:de|of)?\s*(?P<delta>[\d.,]+)"
    r"|(?:cuerda|chord)\s*(?:de|of)?\s*(?P<chord>[\d.,]+))", re.I | re.S)

def parse_curve(part, tangent_az, opts):
    m = CURVE_RE.search(part)
    if not m or tangent_az is None:
        return None
    vara = opts.get("vara", VARA_DEFAULT)
    try:
        R = parse_num(m.group("r"))
    except Exception:
        return None
    ru = m.group("ru") or "m"
    R = len_to_m(R, ru, vara)
    if R <= 0:
        return None
    delta = None
    try:
        if m.group("arc"):
            delta = len_to_m(parse_num(m.group("arc")), ru, vara) / R
        elif m.group("delta"):
            delta = math.radians(parse_num(m.group("delta")))
        elif m.group("chord"):
            C = len_to_m(parse_num(m.group("chord")), ru, vara)
            if 0 < C <= 2 * R:
                delta = 2 * math.asin(C / (2 * R))
    except Exception:
        return None
    if not delta or delta <= 0 or delta > math.pi * 1.5:
        return None
    dirtxt = fold(m.group("dir") or "")
    if not dirtxt:
        head = fold(part[:m.start("r")])
        dirtxt = ("left" if ("izquierda" in head or "left" in head) else "right")
    dirn = -1 if dirtxt in ("izquierda", "left") else 1
    n = max(1, int(math.ceil(math.degrees(delta) / 5.0)))
    step = delta / n
    sides = []
    for k in range(n):
        sides.append({"a": 0, "b": 0, "nb": "", "curve": True, "conf": 0.8,
                      "az": (tangent_az + dirn * (math.degrees(step) / 2 + k * math.degrees(step))) % 360,
                      "dist": 2 * R * math.sin(step / 2)})
    return {"sides": sides, "end_az": (tangent_az + dirn * math.degrees(delta)) % 360, "n": n}

def parse_narrative(text, opts=None):
    opts = opts or {}
    vara = opts.get("vara", VARA_DEFAULT); assume = opts.get("assume_unit", "m")
    t = normalize_text(text)
    parts = re.split(r"(?=(?:Del|From|De)\s+(?:el\s+)?(?:punto|point)|\bThence\b|\bCurva\b|\bCurve\b|\bA\s+continuaci[oó]n\b)", t, flags=re.I)
    sides = []; notes = []; skipped = []; tangent = None; close_flag = False
    for part in parts:
        if not part.strip():
            continue
        if re.match(r"\s*(Curva|Curve)", part, re.I):
            cv = parse_curve(part, tangent, opts)
            if cv:
                sides += cv["sides"]; tangent = cv["end_az"]
                notes.append({"code": "curve_approx", "n": cv["n"]})
            else:
                notes.append({"code": "curve_skip"})
            continue
        bs = find_bearings(part)
        if not bs:
            if re.search(r"punto de (inicio|partida)|point of beginning|\bPOB\b|lugar de inicio", part, re.I):
                close_flag = True
            continue
        b = bs[0]; seg = part[b["end"]:]
        dist = None; unit = ""
        pm = NARR_DIST_RE.search(seg) or PAREN_DIST_RE.search(seg)
        if pm:
            r = _dist_from_match(pm.group(1), pm.group(2), vara)
            if r:
                dist, unit = r
                if pm.re is NARR_DIST_RE and not NUM_RE.search(pm.group(1)):
                    notes.append({"code": "words_num"})
        if dist is None:
            cands = _nums_in_region(seg[:80], vara)
            if cands:
                pick = max(cands[:2], key=lambda c: c["score"])
                dist = pick["val"]; unit = pick["unit"]
                if not unit and assume != "m":
                    dist = len_to_m(dist, assume, vara)
        if dist is None or dist <= 0:
            skipped.append(b["raw"]); continue
        if unit and fold(unit).rstrip(".") not in ("m", "metro", "metros", "mts", "mt", "meter", "meters"):
            notes.append({"code": "units_conv", "unit": unit})
        nb = ""
        nm = NB_RE.search(seg)
        if nm:
            nb = nb_clean(nm.group(1))
        lab = None
        lm = LABEL_RE.search(part[:b["start"]])
        if lm:
            lab = (_lab_int(lm.group("a")), _lab_int(lm.group("b")))
        a, bb = lab if lab and lab[0] else (len(sides) + 1, len(sides) + 2)
        sides.append({"a": a, "b": bb, "az": b["az"], "dist": dist, "nb": nb, "conf": b["conf"]})
        tangent = b["az"]
    if not sides:
        return parse_traverse(text, opts)
    sides, ren = repair_chain(sides)
    return sides, {"skipped": skipped, "renumbered": ren, "notes": notes, "close_flag": close_flag}

# ============================ COORDINATES ===================================
def parse_coords(text, order="auto", opts=None):
    opts = opts or {}
    n0 = opts.get("n0", 1000.0); e0 = opts.get("e0", 1000.0)
    lines = [l for l in normalize_text(text).splitlines() if l.strip()]
    header = " ".join(lines[:2]).lower()
    if order == "auto":
        order = "en" if re.search(r"\b(x|este|east|e)\b.*\b(y|norte|north|n)\b", header) else "ne"
    pts = []; notes = []
    for line in lines:
        ls = line.lstrip()
        lm = LABEL_RE.match(ls)
        if lm:
            ls = ls[lm.end():]
        nums = SNUM_RE.findall(ls)
        if len(nums) < 2:
            continue
        try:
            vals = [parse_num(x) for x in nums]
        except Exception:
            continue
        vals = vals[1:3] if (len(vals) >= 3 and vals[0] == int(vals[0]) and 0 < vals[0] < 100000) else vals[:2]
        pts.append((vals[0], vals[1]))
    if len(pts) < 3:
        return [], {"notes": notes}
    c0 = [p[0] for p in pts]; c1 = [p[1] for p in pts]
    med0 = sorted(c0)[len(c0) // 2]; med1 = sorted(c1)[len(c1) // 2]
    meta = {}
    latlon = all(abs(a) <= 180 and abs(b) <= 180 for a, b in pts) and (12 <= med0 <= 18 or 12 <= med1 <= 18)
    if latlon:
        if 12 <= med0 <= 18 and -90 <= med1 <= -83:
            lats, lons = c0, c1
        elif 12 <= med1 <= 18 and -90 <= med0 <= -83:
            lats, lons = c1, c0
        else:
            lats, lons = c0, c1
        lat0 = sum(lats) / len(lats); lon0 = sum(lons) / len(lons)
        k = 111320.0; ke = k * math.cos(math.radians(lat0))
        pts = [((la - lat0) * k + n0, (lo - lon0) * ke + e0) for la, lo in zip(lats, lons)]
        meta["lat0"] = "%.8f" % lat0; meta["lon0"] = "%.8f" % lon0
        notes.append({"code": "latlon_proj"}); order = "ne"
    elif order in ("auto", "ne") and 1e5 < med0 < 9e5 and 1e6 < med1 < 1e7:
        order = "en"; notes.append({"code": "utm_detect"})
    if order == "en":
        pts = [(b, a) for a, b in pts]
    ded = []
    for p in pts:
        if ded and abs(ded[-1][0] - p[0]) < 1e-9 and abs(ded[-1][1] - p[1]) < 1e-9:
            continue
        ded.append(p)
    pts = ded
    if len(pts) < 3:
        return [], {"notes": notes}
    sides = []
    for i in range(len(pts)):
        n1, e1 = pts[i]; n2, e2 = pts[(i + 1) % len(pts)]
        d = math.hypot(n2 - n1, e2 - e1)
        if d <= 1e-9:
            continue
        sides.append({"a": i + 1, "b": (i + 2) if i < len(pts) - 1 else 1,
                      "az": math.degrees(math.atan2(e2 - e1, n2 - n1)) % 360,
                      "dist": round(d, 4), "nb": "", "conf": 0.95})
    return sides, {"notes": notes, "meta": meta}

# ============================ AZIMUTH =======================================
def parse_azimuth(text, opts=None):
    opts = opts or {}
    angle = opts.get("angle_unit", "deg")
    t = normalize_text(text)
    lines = t.splitlines()
    first = lines[0].lower() if lines else ""
    az_first = bool(re.search(r"(azimut|azimuth|rumbo|bearing).*(dist)", first))
    gon_doc = bool(GON_WORD_RE.search(first))
    sides = []; notes = []
    for line in lines:
        lab = LABEL_RE.search(line)
        rest = line[lab.end():] if lab else line
        nums = list(SNUM_RE.finditer(rest))
        if len(nums) < 2:
            continue
        try:
            v0 = parse_num(nums[0].group(0)); v1 = parse_num(nums[1].group(0))
        except Exception:
            continue
        if az_first:
            az, dist = v0, v1
        else:
            dist, az = v0, v1
            if dist <= 360 and az > 360:
                dist, az = az, dist
        if angle == "gons" or gon_doc or GON_WORD_RE.search(rest):
            az *= 0.9; notes.append({"code": "gons"})
        az = az % 360
        if dist <= 0:
            continue
        a = (_lab_int(lab.group("a")) or 0) if lab else 0
        bb = (_lab_int(lab.group("b")) or 0) if lab else 0
        sides.append({"a": a, "b": bb, "az": az, "dist": dist,
                      "nb": nb_clean(rest[nums[1].end():]), "conf": 0.9})
    sides, _ = repair_chain(sides)
    return sides, {"notes": notes}

# ============================ JSON / GEOJSON ================================
_B_KEYS = ("az", "azimuth", "azimut", "bearing", "rumbo", "angle", "direction")
_D_KEYS = ("dist", "distance", "distancia", "length", "longitud", "len", "l")
_NB_KEYS = ("nb", "colindante", "adjoining", "neighbor", "owner", "adj")

def _find_side_list(obj):
    if isinstance(obj, dict):
        for k in ("sides", "courses", "legs", "traverse", "lines", "poligonal", "lados"):
            if k in obj and isinstance(obj[k], list):
                return obj[k], obj
        for v in obj.values():
            r = _find_side_list(v)
            if r:
                return r
    elif isinstance(obj, list):
        if obj and isinstance(obj[0], dict) and any(k in obj[0] for k in _B_KEYS):
            return obj, {}
        for v in obj:
            r = _find_side_list(v)
            if r:
                return r
    return None

def _find_point_list(obj):
    if isinstance(obj, dict):
        for k in ("vertices", "points", "coords", "coordinates", "puntos", "vertice"):
            if k in obj and isinstance(obj[k], list):
                return obj[k]
        for v in obj.values():
            r = _find_point_list(v)
            if r:
                return r
    elif isinstance(obj, list):
        if obj and isinstance(obj[0], (list, tuple)) and len(obj[0]) >= 2:
            return obj
        if obj and isinstance(obj[0], dict) and any(k in obj[0] for k in ("n", "e", "x", "y", "north", "east", "lat", "lon")):
            return obj
    return None

def parse_json_flex(text, opts=None):
    opts = opts or {}
    data = json.loads(normalize_text(text))
    notes = []
    if isinstance(data, dict) and data.get("type") in ("FeatureCollection", "Feature", "Polygon"):
        coords = None
        if data.get("type") == "Polygon":
            coords = data["coordinates"][0]
        elif data.get("type") == "Feature":
            g = data.get("geometry", {})
            if g.get("type") == "Polygon":
                coords = g["coordinates"][0]
        else:
            for f in data.get("features", []):
                g = f.get("geometry", {})
                if g.get("type") == "Polygon":
                    coords = g["coordinates"][0]; break
        if coords:
            sides, rep = parse_coords("\n".join("%f %f" % (c[1], c[0]) for c in coords), "ne", opts)
            return sides, rep.get("meta", {}), rep.get("notes", []) + [{"code": "geojson"}]
    sl = _find_side_list(data)
    if sl:
        arr, parent = sl; sides = []
        for s in arr:
            if not isinstance(s, dict):
                continue
            bk = next((k for k in _B_KEYS if k in s), None)
            dk = next((k for k in _D_KEYS if k in s), None)
            if bk is None or dk is None:
                continue
            try:
                az = parse_bearing_str(str(s[bk]), opts.get("angle_unit", "deg")) if isinstance(s[bk], str) else float(s[bk]) % 360
                dist = parse_num(str(s[dk])) if isinstance(s[dk], str) else float(s[dk])
            except Exception:
                continue
            nb = ""
            for k in _NB_KEYS:
                if k in s:
                    nb = str(s[k]); break
            side = {"a": int(s.get("a", s.get("from", 0)) or 0),
                    "b": int(s.get("b", s.get("to", 0)) or 0),
                    "az": az, "dist": dist, "nb": nb, "conf": 0.95}
            for k in ("curve", "closing"):
                if s.get(k):
                    side[k] = True
            sides.append(side)
        sides, _ = repair_chain(sides)
        meta = {}
        if isinstance(parent, dict):
            meta = parent.get("meta", parent.get("metadata", parent.get("properties", {}))) or {}
        return sides, meta, notes
    pl = _find_point_list(data)
    if pl:
        lines = []
        for p in pl:
            if isinstance(p, dict):
                n = p.get("n", p.get("north", p.get("y", p.get("lat"))))
                e = p.get("e", p.get("east", p.get("x", p.get("lon"))))
                if n is not None and e is not None:
                    lines.append("%s %s" % (n, e))
            elif isinstance(p, (list, tuple)) and len(p) >= 2:
                lines.append("%s %s" % (p[0], p[1]))
        sides, rep = parse_coords("\n".join(lines), "auto", opts)
        return sides, rep.get("meta", {}), rep.get("notes", [])
    raise ValueError("JSON without recognizable survey data")

# ============================ DETECTION / BLOCKS ============================
def detect_kind(text):
    t = normalize_text(text).strip()
    if t[:1] in ("{", "["):
        try:
            json.loads(t); return "json", 0.98
        except Exception:
            pass
    bs = find_bearings(t)
    narr = re.search(r"colinda con|adjoins|thence|distancia es de|distance is|Del punto|From point|punto de inicio|point of beginning", t, re.I)
    if len(bs) >= 2:
        return ("narrative" if narr else "table"), 0.9
    lines = [l for l in t.splitlines() if len(NUM_RE.findall(l)) >= 2]
    if len(lines) >= 3:
        flat = []
        for l in lines:
            for x in NUM_RE.findall(l):
                try:
                    flat.append(parse_num(x))
                except Exception:
                    pass
        if flat and all(abs(v) <= 180 for v in flat) and any(12 <= v <= 18 for v in flat):
            return "coords_ne", 0.8
        if any(abs(v) > 360 or v < 0 for v in flat):
            return "coords_ne", 0.85
        if re.search(r"azimut|azimuth|\baz\b", t, re.I):
            return "azimuth", 0.85
        if sum(1 for l in lines if LABEL_RE.search(l)) >= len(lines) * 0.6:
            return "azimuth", 0.75
        return "coords_ne", 0.6
    if GON_RE.search(t):
        return "azimuth", 0.7
    return ("table", 0.5) if len(bs) == 1 else ("unknown", 0.0)

def split_blocks(text):
    t = normalize_text(text)
    heads = list(re.finditer(r"(?im)^\s*(?:Lote|Lot|Parcela|Parcel)\s*#?\s*(\d{1,4})[^\n]*", t))
    if len(heads) >= 2:
        segs = []
        for i, h in enumerate(heads):
            seg = t[h.start():(heads[i + 1].start() if i + 1 < len(heads) else len(t))]
            if len(find_bearings(seg)) >= 2:
                segs.append((h.group(0).strip()[:40], seg))
        if len(segs) >= 2:
            return segs
    labs = find_labels(t); cuts = [0]; count = 0
    for l in labs:
        if l["a"] == 1 and l["b"] == 2 and count >= 3:
            cuts.append(l["start"])
        count += 1
    if len(cuts) > 1:
        segs = []
        for i in range(len(cuts)):
            seg = t[cuts[i]:(cuts[i + 1] if i + 1 < len(cuts) else len(t))]
            if len(find_bearings(seg)) >= 3:
                segs.append(("Block %d" % (len(segs) + 1), seg))
        if len(segs) >= 2:
            return segs
    return [("1", t)]

# ============================ GEOMETRY ======================================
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
    area2 = 0.0
    for i in range(len(sides)):
        n1, e1 = verts[i]; n2, e2 = verts[i + 1]
        area2 += e1 * n2 - e2 * n1
    return {"verts": verts, "dn": dns, "de": des, "per": per, "cn": cn, "ce": ce,
            "err": err, "prec": prec, "area": abs(area2) / 2.0, "signed_area": area2 / 2.0}

def bowditch_adjust(sides, comp):
    per = comp["per"]
    if per <= 0 or comp["err"] < 1e-9:
        return [dict(s) for s in sides]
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
            if j == i + 1 or (i == 0 and j == n - 1):
                continue
            c, d = verts[j], verts[j + 1]
            if _orient(a, b, c) * _orient(a, b, d) < 0 and _orient(c, d, a) * _orient(c, d, b) < 0:
                cnt += 1
    return cnt

def infer_closing_side(sides, comp):
    if not sides or comp["err"] < 0.01:
        return None
    last = comp["verts"][-1]; first = comp["verts"][0]
    dn = first[0] - last[0]; de = first[1] - last[1]
    d = math.hypot(dn, de)
    if d < 0.01:
        return None
    return {"a": len(sides) + 1, "b": 1, "az": math.degrees(math.atan2(de, dn)) % 360,
            "dist": round(d, 4), "nb": "", "conf": 0.7, "closing": True}

def smart_repair(sides, n0=1000.0, e0=1000.0, tol=5000, max_rounds=4):
    cur = [dict(s) for s in sides]
    comp = compute_geometry(cur, n0, e0)
    if comp["err"] < 1e-6 or comp["per"] <= 0 or len(cur) < 3:
        return [], cur
    cur_err = comp["err"]; suggestions = []
    def err_of(trial):
        return compute_geometry(trial, n0, e0)["err"]
    for _ in range(max_rounds):
        best = None; n = len(cur)
        for i in range(n):
            s = cur[i]
            trials = [("ns", dict(s, az=(180.0 - s["az"]) % 360)),
                      ("ew", dict(s, az=(360.0 - s["az"]) % 360)),
                      ("rev", dict(s, az=(s["az"] + 180.0) % 360)),
                      ("d10", dict(s, dist=s["dist"] * 10)),
                      ("dd10", dict(s, dist=s["dist"] / 10))]
            ds = ("%.4f" % s["dist"]).rstrip("0").rstrip(".")
            for pos in range(len(ds)):
                if ds[pos].isdigit():
                    for a, b in (("0", "8"), ("1", "7"), ("5", "6"), ("3", "8")):
                        if ds[pos] in (a, b):
                            other = b if ds[pos] == a else a
                            try:
                                trials.append(("digit", dict(s, dist=float(ds[:pos] + other + ds[pos + 1:]))))
                            except Exception:
                                pass
            for kind, ns in trials:
                if ns["dist"] <= 0:
                    continue
                trial = cur[:i] + [ns] + cur[i + 1:]
                e = err_of(trial)
                if e < cur_err * 0.6 and (best is None or e < best[0]):
                    best = (e, i, kind, s, ns, trial)
            if i + 1 < n:
                trial = cur[:]
                trial[i] = dict(s, dist=cur[i + 1]["dist"])
                trial[i + 1] = dict(cur[i + 1], dist=s["dist"])
                e = err_of(trial)
                if e < cur_err * 0.6 and (best is None or e < best[0]):
                    best = (e, i, "swap", s, trial[i], trial)
        if best is None:
            break
        e, i, kind, old, new, trial = best
        if self_intersections(compute_geometry(trial, n0, e0)["verts"]) > 0:
            break
        suggestions.append({"i": i, "kind": kind, "old": old, "new": new, "before": cur_err, "after": e})
        cur = trial; cur_err = e
        if cur_err <= comp["per"] / max(tol, 1):
            break
    return suggestions, cur

# ============================ PARSE DISPATCH ================================
def parse_one(text, mode="auto", opts=None):
    opts = opts or {}
    kind, conf = detect_kind(text) if mode == "auto" else (mode, 0.9)
    notes = []; warnings = []; meta = {}
    if kind == "json":
        sides, meta, notes = parse_json_flex(text, opts)
    elif kind in ("table", "narrative"):
        sides, rep = (parse_narrative(text, opts) if kind == "narrative" else parse_traverse(text, opts))
        notes += rep.get("notes", [])
        if rep.get("skipped"):
            warnings.append({"code": "skipped", "n": len(rep["skipped"])})
        if rep.get("renumbered"):
            warnings.append({"code": "renumbered"})
        meta, mnotes = extract_meta(text)
        notes += mnotes
        if rep.get("close_flag") and sides:
            cs = infer_closing_side(sides, compute_geometry(sides, opts.get("n0", 1000.0), opts.get("e0", 1000.0)))
            if cs:
                sides.append(cs); sides, _ = repair_chain(sides)
                notes.append({"code": "closing_added"})
    elif kind in ("coords_ne", "coords_en"):
        sides, rep = parse_coords(text, "ne" if kind == "coords_ne" else "en", opts)
        notes += rep.get("notes", []); meta = rep.get("meta", {})
        m2, mn = extract_meta(text)
        for k, v in m2.items():
            if v and not meta.get(k):
                meta[k] = v
        notes += mn
    elif kind == "azimuth":
        sides, rep = parse_azimuth(text, opts)
        notes += rep.get("notes", [])
        meta, mn = extract_meta(text); notes += mn
    else:
        sides = []
    cards = meta.pop("_cardinals", {})
    if cards and sides:
        comp = compute_geometry(sides, opts.get("n0", 1000.0), opts.get("e0", 1000.0))
        sign = 1 if comp["signed_area"] > 0 else -1
        for s in sides:
            if not s.get("nb"):
                o = (s["az"] + 90 * sign) % 360
                c = "N" if (o >= 315 or o < 45) else "E" if o < 135 else "S" if o < 225 else "W"
                if c in cards:
                    s["nb"] = cards[c]; notes.append({"code": "cardinal_assign", "card": c})
    return {"kind": kind, "sides": sides, "meta": meta, "notes": notes,
            "warnings": warnings, "conf": conf}

def parse_input(text, mode="auto", opts=None):
    opts = opts or {}
    blocks = split_blocks(text)
    def score(seg):
        nb = len(find_bearings(seg))
        return nb * 10 if nb else len([l for l in seg.splitlines() if len(NUM_RE.findall(l)) >= 2])
    idx = max(range(len(blocks)), key=lambda i: score(blocks[i][1])) if blocks else 0
    try:
        best = parse_one(blocks[idx][1], mode, opts)
    except Exception:
        best = {"kind": "unknown", "sides": [], "meta": {}, "notes": [], "warnings": [], "conf": 0.0}
    if not best["sides"]:
        for i, (ti, seg) in enumerate(blocks):
            if i == idx:
                continue
            try:
                r = parse_one(seg, mode, opts)
            except Exception:
                continue
            if r["sides"]:
                best, idx = r, i; break
    if not best["sides"]:
        return {"kind": "unknown", "sides": [], "meta": {}, "warnings": [{"code": "none"}],
                "notes": [], "blocks": blocks, "chosen": 0, "conf": 0.0}
    if len(blocks) > 1:
        best["notes"].append({"code": "block_split", "n": len(blocks)})
        try:
            fm, _ = extract_meta(text)
        except Exception:
            fm = {}
        skip = {"lot_num", "lot_name", "area_m2", "area_v2", "_cardinals", "_vara"}
        for k, v in fm.items():
            if k not in skip and v and not best["meta"].get(k):
                best["meta"][k] = v
    best["meta"].pop("_cardinals", None)
    best["blocks"] = blocks; best["chosen"] = idx
    return best

# ============================ NUMBER WORDS OUT ==============================
_ES_U = ["cero", "uno", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho",
    "nueve", "diez", "once", "doce", "trece", "catorce", "quince", "dieciséis",
    "diecisiete", "dieciocho", "diecinueve", "veinte", "veintiuno", "veintidós",
    "veintitrés", "veinticuatro", "veinticinco", "veintiséis", "veintisiete",
    "veintiocho", "veintinueve"]
_ES_T = ["", "", "", "treinta", "cuarenta", "cincuenta", "sesenta", "setenta", "ochenta", "noventa"]
_ES_C = ["", "ciento", "doscientos", "trescientos", "cuatrocientos", "quinientos",
    "seiscientos", "setecientos", "ochocientos", "novecientos"]
_EN_U = ["zero", "one", "two", "three", "four", "five", "six", "seven", "eight",
    "nine", "ten", "eleven", "twelve", "thirteen", "fourteen", "fifteen", "sixteen",
    "seventeen", "eighteen", "nineteen"]
_EN_T = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"]

def _es_int(n, apoc=False):
    if n < 0:
        return "menos " + _es_int(-n, apoc)
    if n == 0:
        w = "cero"
    elif n < 30:
        w = _ES_U[n]
    elif n < 100:
        t, u = divmod(n, 10); w = _ES_T[t] + (" y " + _ES_U[u] if u else "")
    elif n == 100:
        return "cien"
    elif n < 1000:
        c, r = divmod(n, 100); w = _ES_C[c] + (" " + _es_int(r, apoc) if r else "")
    elif n < 1000000:
        th, r = divmod(n, 1000)
        w = ("mil" if th == 1 else _es_int(th) + " mil") + (" " + _es_int(r, apoc) if r else "")
    else:
        mi, r = divmod(n, 1000000)
        w = ("un millón" if mi == 1 else _es_int(mi) + " millones") + (" " + _es_int(r, apoc) if r else "")
    if apoc:
        if w.endswith("veintiuno"):
            w = w[:-9] + "veintiún"
        elif w.endswith(" uno"):
            w = w[:-4] + " un"
        elif w == "uno":
            w = "un"
    return w

def _en_int(n):
    if n < 0:
        return "minus " + _en_int(-n)
    if n < 20:
        return _EN_U[n]
    if n < 100:
        t, u = divmod(n, 10); return _EN_T[t] + ("-" + _EN_U[u] if u else "")
    if n < 1000:
        c, r = divmod(n, 100); return _EN_U[c] + " hundred" + (" " + _en_int(r) if r else "")
    if n < 1000000:
        th, r = divmod(n, 1000); return _en_int(th) + " thousand" + (" " + _en_int(r) if r else "")
    mi, r = divmod(n, 1000000)
    return _en_int(mi) + " million" + (" " + _en_int(r) if r else "")

def words_number(value_str, lang, apocope_final=True):
    ip, _, dp = str(value_str).strip().partition(".")
    try:
        iv = int(ip or "0")
    except ValueError:
        return str(value_str)
    if lang == "es":
        iw = _es_int(iv, apocope_final and not dp)
        if dp:
            dw = " ".join(_ES_U[int(c)] for c in dp) if dp.startswith("0") else _es_int(int(dp), apocope_final)
            return iw + " punto " + dw
        return iw
    iw = _en_int(iv)
    if dp:
        dw = " ".join(_EN_U[int(c)] for c in dp) if dp.startswith("0") else _en_int(int(dp))
        return iw + " point " + dw
    return iw

# ============================ DOCUMENT GENERATION ===========================
EQUIP_TRANSLATE = {"estación gps diferencial": "Differential GPS Station",
    "differential gps station": "Estación GPS Diferencial",
    "estación total": "Total Station", "total station": "Estación Total"}
STREET_EN = {"calle": "Street", "camino de herradura": "Bridle Path", "carretera": "Highway",
    "avenida": "Avenue", "quebrada": "Creek", "río": "River", "rio": "River", "cerro": "Hill"}
MONTH_NAMES_ES = ["", "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio",
    "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
MONTH_NAMES_EN = ["", "January", "February", "March", "April", "May", "June", "July",
    "August", "September", "October", "November", "December"]

def date_display(iso, lang):
    try:
        y, m, d = (int(x) for x in iso.split("-"))
        return "%d de %s %d" % (d, MONTH_NAMES_ES[m], y) if lang == "es" else "%s %d, %d" % (MONTH_NAMES_EN[m], d, y)
    except Exception:
        return iso or ""

def classify_nb(name):
    low = fold(name)
    if low.startswith(("lote", "lot")):
        return "lote"
    if low.startswith(("camino", "carretera", "sendero", "acceso")):
        return "camino"
    if low.startswith(("calle", "avenida", "vereda", "autopista")):
        return "calle"
    if low.startswith("quebrada"):
        return "quebrada"
    if low.startswith(("rio", "river")):
        return "rio"
    if low.startswith("cerro"):
        return "cerro"
    if "predio" in low or "parcela" in low:
        return "predio"
    return "person"

def nb_phrase(name, lang):
    k = classify_nb(name)
    if lang == "es":
        return ("la propiedad de " + name) if k == "person" else (("la " if k in ("calle", "quebrada") else "el ") + name)
    return ("the property of " + name) if k == "person" else ("the " + STREET_EN.get(fold(name), name))

def join_and(items, lang):
    items = [i for i in items if i]
    if not items:
        return ""
    if len(items) == 1:
        return items[0]
    return ", ".join(items[:-1]) + (" y " if lang == "es" else " and ") + items[-1]

def street_phrase(names, lang):
    parts = []
    for n in sorted(names):
        if lang == "es":
            parts.append(("una " if classify_nb(n) in ("calle", "quebrada") else "un ") + n)
        else:
            parts.append("a " + STREET_EN.get(fold(n), n))
    return join_and(parts, lang)

def unique_neighbors(sides):
    seen, out = set(), []
    for s in sides:
        nb = s.get("nb", "").strip()
        if nb and fold(nb) not in seen:
            seen.add(fold(nb)); out.append(nb)
    return out

def effective_areas(meta, comp, vara_len):
    def fv(k):
        try:
            return float(str(meta.get(k, "")).replace(",", "."))
        except (ValueError, TypeError):
            return None
    m2 = fv("area_m2"); v2 = fv("area_v2")
    if m2 is None:
        m2 = comp["area"] if comp else 0.0
    if v2 is None:
        v2 = m2 / (vara_len ** 2)
    return m2, v2

def _g(meta, key, default="________"):
    v = str(meta.get(key, "") or "").strip()
    return v if v else default

def gen_narrative(meta, sides, comp, lang, dec, vara_len):
    m2, v2 = effective_areas(meta, comp, vara_len)
    m2s, v2s = "%.2f" % m2, "%.2f" % v2
    lot = (_g(meta, "lot_num", "?") + " " + _g(meta, "lot_name", "")).strip()
    equip = _g(meta, "equip")
    if equip != "________":
        equip = EQUIP_TRANSLATE.get(fold(equip), equip)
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
            if i == len(sides) - 1:
                txt = "Y finalmente, " + txt[0].lower() + txt[1:]
            if s.get("nb"):
                txt += " Este tramo colinda con %s." % nb_phrase(s["nb"], "es")
            if s.get("curve"):
                txt += " (tramo de curva aproximado por cuerdas)."
            sent.append(txt)
        p2 = "Los detalles de la poligonal, incluyendo rumbos y distancias, son los siguientes: " + " ".join(sent)
        p3 = ("Las medidas y datos aquí presentados provienen de un levantamiento topográfico "
              "ejecutado con instrumentos de precisión geodésica, utilizando %s. Se establecieron "
              "coordenadas planas en sistema de proyección local y se verificó que el cierre del "
              "polígono cumpliera con las tolerancias técnicas establecidas para este tipo de "
              "trabajos catastrales. La hoja cartográfica empleada para este levantamiento fue la %s." %
              (equip, _g(meta, "sheet")))
        return p1 + "\n" + p2 + "\n" + p3
    p1 = ("With the cartographic plan duly prepared, signed and sealed by %s %s, registered with "
          "%s under number %s, the property known as Lot %s is described." %
          (_g(meta, "title", "Eng."), _g(meta, "surveyor"), _g(meta, "lic_body", "C.I.C.H."),
           _g(meta, "lic_no"), lot))
    p1 += (" This land has an area of %s square meters (%s M2), equivalent to %s square varas (%s V2)." %
           (words_number(m2s, "en"), m2s, words_number(v2s, "en"), v2s))
    p1 += (" The property is located in the municipality of %s, Department of %s, and belongs to %s." %
           (_g(meta, "muni"), _g(meta, "depto"), _g(meta, "owner")))
    if nbs:
        ph = [nb if classify_nb(nb) == "person" else "the " + STREET_EN.get(fold(nb), nb) for nb in nbs]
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
        if i == len(sides) - 1:
            txt = "And finally, " + txt[0].lower() + txt[1:]
        if s.get("nb"):
            txt += " This segment adjoins %s." % nb_phrase(s["nb"], "en")
        if s.get("curve"):
            txt += " (curve segment approximated by chords)."
        sent.append(txt)
    p2 = "The details of the traverse, including bearings and distances, are as follows: " + " ".join(sent)
    p3 = ("The measurements and data presented herein come from a topographic survey executed with "
          "geodetic-precision instruments, using %s. Plane coordinates were established in a local "
          "projection system and it was verified that the polygon closure met the technical "
          "tolerances established for this type of cadastral work. The cartographic sheet used for "
          "this survey was %s." % (equip, _g(meta, "sheet")))
    return p1 + "\n" + p2 + "\n" + p3

def _plan_labels(lang):
    if lang == "es":
        return ["Propietario", "Área", "Ubicación", "Total de Lotes", "Trabajo de Campo y oficina",
                "Colegiación", "Escala", "Equipo usado", "Hoja Cartográfica", "Fecha"]
    return ["Owner", "Area", "Location", "Total Lots", "Field and office work", "License",
            "Scale", "Equipment used", "Cartographic sheet", "Date"]

def _plan_vals(meta, m2, v2, lang):
    return [_g(meta, "owner"), "%.2f M2  /  %.2f V2" % (m2, v2),
            "%s, %s" % (_g(meta, "muni"), _g(meta, "depto")), _g(meta, "total_lots", "1"),
            "%s %s" % (_g(meta, "title", "Ing."), _g(meta, "surveyor")),
            "%s %s" % (_g(meta, "lic_body", "C.I.C.H."), _g(meta, "lic_no")),
            "1:%s" % _g(meta, "scale", "1000"), _g(meta, "equip"), _g(meta, "sheet"),
            date_display(str(meta.get("date", "")), lang)]

def gen_plan_text(meta, sides, comp, lang, dec, vara_len):
    m2, v2 = effective_areas(meta, comp, vara_len)
    lot = (_g(meta, "lot_num", "?") + " " + _g(meta, "lot_name", "")).strip()
    if lang == "es":
        H = ("DATOS DE POLIGONAL", "Lado", "Distancia Mts", "Rumbo", "Colindante")
        lbls = ["Propietario", "Área", "Ubicación", "Total de Lotes", "Trabajo de Campo y oficina",
                "Escala", "Equipo usado", "Hoja Cartográfica", "Fecha"]
        calc = "Verificación: Área calculada %s M2 | Perímetro %s m | Cierre lineal %.3f m | Precisión 1:%s"
    else:
        H = ("TRAVERSE DATA", "Side", "Distance (m)", "Bearing", "Adjoining")
        lbls = ["Owner", "Area", "Location", "Total Lots", "Field and office work", "Scale",
                "Equipment used", "Cartographic sheet", "Date"]
        calc = "Verification: Computed area %s M2 | Perimeter %s m | Linear closure %.3f m | Precision 1:%s"
    lines = ["%s - %s %s" % (H[0], "LOTE" if lang == "es" else "LOT", lot), "",
             "%-6s %-14s %-18s %s" % H[1:]]
    for s in sides:
        lines.append("%-6s %-14s %-18s %s" % ("%d-%d" % (s["a"], s["b"]),
                     fmt_dist(s["dist"], dec), fmt_bearing(s["az"]), s.get("nb", "")))
    lines.append("")
    prec = "inf" if (comp and comp["prec"] == float("inf")) else ("%d" % round(comp["prec"]) if comp else "-")
    v = _plan_vals(meta, m2, v2, lang)
    vals = [v[0], v[1], v[2], v[3], v[4] + "   " + v[5], v[6], v[7], v[8], v[9]]
    for l, val in zip(lbls, vals):
        lines.append("%s: %s" % (l, val))
    if comp and sides:
        lines += ["", calc % ("%.2f" % comp["area"], "%.2f" % comp["per"], comp["err"], prec)]
    return "\n".join(lines)

def gen_document(meta, sides, comp, style, lang, dec, vara_len):
    if style == "narrative":
        return gen_narrative(meta, sides, comp, lang, dec, vara_len)
    if style == "plan":
        return gen_plan_text(meta, sides, comp, lang, dec, vara_len)
    return (gen_plan_text(meta, sides, comp, lang, dec, vara_len) + "\n" + "-" * 70 +
            "\n" + gen_narrative(meta, sides, comp, lang, dec, vara_len))

# ============================ PDF (fpdf2) ===================================
def _pdf_safe(t):
    return normalize_text(t).encode("latin-1", "replace").decode("latin-1")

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
    try:
        pdf.set_title(_pdf_safe("Cadastral Lot %s" % lot))
        pdf.set_author(_pdf_safe(_g(meta, "surveyor", "")))
        pdf.alias_nb_pages()
    except Exception:
        pass
    pdf.set_margins(18, 16, 18); pdf.set_auto_page_break(True, margin=18)
    def sketch_page():
        pdf.add_page(); pdf.set_font("helvetica", "B", 13)
        pdf.cell(0, 9, _pdf_safe(("PLANO CATASTRAL - LOTE %s" if lang == "es" else "CADASTRAL PLAN - LOT %s") % lot), align="C")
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
                if cand <= 25.0 / sc:
                    nice = cand
            bar = nice * sc; sx, sy = bx + 6, by + bh - 6
            pdf.set_line_width(0.6)
            pdf.line(sx, sy, sx + bar, sy); pdf.line(sx, sy - 1.5, sx, sy + 1.5); pdf.line(sx + bar, sy - 1.5, sx + bar, sy + 1.5)
            pdf.set_font("helvetica", "", 6)
            pdf.text(sx, sy - 2, _pdf_safe("%g m" % nice))
            pdf.text(sx + bar + 3, sy, _pdf_safe("1:%d" % max(1, int(round(1000.0 / sc)))))
        pdf.set_y(by + bh + 4); pdf.set_font("helvetica", "B", 10)
        pdf.cell(0, 6, _pdf_safe("Datos de Poligonal" if lang == "es" else "Traverse Data")); pdf.ln(7)
        widths = (16, 26, 46, 91)
        heads = ("Lado", "Distancia Mts", "Rumbo", "Colindante") if lang == "es" else ("Side", "Distance (m)", "Bearing", "Adjoining")
        def thead():
            pdf.set_font("helvetica", "B", 8)
            for w, h in zip(widths, heads):
                pdf.cell(w, 6, _pdf_safe(h), border=1)
            pdf.ln(6)
        thead(); pdf.set_font("helvetica", "", 8)
        for s in sides:
            if pdf.get_y() > 252:
                pdf.add_page(); thead(); pdf.set_font("helvetica", "", 8)
            for w, v in zip(widths, ("%d-%d" % (s["a"], s["b"]), fmt_dist(s["dist"], dec),
                                     fmt_bearing(s["az"]), s.get("nb", "")[:54])):
                pdf.cell(w, 5, _pdf_safe(v), border=1)
            pdf.ln(5)
        if comp:
            prec = "-" if comp["prec"] == float("inf") else "%d" % round(comp["prec"])
            pdf.ln(2); pdf.set_font("helvetica", "", 8)
            ver = ("Area calc. %.2f M2 | Perim. %.2f m | Cierre %.3f m | Precision 1:%s" if lang == "es"
                   else "Computed area %.2f M2 | Perim. %.2f m | Closure %.3f m | Precision 1:%s")
            pdf.cell(0, 5, _pdf_safe(ver % (comp["area"], comp["per"], comp["err"], prec))); pdf.ln(6)
        if pdf.get_y() > 225:
            pdf.add_page()
        pdf.ln(3)
        for lbl, val in zip(_plan_labels(lang), _plan_vals(meta, m2, v2, lang)):
            if pdf.get_y() > 258:
                pdf.add_page()
            pdf.set_font("helvetica", "B", 8.5); pdf.cell(52, 5.5, _pdf_safe(lbl + ":"), border=1)
            pdf.set_font("helvetica", "", 8.5); pdf.cell(127, 5.5, _pdf_safe(val[:96]), border=1); pdf.ln(5.5)
    def narrative_pages():
        pdf.add_page(); pdf.set_font("helvetica", "B", 12)
        pdf.cell(0, 8, _pdf_safe(("DESCRIPCION CATASTRAL - LOTE %s" if lang == "es" else "CADASTRAL DESCRIPTION - LOT %s") % lot), align="C")
        pdf.ln(10); pdf.set_font("helvetica", "", 10)
        for para in gen_narrative(meta, sides, comp, lang, dec, vara_len).split("\n"):
            pdf.multi_cell(0, 5.2, _pdf_safe(para)); pdf.ln(2.5)
    if style in ("plan", "complete"):
        sketch_page()
    if style in ("narrative", "complete"):
        narrative_pages()
    pdf.output(path)
    return path

# ============================ PDF (built-in fallback) =======================
_HW = tuple(int(x) for x in (
 "278 278 355 556 556 889 667 191 333 333 389 584 278 333 278 278 556 556 556 556 "
 "556 556 556 556 556 556 278 278 584 584 584 556 1015 667 667 722 722 667 611 778 "
 "722 278 500 667 556 833 722 778 667 778 722 667 611 722 667 944 667 667 611 278 "
 "278 278 469 556 333 556 556 500 556 556 278 556 556 222 222 500 222 833 556 556 "
 "556 556 333 500 278 556 500 722 500 500 500 334 260 334 584").split())

def _tw(s, size, bold=False):
    w = 0
    for ch in s:
        o = ord(ch)
        w += _HW[o - 32] if 32 <= o <= 126 else 556
    return w * size / 1000.0 * (1.03 if bold else 1.0)

def _esc(s):
    return s.replace("\\", r"\\").replace("(", r"\(").replace(")", r"\)")

def _wrap(text, size, width, bold=False):
    out = []
    for para in text.split("\n"):
        line = ""
        for w in para.split(" "):
            t = (line + " " + w).strip()
            if _tw(t, size, bold) <= width or not line:
                line = t
            else:
                out.append(line); line = w
        out.append(line)
    return out

class MiniPDF:
    def __init__(self, foot=""):
        self.pages = []; self.cur = []; self.foot = foot; self.H = 792.0; self.W = 612.0
    def add_page(self):
        if self.cur:
            self.pages.append("\n".join(self.cur))
        self.cur = []
    def text(self, x, y, s, size=10, bold=False, align="L", width=0.0):
        s = _pdf_safe(s)
        if width and align != "L":
            w = _tw(s, size, bold)
            x += (width - w) / 2 if align == "C" else (width - w)
        self.cur.append("BT /%s %.2f Tf %.2f %.2f Td (%s) Tj ET" %
                        ("F2" if bold else "F1", size, x, self.H - y, _esc(s)))
    def line(self, x1, y1, x2, y2, w=0.5):
        self.cur.append("q %.2f w %.2f %.2f m %.2f %.2f l S Q" % (w, x1, self.H - y1, x2, self.H - y2))
    def rect(self, x, y, w, h, lw=0.3):
        self.cur.append("q %.2f w %.2f %.2f %.2f %.2f re S Q" % (lw, x, self.H - y - h, w, h))
    def cell(self, x, y, w, h, s, size=8, bold=False):
        self.rect(x, y, w, h, 0.3)
        txt = str(s)
        while txt and _tw(txt, size, bold) > w - 4:
            txt = txt[:-1]
        self.text(x + 2, y + h - 4, txt, size, bold)
    def save(self, path):
        if self.cur:
            self.pages.append("\n".join(self.cur)); self.cur = []
        if not self.pages:
            self.pages = [""]
        n = len(self.pages)
        for i in range(n):
            f = _pdf_safe("%s  |  %d/%d" % (self.foot, i + 1, n))
            self.pages[i] += "\nBT /F1 8.00 Tf %.2f %.2f Td (%s) Tj ET" % ((612 - _tw(f, 8)) / 2, 22, _esc(f))
        objs = {}
        kids = " ".join("%d 0 R" % (5 + 2 * i) for i in range(n))
        objs[1] = b"<< /Type /Catalog /Pages 2 0 R >>"
        objs[2] = ("<< /Type /Pages /Kids [%s] /Count %d >>" % (kids, n)).encode("ascii")
        objs[3] = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"
        objs[4] = b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>"
        for i, content in enumerate(self.pages):
            pn = 5 + 2 * i; cn = 6 + 2 * i
            objs[pn] = ("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources "
                        "<< /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents %d 0 R >>" % cn).encode("ascii")
            comp = zlib.compress(content.encode("latin-1", "replace"))
            objs[cn] = b"<< /Length %d /Filter /FlateDecode >>\nstream\n" % len(comp) + comp + b"\nendstream"
        out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offs = {}
        for num in sorted(objs):
            offs[num] = len(out)
            out += ("%d 0 obj\n" % num).encode("ascii") + objs[num] + b"\nendobj\n"
        xref = len(out); mx = max(objs)
        out += ("xref\n0 %d\n" % (mx + 1)).encode("ascii") + b"0000000000 65535 f \n"
        for num in range(1, mx + 1):
            out += ("%010d 00000 n \n" % offs.get(num, 0)).encode("ascii")
        out += ("trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (mx + 1, xref)).encode("ascii")
        with open(path, "wb") as f:
            f.write(bytes(out))
        return path

def build_pdf_mini(path, meta, sides, comp, style, lang, dec, vara_len):
    m2, v2 = effective_areas(meta, comp, vara_len)
    lot = (_g(meta, "lot_num", "?") + " " + _g(meta, "lot_name", "")).strip()
    pdf = MiniPDF("%s - %s" % (_g(meta, "owner", ""), _g(meta, "sheet", "")))
    M = 51.0; CW = 510.0
    if style in ("plan", "complete"):
        pdf.add_page()
        pdf.text(M, 60, ("PLANO CATASTRAL - LOTE %s" if lang == "es" else "CADASTRAL PLAN - LOT %s") % lot, 13, True, "C", CW)
        bx, by, bw, bh = M, 76, CW, 250
        pdf.rect(bx, by, bw, bh, 0.6)
        if comp and len(sides) >= 2:
            verts = comp["verts"]
            ns = [v[0] for v in verts]; es = [v[1] for v in verts]
            dn = (max(ns) - min(ns)) or 1.0; de = (max(es) - min(es)) or 1.0
            sc = min((bw - 70) / de, (bh - 70) / dn)
            ox = bx + bw / 2 - (min(es) + de / 2) * sc
            oy = by + bh / 2 + (min(ns) + dn / 2) * sc
            pt = lambda n, e: (ox + e * sc, oy - n * sc)
            cn = sum(ns) / len(ns); ce = sum(es) / len(es)
            for i in range(len(sides)):
                x1, y1 = pt(*verts[i]); x2, y2 = pt(*verts[i + 1]); pdf.line(x1, y1, x2, y2, 1.0)
            for i, (n, e) in enumerate(verts[:-1]):
                x, y = pt(n, e); pdf.text(x + 3, y - 3, str(sides[i]["a"]), 7)
            for i, s in enumerate(sides):
                n1, e1 = verts[i]; n2, e2 = verts[i + 1]
                mn, me = (n1 + n2) / 2, (e1 + e2) / 2
                x, y = pt(mn, me)
                vn, ve = mn - cn, me - ce; vl = math.hypot(vn, ve) or 1.0
                pdf.text(x + (ve / vl) * 9, y - (vn / vl) * 9, fmt_dist(s["dist"], dec), 6)
            ax, ay = bx + bw - 24, by + 34
            pdf.line(ax, ay + 26, ax, ay, 1.0); pdf.line(ax, ay, ax - 4, ay + 9, 1.0); pdf.line(ax, ay, ax + 4, ay + 9, 1.0)
            pdf.text(ax - 3, ay - 5, "N", 9, True)
            nice = 1.0
            for cand in (1, 2, 5, 10, 20, 50, 100, 200, 500, 1000):
                if cand <= 70.0 / sc:
                    nice = cand
            bar = nice * sc; sx, sy = bx + 18, by + bh - 18
            pdf.line(sx, sy, sx + bar, sy, 1.5); pdf.line(sx, sy - 4, sx, sy + 4, 1.0); pdf.line(sx + bar, sy - 4, sx + bar, sy + 4, 1.0)
            pdf.text(sx, sy - 7, "%g m" % nice, 7)
            pdf.text(sx + bar + 8, sy, "1:%d" % max(1, int(round(2834.6 / sc))), 7)
        y = by + bh + 22
        pdf.text(M, y, "Datos de Poligonal" if lang == "es" else "Traverse Data", 10, True)
        y += 8
        widths = (45, 75, 130, 260)
        heads = ("Lado", "Distancia Mts", "Rumbo", "Colindante") if lang == "es" else ("Side", "Distance (m)", "Bearing", "Adjoining")
        def thead(yy):
            x = M
            for w, h in zip(widths, heads):
                pdf.cell(x, yy, w, 15, h, 8, True); x += w
            return yy + 15
        y = thead(y)
        for s in sides:
            if y > 700:
                pdf.add_page(); y = thead(60)
            x = M
            for w, v in zip(widths, ("%d-%d" % (s["a"], s["b"]), fmt_dist(s["dist"], dec),
                                     fmt_bearing(s["az"]), s.get("nb", ""))):
                pdf.cell(x, y, w, 14, v, 8); x += w
            y += 14
        if comp:
            prec = "-" if comp["prec"] == float("inf") else "%d" % round(comp["prec"])
            ver = ("Area calc. %.2f M2 | Perim. %.2f m | Cierre %.3f m | Precision 1:%s" if lang == "es"
                   else "Computed area %.2f M2 | Perim. %.2f m | Closure %.3f m | Precision 1:%s")
            pdf.text(M, y + 10, ver % (comp["area"], comp["per"], comp["err"], prec), 8)
            y += 18
        for lbl, val in zip(_plan_labels(lang), _plan_vals(meta, m2, v2, lang)):
            if y > 720:
                pdf.add_page(); y = 60
            pdf.cell(M, y, 150, 15, lbl + ":", 8, True)
            pdf.cell(M + 150, y, 360, 15, val, 8)
            y += 15
    if style in ("narrative", "complete"):
        pdf.add_page()
        pdf.text(M, 60, ("DESCRIPCION CATASTRAL - LOTE %s" if lang == "es" else "CADASTRAL DESCRIPTION - LOT %s") % lot, 12, True, "C", CW)
        y = 84
        for para in gen_narrative(meta, sides, comp, lang, dec, vara_len).split("\n"):
            for ln in _wrap(para, 10, CW):
                if y > 730:
                    pdf.add_page(); y = 60
                pdf.text(M, y, ln, 10); y += 14
            y += 6
    return pdf.save(path)

def write_pdf(path, meta, sides, comp, style, lang, dec, vara, engine="auto"):
    if engine != "mini":
        ok, _ = fpdf_state()
        if ok:
            return build_pdf(path, meta, sides, comp, style, lang, dec, vara)
        if engine == "fpdf2":
            raise ImportError("fpdf2 required")
    return build_pdf_mini(path, meta, sides, comp, style, lang, dec, vara)

# ============================ DEPENDENCY BOOTSTRAP ==========================
PDF_DEPS = (("defusedxml", "defusedxml"), ("fontTools", "fonttools"), ("PIL", "Pillow"), ("fpdf", "fpdf2"))

def data_dir():
    if os.name == "nt":
        d = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), APP_NAME)
    else:
        d = os.path.join(os.path.expanduser("~"), ".cadastral_converter")
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:
        pass
    return d

def vendor_dir():
    d = os.path.join(data_dir(), "vendor")
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:
        pass
    return d

def _vendor_path():
    d = vendor_dir()
    if d not in sys.path:
        sys.path.insert(0, d)
    try:
        import importlib
        importlib.invalidate_caches()
    except Exception:
        pass

def _importable(mod):
    try:
        import importlib
        importlib.import_module(mod)
        return True
    except Exception:
        return False

def fpdf_state():
    _vendor_path()
    try:
        import fpdf
        return True, getattr(fpdf, "__version__", "?")
    except Exception:
        return False, ""

def _run_cmd(args, timeout=300):
    import subprocess
    try:
        flags = 0x08000000 if os.name == "nt" else 0
        p = subprocess.run(args, capture_output=True, timeout=timeout, creationflags=flags)
        return p.returncode, ((p.stdout or b"") + (p.stderr or b"")).decode("utf-8", "replace")
    except Exception as ex:
        return 1, str(ex)

def _find_pythons():
    import shutil, glob
    out = []
    for name in ("python3", "python", "py"):
        p = shutil.which(name)
        if p and "WindowsApps" not in p:
            out.append([p] + (["-3"] if name == "py" else []))
    if os.name == "nt":
        pats = [r"C:\Python*\python.exe",
                os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Python", "Python*", "python.exe"),
                r"C:\Program Files\Python*\python.exe"]
        for pat in pats:
            try:
                out += [[p] for p in sorted(glob.glob(pat), reverse=True) if "WindowsApps" not in p]
            except Exception:
                pass
    return out

def _pip_install(py, pinned):
    args = list(py) + ["-m", "pip", "install", "--target", vendor_dir(), "--upgrade",
                       "--no-input", "--disable-pip-version-check"]
    if pinned:
        vi = sys.version_info
        args += ["--only-binary=:all:", "--python-version", "%d.%d" % (vi.major, vi.minor),
                 "--implementation", "cp", "--abi", "cp%d%d" % (vi.major, vi.minor),
                 "--platform", "win_amd64" if sys.maxsize > 2 ** 32 else "win32"]
    rc, out = _run_cmd(args + ["fpdf2"])
    return "pip rc=%d %s" % (rc, out[-160:])

def _wheel_tags():
    vi = sys.version_info
    cp = "cp%d%d" % (vi.major, vi.minor)
    if os.name == "nt":
        plats = ["win_amd64" if sys.maxsize > 2 ** 32 else "win32", "any"]
    elif sys.platform == "darwin":
        plats = ["macosx_11_0_arm64", "macosx_10_9_x86_64", "macosx_12_0_arm64",
                 "macosx_13_0_arm64", "macosx_14_0_arm64", "any"]
    else:
        plats = ["manylinux2014_x86_64", "manylinux_2_17_x86_64", "manylinux1_x86_64",
                 "manylinux2014_aarch64", "manylinux_2_28_x86_64", "any"]
    return cp, "py%d" % vi.major, plats

def _wheel_score(fn):
    cp, py, plats = _wheel_tags()
    p = fn[:-4].split("-")
    if len(p) < 3:
        return 0
    pyt, abit, plt = p[-3].split("."), p[-2].split("."), p[-1].split(".")
    ps = 0
    for t in plt:
        if t == "any":
            ps = max(ps, 1)
        elif t in plats:
            ps = max(ps, 3)
    if ps == 0 or not any(a in ("none", "abi3", cp) for a in abit):
        return 0
    abi3 = "abi3" in abit
    ys = 0
    for t in pyt:
        if t == cp:
            ys = max(ys, 3)
        elif abi3 and t.startswith("cp"):
            ys = max(ys, 2)
        elif t.startswith("py"):
            ys = max(ys, 2)
    return ps * 10 + ys if ys else 0

def _pypi_pick(pkg):
    st, body = _http("https://pypi.org/pypi/%s/json" % pkg, timeout=25)
    data = json.loads(body.decode("utf-8"))
    cands = list(data.get("urls", []))
    rel = data.get("releases", {}) or {}
    try:
        vers = sorted(rel.keys(), reverse=True)[:15]
    except Exception:
        vers = list(rel.keys())[:15]
    for v in vers:
        cands += rel.get(v, []) or []
    best = None; bs = 0
    for f in cands:
        fn = f.get("filename", "")
        if not fn.endswith(".whl") or f.get("yanked"):
            continue
        s = _wheel_score(fn)
        if s > bs:
            bs = s; best = f
    if not best:
        raise RuntimeError("no compatible wheel for " + pkg)
    return best["url"], best["filename"]

def _install_wheel(url, fn):
    import zipfile
    st, body = _http(url, timeout=90)
    z = zipfile.ZipFile(io.BytesIO(body))
    try:
        z.extractall(vendor_dir())
    finally:
        z.close()
    _vendor_path()

def bootstrap_fpdf2():
    _vendor_path()
    ok, ver = fpdf_state()
    if ok:
        return "fpdf2 %s" % ver
    log = []
    if not getattr(sys, "frozen", False):
        log.append(_pip_install([sys.executable], False))
        ok, ver = fpdf_state()
        if ok:
            return "fpdf2 %s (pip)" % ver
    for py in _find_pythons():
        log.append(_pip_install(py, os.name == "nt"))
        ok, ver = fpdf_state()
        if ok:
            return "fpdf2 %s (system pip)" % ver
    for mod, pkg in PDF_DEPS:
        if _importable(mod):
            continue
        url, fn = _pypi_pick(pkg)
        _install_wheel(url, fn)
        log.append("wheel " + fn)
    ok, ver = fpdf_state()
    if ok:
        return "fpdf2 %s (wheels)" % ver
    raise RuntimeError("install failed: " + " | ".join(log)[-300:])

# ============================ OTHER EXPORTS =================================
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

def parse_dxf(path):
    with open(path, "r", encoding="ascii", errors="replace") as f:
        raw = [l.strip() for l in f.readlines()]
    pairs = list(zip(raw[0::2], raw[1::2]))
    segs = []; cur = None; poly = []; in_poly = False
    def flush():
        pts = [p for p in poly if p[0] is not None and p[1] is not None]
        if len(pts) >= 3:
            for i in range(len(pts)):
                a = pts[i]; b = pts[(i + 1) % len(pts)]
                segs.append({"10": a[0], "20": a[1], "11": b[0], "21": b[1]})
    for code, val in pairs:
        if code == "0":
            if cur and cur.get("done"):
                segs.append(cur)
            cur = None
            if val == "LINE":
                cur = {"10": None, "20": None, "11": None, "21": None}
            elif val == "LWPOLYLINE":
                if in_poly:
                    flush()
                in_poly = True; poly = []
            elif val in ("ENDSEC", "EOF"):
                if in_poly:
                    flush()
                in_poly = False; poly = []
        elif code in ("10", "20", "11", "21") and cur is not None:
            try:
                cur[code] = float(val)
            except ValueError:
                continue
            if all(cur[k] is not None for k in ("10", "20", "11", "21")):
                cur["done"] = True
        elif in_poly and code in ("10", "20"):
            try:
                fv = float(val)
            except ValueError:
                continue
            if code == "10":
                poly.append([fv, None])
            elif poly:
                poly[-1][1] = fv
    if cur and cur.get("done"):
        segs.append(cur)
    if in_poly:
        flush()
    pts = []
    for s in segs:
        if s.get("10") is None or s.get("20") is None:
            continue
        p = (s["20"], s["10"])
        if not pts or math.hypot(pts[-1][0] - p[0], pts[-1][1] - p[1]) > 1e-6:
            pts.append(p)
    if len(pts) < 3:
        return []
    sides = []
    for i in range(len(pts)):
        n1, e1 = pts[i]; n2, e2 = pts[(i + 1) % len(pts)]
        d = math.hypot(n2 - n1, e2 - e1)
        if d <= 1e-9:
            continue
        sides.append({"a": i + 1, "b": (i + 2) if i < len(pts) - 1 else 1,
                      "az": math.degrees(math.atan2(e2 - e1, n2 - n1)) % 360,
                      "dist": round(d, 4), "nb": "", "conf": 0.9})
    return sides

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

def build_geojson(path, meta, sides, comp, n0=1000.0, e0=1000.0):
    lat0 = meta.get("lat0"); lon0 = meta.get("lon0")
    def to_ll(n, e):
        if lat0 and lon0:
            la = float(lat0) + (n - n0) / 111320.0
            lo = float(lon0) + (e - e0) / (111320.0 * math.cos(math.radians(float(lat0))))
            return [round(lo, 8), round(la, 8)]
        return [round(e, 4), round(n, 4)]
    ring = [to_ll(n, e) for n, e in comp["verts"]]
    if ring[0] != ring[-1]:
        ring.append(ring[0])
    feats = [{"type": "Feature", "properties": {"name": "Lot %s" % meta.get("lot_num", "?"),
              "area_m2": round(comp["area"], 2)}, "geometry": {"type": "Polygon", "coordinates": [ring]}}]
    for i, s in enumerate(sides):
        n1, e1 = comp["verts"][i]; n2, e2 = comp["verts"][i + 1]
        feats.append({"type": "Feature", "properties": {"side": "%d-%d" % (s["a"], s["b"]),
                      "bearing": fmt_bearing(s["az"]), "distance_m": round(s["dist"], 3),
                      "adjoining": s.get("nb", "")},
                      "geometry": {"type": "LineString", "coordinates": [to_ll(n1, e1), to_ll(n2, e2)]}})
    for i, (n, e) in enumerate(comp["verts"][:-1]):
        feats.append({"type": "Feature", "properties": {"vertex": sides[i]["a"]},
                      "geometry": {"type": "Point", "coordinates": to_ll(n, e)}})
    with open(path, "w", encoding="utf-8") as f:
        json.dump({"type": "FeatureCollection", "features": feats}, f, ensure_ascii=False, indent=1)
    return path

def project_json(meta, sides):
    return {"app": "cadastral-converter", "version": 2, "meta": dict(meta),
            "sides": [dict(s) for s in sides]}

# ============================ FILE READERS ==================================
def _read_literal(s, i):
    depth = 1; i += 1; buf = []; n = len(s)
    mp = {"n": "\n", "r": "\r", "t": "\t", "b": "\b", "f": "\f", "(": "(", ")": ")", "\\": "\\"}
    while i < n and depth:
        ch = s[i]
        if ch == "\\":
            nx = s[i + 1] if i + 1 < n else ""
            if nx in mp:
                buf.append(mp[nx]); i += 2
            elif nx in "01234567":
                j = i + 1; o = ""
                while j < n and len(o) < 3 and s[j] in "01234567":
                    o += s[j]; j += 1
                buf.append(chr(int(o, 8))); i = j
            elif nx == "\n":
                i += 2
            else:
                buf.append(nx); i += 2
        elif ch == "(":
            depth += 1; buf.append(ch); i += 1
        elif ch == ")":
            depth -= 1
            if depth:
                buf.append(ch)
            i += 1
        else:
            buf.append(ch); i += 1
    return "".join(buf), i

def _ops_text(c):
    parts = []; i = 0; n = len(c); last = 0
    while i < n:
        if c[i] == "(":
            s, j = _read_literal(c, i)
            if parts and re.search(r"\b(Td|TD|Tm|ET)\b|T\*", c[last:i]):
                parts.append("\n")
            parts.append(s); last = j; i = j
        elif c[i] == "<" and not c.startswith("<<", i):
            j = c.find(">", i)
            if j < 0:
                break
            hx = re.sub(r"[^0-9A-Fa-f]", "", c[i + 1:j])
            if len(hx) % 2:
                hx += "0"
            try:
                parts.append(bytes.fromhex(hx).decode("latin-1"))
            except Exception:
                pass
            last = j + 1; i = j + 1
        else:
            i += 1
    return "".join(parts)

def pdf_text_stdlib(path):
    with open(path, "rb") as f:
        data = f.read()
    if b"/Encrypt" in data:
        raise RuntimeError("encrypted PDF")
    out = []
    for m in re.finditer(rb"(?<![A-Za-z])stream\r?\n", data):
        st = m.end(); e = data.find(b"endstream", st)
        if e < 0:
            continue
        raw = data[st:e]
        try:
            dec = zlib.decompress(raw)
        except Exception:
            try:
                dec = zlib.decompressobj().decompress(raw)
            except Exception:
                dec = raw
        if b"BT" not in dec and b"Tj" not in dec and b"TJ" not in dec:
            continue
        out.append(_ops_text(dec.decode("latin-1", "replace")))
    txt = "\n".join(out)
    good = sum(1 for ch in txt if ch.isprintable() or ch in "\n\t ")
    if not txt.strip() or good / max(1, len(txt)) < 0.75:
        raise RuntimeError("no usable text layer")
    return txt

def read_pdf_text(path):
    try:
        return pdf_text_stdlib(path)
    except Exception:
        pass
    for name in ("pymupdf", "fitz"):
        try:
            mod = __import__(name)
        except ImportError:
            continue
        try:
            doc = mod.open(path)
            txt = "\n".join(p.get_text() for p in doc)
            doc.close()
        except Exception:
            continue
        if txt.strip():
            return txt
        break
    raise RuntimeError("PDF has no extractable text layer. Install PyMuPDF, or import a page image for OCR.")

def read_any_file(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        return read_pdf_text(path)
    if ext == ".docx":
        import zipfile, html
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf-8", "replace")
        xml = xml.replace("</w:p>", "\n").replace("</w:tr>", "\n").replace("<w:tab/>", " ")
        return html.unescape(re.sub(r"<[^>]+>", "", xml))
    if ext in (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"):
        _vendor_path()
        try:
            from PIL import Image
            import pytesseract
        except ImportError:
            raise RuntimeError("Image OCR needs:  pip install pillow pytesseract  (and Tesseract-OCR)")
        if os.name == "nt":
            for c in (r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                      r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
                      os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Tesseract-OCR", "tesseract.exe")):
                if c and os.path.isfile(c):
                    pytesseract.pytesseract.tesseract_cmd = c; break
        img = Image.open(path)
        try:
            return pytesseract.image_to_string(img, lang="spa+eng")
        except Exception:
            return pytesseract.image_to_string(img)
    with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
        return f.read()

# ============================ GARBLED SAMPLES ===============================
G1 = '''Datos de Poligonal ． Lote 26 Copantillo ． Propietario： Alcaldia Municipal de Yauyupe ．
Ubicacion： Yauyupe， El Paraiso ． Total de Lotes： 110 ． Area： 7788.33m2 ／ 11，170.49 v2
Trabajo de Campo y oficina： Ing. Juvini Edgardo Godoy Medina ． CICH 3215 ． Escala 1：1000
Equipo usodo GPS Gormin Etrex 20x ． Hojo Cortografico 1636_wgs84.sid ． FECHA： 21 de Julio 2025
Del punto (1-2) rumbo N89º50 ' 28.93''E ， la distancia es de setenta y ocho punto treinta y ocho metros (78.38 Mts) ． colinda con A Jose ． 3
Del punto (2-3) rumbo N62° 13'20.99"E ， distancia de veinte punto cuarenta y un metros (20.41 Mts) ．
Del punto (3-4) rumbo N2º21 ' 43.02"E ， distancia de veintiocho punto ochenta y nueve metros (28.89 Mts) ． 6
Del punto (4-5) rumbo N69*55'55.15"E ， distancia de diecinueve punto treinta y cuatro metros (19.34 Mts) ．
Del punto (5-6) rumbo S32°14 ' 05.37''E ， distancia de cuarenta y cuatro punto cincuenta y nueve metros (44.59 Mts) ．
Del punto (6-7) rumbo S80°23'59.06"W ， distancia de veintinueve punto diecisiete metros (29.17 Mts) ．
Del punto (7-8) rumbo S18°50*25.89"W ， distancia de ochenta y dos punto cero tres metros (82.03 Mts) ． colinda con Jose FFlores ．
Del punto (8-9) rumbo S73º13 ' 28.80''W ， distancia de cuarenta y dos punto noventa y un metros (42.91 Mts) ．
Del punto (9-10) rumbo N65°47'50.29"W ， distancia de siete punto ochenta y dos metros (7.82 Mts) ． 1
Del punto (10-11) rumbo N12º17 ' 48.14"E ， distancia de diecisiete punto setenta y siete metros (17.77 Mts) ．
Del punto (11-12) rumbo N36°31'27.53"W ， distancia de veintiseis punto setenta metros (26.70 Mts) ．
Del punto (12-13) rumbo N48°15 ' 03.06"W ， distancia de cuarenta punto ochenta y seis metros (40.86 Mts) ． colinda con La Montana Predio Municipal ．
Y finalmente del punto (13-1) rumbo N19*40'58.22"E ， distancia de diecinueve punto veintiseis metros (19.26 Mts) ． colinda con Palma ．'''
G2 = '''Lote 27 La Cortina． Propietario： Alcaldia Municipal de Yauyupe． Ubicacion： Yauyupe， El Paraiso
Area： 3337.46m2 ／ 4786.79 v2． Ing. Civil JUVINI EDGARDO GODOY MEDINA， CICH 3215． Escala 1：1000
utilizando una Estacion GPS Diferencial． Hoja 1636_wgs84.sid． FECHA： 21 de Julio 2025
se referencia por el Cerro Cusmatu．
Del punto(1-2)， rumbo Norte(N2º52 ' 27.07"E) Este， la distancia es de ocho punto cero dos metros．
Del punto(2-3)， rumbo Sur(S31°30 ' 36.19"E) Este， la distancia es de quince punto cincuenta y cinco metros (15.55Mts)． 12
Del punto(3-4)， rumbo Sur(S55º58 ' 37.74"E) Este， distancia de trece punto cincuenta y tres metros (13.53 Mts)．
Del punto(4-5)， rumbo Norte(N84°44 '
35.83"E) Este， la distancia es de treinta y siete punto cincuenta y cuatro metros (37.54 Mts)．
Del punto(5-6)， rumbo Sur(S64*06'34.42"E) Este， distancia de diecisiete punto cuarenta y ocho metros (17.48 Mts)． 4
Del punto(6-7)， rumbo Sur(S79°56 ' 40.96''E) Este， distancia de cincuenta y ocho punto veinte metros (58.20 Mts)． colinda con la propiedad de Wilberto Sierra．
Del punto(7-8)， rumbo Norte(N85º28 ' 16.60"E) Este， distancia de catorce punto cincuenta y ocho metros (14.58 Mts)． colinda con la propiedad de Wilberto Sierra．
Del punto(8-9)， rumbo Sur(S84°24 ' 50.39"E) Este， distancia de cincuenta y cinco punto treinta y tres metros (55.33 Mts)． colinda con la propiedad de Wilberto Sierra．
Del punto(9-10)， rumbo Norte(N84°41 ' 38.47''E) Este， distancia de treinta y nueve punto cuarenta y un metros (39.41 Mts)． colinda con el Lote 28 de Alcaldia municipal．
Del punto(10-11)， rumbo Sur(S29*51'24.33"W) Oeste， distancia de tres punto veintiun metros (3.21 Mts)． colinda con el Camino de Herradura．
Del punto(11-12)， rumbo Sur(S79°37 ' 24.02"W) Oeste， distancia de noventa y seis punto cero cinco metros (96.05 Mts)． colinda con el Camino de Herradura．
Del punto(12-13)， rumbo Norte(N79º15 ' 10.42"W) Oeste， distancia de ciento veinticinco punto veintiun metros (125.21 Mts)． colinda con el Camino de Herradura．
Y finalmente， del punto(13-1)， rumbo Norte(N39°05 ' 01.23"W) Oeste， distancia de treinta y uno punto cincuenta y seis metros (31.56 Mts)． colinda con la Calle．'''
G3 = '''Lot 12 Oak Ridge． Owner： John Smith ． Municipality of Danli， Department of El Paraiso ．
Bounded on the North by Oak Street， on the East by the property of Mary Jones，
on the South by Pine Street， on the West by the property of Robert Brown．
BEGINNING at a point; THENCE N 45º30 ' 15" E， a distance of one hundred twenty-five point five zero feet (125.50 ft)；
THENCE S 44°29 ' 45'' E， 150.00 feet； 7
THENCE S 45*30'15" W， 125.50 feet；
THENCE N 44°29'45" W， 150.00 feet to the POINT OF BEGINNING．
Surveyor： Eng. Carlos Rivera ． License No. 4521 ． Scale 1：500 ． Date： March 15， 2025．'''
G4 = '''Lote 9 Poligonal Mixta． Propietario： Alcaldia Municipal de Danli． Municipio de Danli， Departamento de El Paraiso．
Del punto (1-2) con rumbo Norte 0 grados Este， la distancia es de cien metros (100.00 Mts)．
Del punto (2-3) rumbo N900000E， distancia de ciento cincuenta metros (150.00 Mts)．
Del punto (3-4) con azimut de 200 gon， distancia de cien metros (100.00 Mts)．
Del punto (4-1) rumbo N 90 00 00 W， distancia de ciento cincuenta metros (150.00 Mts)．
Escala 1：500． FECHA： 15 de Marzo 2025．'''
G5 = '''Lote 101 Norte． Propietario： Alcaldia Municipal de Yauyupe． Ubicacion： Yauyupe， El Paraiso．
Del punto (1-2) rumbo N0º00'00"E， distancia de cien metros (100.00 Mts)．
Del punto (2-3) rumbo N90*00'00"E， distancia de ciento veinte metros (120.00 Mts)．
Del punto (3-4) rumbo S0°00 ' 00"E， distancia de cien metros (100.00 Mts)．
Del punto (4-1) rumbo N90°00'00"W， distancia de ciento veinte metros (120.00 Mts)．

Lote 102 Sur． Propietario： Alcaldia Municipal de Yauyupe．
Del punto (1-2) rumbo N0°00'00"E， distancia de ochenta metros (80.00 Mts)．
Del punto (2-3) rumbo N90°00'00"E， distancia de sesenta metros (60.00 Mts)．
Del punto (3-4) rumbo S0°00'00"E， distancia de ochenta metros (80.00 Mts)．
Del punto (4-1) rumbo N90°00'00"W， distancia de sesenta metros (60.00 Mts)．
FECHA： 21 de Julio 2025． Escala 1：1000．'''
G6 = '''Lote 7 La Curva． Propietario： Alcaldia Municipal de Danli． Municipio de Danli， Departamento de El Paraiso．
Del punto de inicio; thence N 00º00 ' 00" E， 100.00 varas；
thence una curva a la derecha con radio de 50.00 varas y longitud de arco de 78.54 varas；
thence S 00°00'00" E， 150.00 varas；
thence N 90*00'00" W， 50.00 varas to the point of beginning．
Escala 1：500． FECHA： 15 de Marzo 2025．'''
GARBLED = [("g1", G1, 13), ("g2", G2, 13), ("g3", G3, 4),
           ("g4", G4, 4), ("g5", G5, 4), ("g6", G6, 20)]
SAMPLES = {k: s for k, s, _ in GARBLED}

def engine_selftest():
    rows = []
    for key, sample, expect in GARBLED:
        try:
            r = parse_input(sample, "auto", {})
            sides = r["sides"]
            c = compute_geometry(sides) if sides else None
            prec = c["prec"] if c else 0.0
            ok = len(sides) >= expect and prec >= 5000
            rows.append((key, len(sides), c["area"] if c else 0.0, prec, ok))
        except Exception:
            rows.append((key, 0, 0.0, 0.0, False))
    return rows

# ============================ GUI ===========================================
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
 "mi_geojson": "GeoJSON — GIS polygon",
 "mi_exit": "Exit", "mi_paste": "Paste input from clipboard", "mi_copy": "Copy document to clipboard",
 "mi_clear": "Clear all",
 "mi_g1": "Garbled ES narration — Lote 26 Copantillo",
 "mi_g2": "Garbled ES narration — Lote 27 La Cortina",
 "mi_g3": "Garbled EN metes & bounds — feet + cardinals",
 "mi_g4": "Garbled mixed — word bearing, compact, gons",
 "mi_g5": "Garbled multi-lot — two blocks",
 "mi_g6": "Garbled curve — varas + radius/arc",
 "mi_parse": "Detect && parse input", "mi_validate": "Validate project",
 "mi_bowditch": "Adjust closure (Bowditch)", "mi_smart": "Smart closure repair",
 "mi_closing": "Infer missing closing side", "mi_selftest": "Engine self-test",
 "mi_batch": "Batch export all lot blocks (PDF)", "mi_installpdf": "Install PDF engine now",
 "mi_netdate": "Fetch network date", "mi_check": "Check connection",
 "mi_en": "English", "mi_es": "Español",
 "mi_about": "About", "mi_guide": "Quick guide", "mi_build": "Build .exe instructions",
 "tb_lang": "Language:", "tb_parse": "Parse input", "tb_validate": "Validate", "tb_pdf": "Export PDF",
 "tab_input": "1. Input && Details", "tab_traverse": "2. Traverse && Results", "tab_sketch": "3. Sketch",
 "tab_preview": "4. Document preview", "tab_network": "5. Network", "tab_settings": "6. Settings",
 "in_hint": "Paste ANY survey text: garbled OCR narrations, tables, bearings (15+ notations), word-numbers, azimuths, gons, coordinates, UTM, lat/lon, JSON/GeoJSON. Auto-detected.",
 "in_parse": "Detect && parse", "in_file": "Load file…", "in_paste": "Paste", "in_clear": "Clear",
 "in_mode": "Input mode:", "mode_auto": "Auto-detect", "mode_table": "Traverse table",
 "mode_narr": "Narrative text", "mode_az": "Distance + azimuth", "mode_ne": "Coordinates N,E",
 "mode_en": "Coordinates E,N", "mode_json": "JSON / GeoJSON", "in_detected": "Detected: {kind}  ({conf}%)",
 "in_report": "Parse report", "lot_block": "Lot / block:", "b_smartfix": "Smart fixes",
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
 "n_elev": "Elevation", "n_elevbtn": "Fetch elevation for lat/lon",
 "n_lib": "PDF engine", "n_libbtn": "Check fpdf2 version online", "n_hook": "Webhook delivery",
 "n_url": "Endpoint URL:", "n_token": "Bearer token (optional):", "n_test": "Send test ping",
 "n_upload": "Upload last exported PDF",
 "n_note": "Privacy: place text goes to Nominatim; the PDF engine is fetched from PyPI only if missing; uploads go only to the URL you set. Everything else works offline.",
 "st_online": "Online", "st_offline": "Offline", "st_unknown": "Unknown", "st_checking": "Checking…",
 "f_opts": "Options", "o_tol": "Closure tolerance 1:", "o_vara": "Vara length (m):",
 "o_n0": "Start North:", "o_e0": "Start East:", "o_dec": "Decimals:",
 "o_angle": "Angle unit:", "au_deg": "Degrees (360)", "au_gon": "Gons / grads (400)",
 "o_unit": "Assume unit for bare distances:", "u_m": "Meters", "u_ft": "Feet", "u_vara": "Varas",
 "o_pdfengine": "PDF engine:", "pe_auto": "Auto (fpdf2, else built-in)",
 "pe_fpdf": "fpdf2 only", "pe_mini": "Built-in only",
 "b_installpdf": "Install fpdf2 now", "pdf_ok": "fpdf2 ready: {v}",
 "pdf_missing": "fpdf2 not installed (built-in writer available)",
 "o_autoparse": "Auto-parse after paste / file load", "o_autopreview": "Live document preview",
 "o_openafter": "Open file after export", "o_autosave": "Restore session on startup",
 "o_save": "Save settings", "o_reset": "Reset defaults", "o_folder": "Open data folder",
 "o_datafolder": "Data folder: {path}", "ready": "Ready.", "msg_busy": "A task is already running; please wait.",
 "msg_parsed": "Parsed {n} sides ({kind}, {conf}%). Metadata auto-filled where found.",
 "msg_none": "No usable survey data found. Check the quick guide for supported formats.",
 "msg_exported": "Exported: {path}", "msg_exporterr": "Export failed: {e}",
 "msg_needsides": "At least 3 sides are required to compute an area and export.",
 "msg_missing": "Missing fields: {fields}",
 "msg_closure": "Closure precision 1:{prec} is below the tolerance 1:{tol}.",
 "msg_inter": "The polygon self-intersects ({n} crossing(s)).",
 "msg_areadiff": "Manual area differs from computed area by {d}%.",
 "msg_validok": "Validation passed. Closure 1:{prec}, area {area} m².",
 "msg_askcontinue": "Issues were found:\n{issues}\nContinue anyway?",
 "msg_saved": "Project saved: {path}", "msg_loaded": "Project loaded: {path}",
 "msg_new": "New project created.", "msg_cleared": "Cleared.", "msg_copied": "Document copied to clipboard.",
 "msg_netok": "Connection OK ({host}).", "msg_netfail": "Network error: {e}",
 "msg_geonone": "No results for that place.",
 "msg_geoapplied": "Location applied: {place} (lat {lat}, lon {lon}). UTM zone {zone}{hem}.",
 "msg_timeok": "Network date applied: {date}", "msg_timefail": "Could not fetch network time: {e}",
 "msg_elevok": "Elevation: {elev} m", "msg_elevfail": "Elevation lookup failed: {e}",
 "msg_libok": "fpdf2 installed: {cur} · latest on PyPI: {latest}", "msg_libfail": "Version check failed: {e}",
 "msg_hookok": "Webhook test OK — HTTP {code}. {body}", "msg_hookfail": "Webhook test failed: {e}",
 "msg_nopdf": "Export a PDF first, then upload it.", "msg_uploadok": "PDF uploaded — HTTP {code}. {body}",
 "msg_uploadfail": "Upload failed: {e}", "msg_settsaved": "Settings saved.",
 "msg_setreset": "Settings reset to defaults.",
 "msg_adj": "Bowditch adjustment applied. Closure {before} m → {after} m.",
 "msg_adjnone": "Closure is already within numerical precision; nothing to adjust.",
 "msg_confirmnew": "Discard the current project and start a new one?",
 "msg_confirmclear": "Remove all traverse sides?",
 "msg_installing": "Installing PDF engine…", "msg_installok": "PDF engine ready: {r}",
 "msg_installfail": "Auto-install failed ({e}). Using the built-in PDF writer.",
 "msg_usingmini": "Exported with the built-in PDF writer.",
 "msg_batch_none": "Only one lot block is loaded; nothing to batch.",
 "msg_batch_dir": "Choose a folder for the batch PDFs",
 "msg_batch_done": "Batch finished: {n} PDF(s) written. {e}",
 "st_title": "Engine self-test", "st_run": "Running garbled samples…",
 "st_head": "Sample            Sides    Area m²      Precision    Result",
 "msg_err": "Error", "msg_info": "Information", "msg_warn": "Warning", "msg_ok": "Done",
 "msg_badbearing": "Invalid bearing. Use N/S d°m's\" E/W, words, or an azimuth 0–360.",
 "msg_baddist": "Invalid distance. Use a positive number.", "msg_selectside": "Select a side in the table first.",
 "sf_title": "Smart closure repair", "sf_hint": "Candidate fixes that reduce linear misclosure. Review, then apply.",
 "sf_computing": "Searching for closure fixes…", "sf_fail": "Repair search failed: {e}",
 "sf_side": "Side", "sf_change": "Change", "sf_before": "Closure before", "sf_after": "Closure after",
 "sf_apply": "Apply selected", "sf_applyall": "Apply all", "sf_close": "Close",
 "sf_none": "No improving single-step fixes found. Closure may already be optimal.",
 "sf_applied": "Applied {n} fix(es). Closure now {err} m.",
 "sf_closing": "Add closing side", "sf_closingnone": "Polygon already closes; no closing side needed.",
 "fix_ns": "Flip N↔S quadrant", "fix_ew": "Flip E↔W quadrant", "fix_rev": "Reverse bearing 180°",
 "fix_d10": "Distance ×10 (decimal shift)", "fix_dd10": "Distance ÷10 (decimal shift)",
 "fix_digit": "OCR digit fix on distance", "fix_swap": "Swap distances with next side",
 "note_units_conv": "Converted distances from {unit} to meters.",
 "note_gons": "Converted gons/grads to degrees.",
 "note_words_num": "Converted spelled-out numbers to digits.",
 "note_gaz_fix": "Gazetteer repair: {old} → {new}.",
 "note_dept_infer": "Department inferred from municipality: {dept}.",
 "note_cardinal_assign": "Assigned cardinal-boundary neighbor ({card}).",
 "note_curve_approx": "Curve approximated by {n} chord segments.",
 "note_curve_skip": "A curve lacked radius/arc data or a preceding tangent; skipped.",
 "note_closing_added": "Added computed closing side to point of beginning.",
 "note_dup_removed": "Removed duplicate consecutive side.",
 "note_latlon_proj": "Projected lat/lon to local meters (equirectangular).",
 "note_utm_detect": "Detected UTM-like coordinates; swapped to N,E.",
 "note_block_split": "Document contains {n} lot blocks; selected the largest.",
 "note_area_conv": "Converted area from {unit} to m².",
 "note_vara_inferred": "Vara length inferred from the m²/v² pair: {v} m (applied).",
 "note_geojson": "Imported GeoJSON polygon.",
 "warn_skipped": "{n} bearing(s) had no usable distance and were skipped.",
 "warn_renumbered": "Side labels were renumbered sequentially.",
 "warn_none": "No usable survey data found.",
 "rep_kind": "Detected: {kind}  (confidence {conf}%)", "rep_sides": "Sides parsed: {n}",
 "rep_notes": "Notes:", "rep_warn": "Warnings:", "rep_clean": "No issues detected.",
 "rep_area_check": "Stated area {a} m² vs computed {b} m² → deviation {d}%.",
 "about_title": "About", "guide_title": "Quick guide", "build_title": "Build a standalone .exe",
 "about_text": "Cadastral Converter {ver}\nGarbled-text understanding + municipal cadastral documents:\nplan sheet with scaled polygon sketch, traverse table,\nclosure/area verification and narrative with numbers spelled out.\nPDF: fpdf2, auto-installed on demand; a built-in writer\nkeeps export working offline and inside a frozen .exe.\nPDF text import uses a built-in extractor (PyMuPDF optional).\nNetwork: geocoding, date, elevation, version check, webhook.",
 "guide_text": "SUPPORTED INPUTS (auto-detected)\n1) Garbled OCR narrations and traverse tables, any column\n   order, station/target pairs, several sides per line.\n2) Metes & bounds, Spanish or English, word-numbers,\n   curves (radius/arc/delta/chord), point of beginning.\n3) Bearings: N45°30'15\"E · N45-30-15E · N 45 30 15 E ·\n   45°30'15\"NE · N453015E · Norte cuarenta y cinco grados Este ·\n   AZ 123.45 · 200 gon.  Marks °, º, ª and * are accepted.\n4) Distance + azimuth per line.\n5) Coordinates N,E / E,N / UTM / lat,lon (auto-projected).\n6) JSON / GeoJSON projects with flexible keys.\nUnits: m, feet, varas, chains, links, yards.\nAreas: m², v², ha, manzanas, acres, tareas, caballerías.\nWORKFLOW\nPaste → Parse → read the report → Smart fixes if needed →\nedit sides/metadata → Preview → Export.\nImport: TXT, CSV, JSON, DAT, PDF, DOCX, DXF, images (OCR).",
 "build_text": "Build a single-file Windows executable:\n1) pip install pyinstaller\n2) pyinstaller --onefile --noconsole --name CadastralConverter cadastral_converter.py\n3) The .exe is in the dist folder.\nfpdf2 does not need to be installed first: the app fetches it\non first PDF export into %APPDATA%/CadastralConverter/vendor.\nIf it is installed before building, PyInstaller bundles it.\nWithout network the built-in PDF writer is used automatically.\nSettings, session and crash.log live in the same data folder.",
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
 "mi_geojson": "GeoJSON — Polígono SIG",
 "mi_exit": "Salir", "mi_paste": "Pegar entrada del portapapeles", "mi_copy": "Copiar documento al portapapeles",
 "mi_clear": "Limpiar todo",
 "mi_g1": "Narrativa ES ilegible — Lote 26 Copantillo",
 "mi_g2": "Narrativa ES ilegible — Lote 27 La Cortina",
 "mi_g3": "Metes & bounds EN ilegible — pies + cardinales",
 "mi_g4": "Mixto ilegible — rumbo en palabras, compacto, gons",
 "mi_g5": "Multi-lote ilegible — dos bloques",
 "mi_g6": "Curva ilegible — varas + radio/arco",
 "mi_parse": "Detectar y analizar entrada", "mi_validate": "Validar proyecto",
 "mi_bowditch": "Ajustar cierre (Bowditch)", "mi_smart": "Reparación inteligente de cierre",
 "mi_closing": "Inferir lado de cierre faltante", "mi_selftest": "Autoprueba del motor",
 "mi_batch": "Exportar todos los bloques de lote (PDF)", "mi_installpdf": "Instalar motor PDF ahora",
 "mi_netdate": "Obtener fecha de red", "mi_check": "Verificar conexión",
 "mi_en": "English", "mi_es": "Español",
 "mi_about": "Acerca de", "mi_guide": "Guía rápida", "mi_build": "Instrucciones para crear .exe",
 "tb_lang": "Idioma:", "tb_parse": "Analizar entrada", "tb_validate": "Validar", "tb_pdf": "Exportar PDF",
 "tab_input": "1. Entrada y Detalles", "tab_traverse": "2. Poligonal y Resultados", "tab_sketch": "3. Croquis",
 "tab_preview": "4. Vista del documento", "tab_network": "5. Red", "tab_settings": "6. Ajustes",
 "in_hint": "Pegue CUALQUIER texto: narrativas OCR ilegibles, tablas, rumbos (15+ notaciones), números en palabras, azimuts, gons, coordenadas, UTM, lat/lon, JSON/GeoJSON. Detección automática.",
 "in_parse": "Detectar y analizar", "in_file": "Cargar archivo…", "in_paste": "Pegar", "in_clear": "Limpiar",
 "in_mode": "Modo de entrada:", "mode_auto": "Detección automática", "mode_table": "Tabla de poligonal",
 "mode_narr": "Texto narrativo", "mode_az": "Distancia + azimut", "mode_ne": "Coordenadas N,E",
 "mode_en": "Coordenadas E,N", "mode_json": "JSON / GeoJSON", "in_detected": "Detectado: {kind}  ({conf}%)",
 "in_report": "Informe de análisis", "lot_block": "Lote / bloque:", "b_smartfix": "Correcciones inteligentes",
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
 "n_elev": "Elevación", "n_elevbtn": "Obtener elevación para lat/lon",
 "n_lib": "Motor PDF", "n_libbtn": "Verificar versión de fpdf2 en línea", "n_hook": "Entrega por webhook",
 "n_url": "URL del endpoint:", "n_token": "Token Bearer (opcional):", "n_test": "Enviar ping de prueba",
 "n_upload": "Subir el último PDF exportado",
 "n_note": "Privacidad: el texto del lugar va a Nominatim; el motor PDF se descarga de PyPI solo si falta; las subidas van solo a la URL que usted configure. Todo lo demás funciona sin conexión.",
 "st_online": "En línea", "st_offline": "Sin conexión", "st_unknown": "Desconocido", "st_checking": "Verificando…",
 "f_opts": "Opciones", "o_tol": "Tolerancia de cierre 1:", "o_vara": "Longitud de vara (m):",
 "o_n0": "Norte inicial:", "o_e0": "Este inicial:", "o_dec": "Decimales:",
 "o_angle": "Unidad angular:", "au_deg": "Grados (360)", "au_gon": "Gons / gradianes (400)",
 "o_unit": "Unidad para distancias sin unidad:", "u_m": "Metros", "u_ft": "Pies", "u_vara": "Varas",
 "o_pdfengine": "Motor PDF:", "pe_auto": "Automático (fpdf2 o integrado)",
 "pe_fpdf": "Solo fpdf2", "pe_mini": "Solo integrado",
 "b_installpdf": "Instalar fpdf2 ahora", "pdf_ok": "fpdf2 listo: {v}",
 "pdf_missing": "fpdf2 no instalado (escritor integrado disponible)",
 "o_autoparse": "Analizar automáticamente tras pegar / cargar", "o_autopreview": "Vista previa en vivo",
 "o_openafter": "Abrir archivo tras exportar", "o_autosave": "Restaurar sesión al iniciar",
 "o_save": "Guardar ajustes", "o_reset": "Restaurar predeterminados", "o_folder": "Abrir carpeta de datos",
 "o_datafolder": "Carpeta de datos: {path}", "ready": "Listo.", "msg_busy": "Ya hay una tarea en curso; espere por favor.",
 "msg_parsed": "Se analizaron {n} lados ({kind}, {conf}%). Metadatos completados donde se encontraron.",
 "msg_none": "No se encontraron datos topográficos utilizables. Consulte la guía rápida.",
 "msg_exported": "Exportado: {path}", "msg_exporterr": "Error al exportar: {e}",
 "msg_needsides": "Se requieren al menos 3 lados para calcular el área y exportar.",
 "msg_missing": "Campos faltantes: {fields}",
 "msg_closure": "La precisión de cierre 1:{prec} es inferior a la tolerancia 1:{tol}.",
 "msg_inter": "El polígono se auto-interseca ({n} cruce(s)).",
 "msg_areadiff": "El área manual difiere del área calculada en {d}%.",
 "msg_validok": "Validación aprobada. Cierre 1:{prec}, área {area} m².",
 "msg_askcontinue": "Se encontraron problemas:\n{issues}\n¿Continuar de todos modos?",
 "msg_saved": "Proyecto guardado: {path}", "msg_loaded": "Proyecto cargado: {path}",
 "msg_new": "Nuevo proyecto creado.", "msg_cleared": "Limpio.", "msg_copied": "Documento copiado al portapapeles.",
 "msg_netok": "Conexión OK ({host}).", "msg_netfail": "Error de red: {e}",
 "msg_geonone": "Sin resultados para ese lugar.",
 "msg_geoapplied": "Ubicación aplicada: {place} (lat {lat}, lon {lon}). Zona UTM {zone}{hem}.",
 "msg_timeok": "Fecha de red aplicada: {date}", "msg_timefail": "No se pudo obtener la hora de red: {e}",
 "msg_elevok": "Elevación: {elev} m", "msg_elevfail": "Falló la consulta de elevación: {e}",
 "msg_libok": "fpdf2 instalado: {cur} · último en PyPI: {latest}", "msg_libfail": "Falló la verificación de versión: {e}",
 "msg_hookok": "Prueba de webhook OK — HTTP {code}. {body}", "msg_hookfail": "Falló la prueba de webhook: {e}",
 "msg_nopdf": "Exporte primero un PDF y luego súbalo.", "msg_uploadok": "PDF subido — HTTP {code}. {body}",
 "msg_uploadfail": "Falló la subida: {e}", "msg_settsaved": "Ajustes guardados.",
 "msg_setreset": "Ajustes restaurados.",
 "msg_adj": "Ajuste Bowditch aplicado. Cierre {before} m → {after} m.",
 "msg_adjnone": "El cierre ya está dentro de la precisión numérica; nada que ajustar.",
 "msg_confirmnew": "¿Descartar el proyecto actual y crear uno nuevo?",
 "msg_confirmclear": "¿Eliminar todos los lados de la poligonal?",
 "msg_installing": "Instalando motor PDF…", "msg_installok": "Motor PDF listo: {r}",
 "msg_installfail": "Falló la instalación automática ({e}). Se usará el escritor PDF integrado.",
 "msg_usingmini": "Exportado con el escritor PDF integrado.",
 "msg_batch_none": "Solo hay un bloque de lote cargado; nada que exportar en lote.",
 "msg_batch_dir": "Elija la carpeta para los PDF del lote",
 "msg_batch_done": "Lote terminado: {n} PDF(s) escritos. {e}",
 "st_title": "Autoprueba del motor", "st_run": "Ejecutando ejemplos ilegibles…",
 "st_head": "Ejemplo           Lados    Área m²      Precisión    Resultado",
 "msg_err": "Error", "msg_info": "Información", "msg_warn": "Advertencia", "msg_ok": "Listo",
 "msg_badbearing": "Rumbo inválido. Use N/S d°m's\" E/W, palabras, o un azimut 0–360.",
 "msg_baddist": "Distancia inválida. Use un número positivo.", "msg_selectside": "Seleccione primero un lado de la tabla.",
 "sf_title": "Reparación inteligente de cierre", "sf_hint": "Correcciones candidatas que reducen el error de cierre. Revise y aplique.",
 "sf_computing": "Buscando correcciones de cierre…", "sf_fail": "Falló la búsqueda de correcciones: {e}",
 "sf_side": "Lado", "sf_change": "Cambio", "sf_before": "Cierre antes", "sf_after": "Cierre después",
 "sf_apply": "Aplicar selección", "sf_applyall": "Aplicar todo", "sf_close": "Cerrar",
 "sf_none": "No se encontraron correcciones de un paso que mejoren. El cierre puede ya ser óptimo.",
 "sf_applied": "Se aplicaron {n} corrección(es). Cierre ahora {err} m.",
 "sf_closing": "Agregar lado de cierre", "sf_closingnone": "El polígono ya cierra; no se necesita lado de cierre.",
 "fix_ns": "Invertir cuadrante N↔S", "fix_ew": "Invertir cuadrante E↔W", "fix_rev": "Invertir rumbo 180°",
 "fix_d10": "Distancia ×10 (corrimiento decimal)", "fix_dd10": "Distancia ÷10 (corrimiento decimal)",
 "fix_digit": "Corrección de dígito OCR en distancia", "fix_swap": "Intercambiar distancias con el siguiente lado",
 "note_units_conv": "Distancias convertidas de {unit} a metros.",
 "note_gons": "Gons/gradianes convertidos a grados.",
 "note_words_num": "Números en palabras convertidos a dígitos.",
 "note_gaz_fix": "Reparación de gazetteer: {old} → {new}.",
 "note_dept_infer": "Departamento inferido del municipio: {dept}.",
 "note_cardinal_assign": "Colindante cardinal asignado ({card}).",
 "note_curve_approx": "Curva aproximada por {n} cuerdas.",
 "note_curve_skip": "Una curva no tenía radio/arco o tangente previa; omitida.",
 "note_closing_added": "Se agregó el lado de cierre calculado al punto de inicio.",
 "note_dup_removed": "Se eliminó un lado consecutivo duplicado.",
 "note_latlon_proj": "Lat/lon proyectado a metros locales (equirrectangular).",
 "note_utm_detect": "Coordenadas tipo UTM detectadas; intercambiadas a N,E.",
 "note_block_split": "El documento contiene {n} bloques de lote; se seleccionó el mayor.",
 "note_area_conv": "Área convertida de {unit} a m².",
 "note_vara_inferred": "Longitud de vara inferida del par m²/v²: {v} m (aplicada).",
 "note_geojson": "Polígono GeoJSON importado.",
 "warn_skipped": "{n} rumbo(s) sin distancia utilizable fueron omitidos.",
 "warn_renumbered": "Los lados fueron renumerados secuencialmente.",
 "warn_none": "No se encontraron datos topográficos utilizables.",
 "rep_kind": "Detectado: {kind}  (confianza {conf}%)", "rep_sides": "Lados analizados: {n}",
 "rep_notes": "Notas:", "rep_warn": "Advertencias:", "rep_clean": "Sin problemas detectados.",
 "rep_area_check": "Área declarada {a} m² vs calculada {b} m² → desviación {d}%.",
 "about_title": "Acerca de", "guide_title": "Guía rápida", "build_title": "Crear un .exe independiente",
 "about_text": "Conversor Catastral {ver}\nComprensión de texto ilegible + documentos catastrales\nmunicipales: plano con croquis a escala, tabla de poligonal,\nverificación de cierre y área, y narrativa con números en palabras.\nPDF: fpdf2, autoinstalado cuando se necesita; un escritor\nintegrado mantiene la exportación sin conexión y dentro del .exe.\nLa importación de PDF usa un extractor integrado (PyMuPDF opcional).\nRed: geocodificación, fecha, elevación, versión, webhook.",
 "guide_text": "ENTRADAS SOPORTADAS (detección automática)\n1) Narrativas OCR ilegibles y tablas de poligonal, cualquier\n   orden de columnas, pares estación/visado, varios lados por línea.\n2) Metes & bounds, español o inglés, números en palabras,\n   curvas (radio/arco/delta/cuerda), punto de inicio.\n3) Rumbos: N45°30'15\"E · N45-30-15E · N 45 30 15 E ·\n   45°30'15\"NE · N453015E · Norte cuarenta y cinco grados Este ·\n   AZ 123.45 · 200 gon.  Se aceptan marcas °, º, ª y *.\n4) Distancia + azimut por línea.\n5) Coordenadas N,E / E,N / UTM / lat,lon (proyectadas).\n6) Proyectos JSON / GeoJSON con claves flexibles.\nUnidades: m, pies, varas, cadenas, links, yardas.\nÁreas: m², v², ha, manzanas, acres, tareas, caballerías.\nFLUJO\nPegar → Analizar → leer el informe → Correcciones inteligentes →\neditar lados/metadatos → Vista previa → Exportar.\nImportar: TXT, CSV, JSON, DAT, PDF, DOCX, DXF, imágenes (OCR).",
 "build_text": "Crear un ejecutable de Windows de un solo archivo:\n1) pip install pyinstaller\n2) pyinstaller --onefile --noconsole --name CadastralConverter cadastral_converter.py\n3) El .exe queda en la carpeta dist.\nNo hace falta instalar fpdf2 antes: la app lo descarga en la\nprimera exportación a %APPDATA%/CadastralConverter/vendor.\nSi se instala antes de compilar, PyInstaller lo incluye.\nSin red se usa automáticamente el escritor PDF integrado.\nAjustes, sesión y crash.log viven en la misma carpeta de datos.",
 "lang_en": "English", "lang_es": "Español",
 "kind_table": "tabla de poligonal", "kind_narrative": "narrativa", "kind_coords_ne": "coordenadas N,E",
 "kind_coords_en": "coordenadas E,N", "kind_azimuth": "distancia + azimut", "kind_json": "proyecto JSON",
 "kind_unknown": "desconocido"}}

META_KEYS = ["lot_num", "lot_name", "owner", "muni", "depto", "country", "reference",
    "streets", "total_lots", "area_m2", "area_v2", "title", "surveyor", "lic_body",
    "lic_no", "equip", "scale", "sheet", "date", "lat0", "lon0"]
MODE_KEYS = ["auto", "table", "narrative", "azimuth", "coords_ne", "coords_en", "json"]
MODE_TR = ["mode_auto", "mode_table", "mode_narr", "mode_az", "mode_ne", "mode_en", "mode_json"]
STYLE_KEYS = ["narrative", "plan", "complete"]
STYLE_TR = ["st_narr", "st_plan", "st_full"]
DL_KEYS = ["auto", "es", "en"]; DL_TR = ["dl_auto", "dl_es", "dl_en"]
ANGLE_KEYS = ["deg", "gons"]; ANGLE_TR = ["au_deg", "au_gon"]
UNIT_KEYS = ["m", "ft", "vara"]; UNIT_TR = ["u_m", "u_ft", "u_vara"]
ENG_KEYS = ["auto", "fpdf2", "mini"]; ENG_TR = ["pe_auto", "pe_fpdf", "pe_mini"]
EX_KEYS = ["g1", "g2", "g3", "g4", "g5", "g6"]

def default_settings():
    return {"lang": "en", "doc_lang": "es", "style": "complete", "tol": 5000,
            "vara": VARA_DEFAULT, "n0": 1000.0, "e0": 1000.0, "dec": 2,
            "angle_unit": "deg", "assume_unit": "m", "pdf_engine": "auto",
            "autoparse": True, "autopreview": True, "openafter": True,
            "autosave": True, "hook_url": "", "hook_token": "", "geo": ""}

def _http(url, data=None, headers=None, timeout=8):
    import urllib.request
    h = {"User-Agent": "CadastralConverter/2.1 (tkinter desktop app)"}
    if headers:
        h.update(headers)
    req = urllib.request.Request(url, data=data, headers=h)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.status, r.read()

class App:
    def __init__(self, root):
        self.root = root
        self.reg = []; self.q = queue.Queue(); self._cbs = {}; self.busy = set()
        self.sides = []; self.comp = None; self.last_pdf = None; self.project_path = None
        self.geo_results = []; self.net_state = "unknown"
        self._pv_job = None; self._parsing = False; self._drag = None
        self.blocks = [("1", "")]; self.report = {}
        self.data_dir = data_dir()
        self.settings = default_settings(); self._load_settings()
        self.lang = self.settings.get("lang", "en")
        if self.lang not in ("en", "es"):
            self.lang = "en"
        self.mode_key = "auto"
        self.style_key = self.settings.get("style", "complete")
        if self.style_key not in STYLE_KEYS:
            self.style_key = "complete"
        self.doclang_key = self.settings.get("doc_lang", "es")
        if self.doclang_key not in DL_KEYS:
            self.doclang_key = "es"
        self.angle_key = self.settings.get("angle_unit", "deg")
        if self.angle_key not in ANGLE_KEYS:
            self.angle_key = "deg"
        self.unit_key = self.settings.get("assume_unit", "m")
        if self.unit_key not in UNIT_KEYS:
            self.unit_key = "m"
        self.eng_key = self.settings.get("pdf_engine", "auto")
        if self.eng_key not in ENG_KEYS:
            self.eng_key = "auto"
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
        except Exception:
            pass
        self._build(); self._binds(); self.retranslate()
        if not (self.settings["autosave"] and self._restore_session()):
            self.load_example("g1", silent=True)
        self.root.after(80, self._poll)
        self.root.after(400, self.check_conn)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def tr(self, key, **kw):
        s = LANG[self.lang].get(key, LANG["en"].get(key, key))
        try:
            return s.format(**kw) if kw else s
        except Exception:
            return s

    def lab(self, parent, key, **kw):
        w = tk.Label(parent, text=self.tr(key), **kw); self.reg.append((w, key)); return w

    def btn(self, parent, key, cmd, **kw):
        w = tk.Button(parent, text=self.tr(key), command=cmd, **kw); self.reg.append((w, key)); return w

    def _defaults(self):
        d = {"country": "Honduras", "title": "Ing. Civil", "lic_body": "C.I.C.H.",
             "scale": "1000", "total_lots": "1", "date": datetime.date.today().isoformat()}
        for k in META_KEYS:
            self.vars[k].set(d.get(k, ""))

    def get_meta(self):
        m = {k: self.vars[k].get().strip() for k in META_KEYS}
        m["streets"] = [s.strip() for s in m.get("streets", "").split(",") if s.strip()]
        return m

    def apply_meta(self, d):
        for k in META_KEYS:
            if k in d and d[k]:
                v = d[k]
                if k == "streets" and isinstance(v, list):
                    v = ", ".join(v)
                self.vars[k].set(str(v))

    def opt_float(self, key, default):
        try:
            return float(self.ov[key].get().replace(",", "."))
        except Exception:
            return default

    def opt_int(self, key, default):
        try:
            return int(float(self.ov[key].get()))
        except Exception:
            return default

    def parse_opts(self):
        return {"vara": self.opt_float("vara", VARA_DEFAULT),
                "n0": self.opt_float("n0", 1000.0), "e0": self.opt_float("e0", 1000.0),
                "angle_unit": self.angle_key, "assume_unit": self.unit_key}

    def doc_lang(self):
        return self.lang if self.doclang_key == "auto" else self.doclang_key

    def status(self, msg):
        self.status_lbl.config(text=msg)

    def _build(self):
        self.root.title(self.tr("app_title"))
        self.root.geometry(self.settings.get("geo") or "1240x820")
        self.root.minsize(1020, 680)
        tb = tk.Frame(self.root); tb.pack(fill="x")
        self.lab(tb, "tb_lang").pack(side="left", padx=(6, 2), pady=4)
        self.lang_cb = ttk.Combobox(tb, state="readonly", width=10,
                                    values=[self.tr("lang_en"), self.tr("lang_es")])
        self.lang_cb.current(0 if self.lang == "en" else 1)
        self.lang_cb.pack(side="left", padx=2)
        self.lang_cb.bind("<<ComboboxSelected>>", lambda e: self.set_language("en" if self.lang_cb.current() == 0 else "es"))
        self.btn(tb, "tb_parse", self.do_parse).pack(side="left", padx=6)
        self.btn(tb, "tb_validate", self.validate).pack(side="left", padx=2)
        self.btn(tb, "b_smartfix", self.open_smartfix).pack(side="left", padx=2)
        self.btn(tb, "tb_pdf", lambda: self.export_pdf(self.style_key)).pack(side="left", padx=2)
        self.nb = ttk.Notebook(self.root); self.nb.pack(fill="both", expand=True)
        self.tab1 = tk.Frame(self.nb); self.tab2 = tk.Frame(self.nb); self.tab3 = tk.Frame(self.nb)
        self.tab4 = tk.Frame(self.nb); self.tab5 = tk.Frame(self.nb); self.tab6 = tk.Frame(self.nb)
        for f in (self.tab1, self.tab2, self.tab3, self.tab4, self.tab5, self.tab6):
            self.nb.add(f, text="")
        self._build_input(); self._build_traverse(); self._build_sketch()
        self._build_preview(); self._build_network(); self._build_settings()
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
        pw.add(left, minsize=400); pw.add(right, minsize=440)
        self.lab(left, "in_hint", wraplength=440, justify="left").pack(fill="x", padx=6, pady=(6, 2))
        row = tk.Frame(left); row.pack(fill="x", padx=6)
        self.lab(row, "in_mode").pack(side="left")
        self.mode_cb = ttk.Combobox(row, state="readonly", width=22, values=[self.tr(k) for k in MODE_TR])
        self.mode_cb.current(0); self.mode_cb.pack(side="left", padx=4)
        self.mode_cb.bind("<<ComboboxSelected>>", lambda e: setattr(self, "mode_key", MODE_KEYS[self.mode_cb.current()]))
        self.lab(row, "lot_block").pack(side="left", padx=(8, 0))
        self.lot_cb = ttk.Combobox(row, state="readonly", width=16, values=["1"])
        self.lot_cb.current(0); self.lot_cb.pack(side="left", padx=2)
        self.lot_cb.bind("<<ComboboxSelected>>", self._on_lot)
        tf = tk.Frame(left); tf.pack(fill="both", expand=True, padx=6, pady=4)
        self.input = tk.Text(tf, wrap="none", undo=True, font="TkFixedFont", height=12)
        ys = tk.Scrollbar(tf, command=self.input.yview); xs = tk.Scrollbar(tf, orient="horizontal", command=self.input.xview)
        self.input.config(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side="right", fill="y"); xs.pack(side="bottom", fill="x")
        self.input.pack(side="left", fill="both", expand=True)
        br = tk.Frame(left); br.pack(fill="x", padx=6, pady=(0, 4))
        self.btn(br, "in_parse", self.do_parse).pack(side="left")
        self.btn(br, "in_file", self.import_file).pack(side="left", padx=4)
        self.btn(br, "in_paste", self.paste_input).pack(side="left")
        self.btn(br, "in_clear", lambda: self.input.delete("1.0", "end")).pack(side="left", padx=4)
        self.det_lbl = tk.Label(left, text="", anchor="w"); self.det_lbl.pack(fill="x", padx=6)
        rf = tk.LabelFrame(left, text=self.tr("in_report")); self.reg.append((rf, "in_report"))
        rf.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.report_txt = scrolledtext.ScrolledText(rf, wrap="word", font="TkFixedFont", height=7, state="disabled")
        self.report_txt.pack(fill="both", expand=True, padx=4, pady=4)
        fp = tk.LabelFrame(right, text=self.tr("f_prop")); self.reg.append((fp, "f_prop"))
        fp.pack(fill="x", padx=6, pady=(6, 2))
        self._grid_pairs(fp, [("p_num", "lot_num"), ("p_name", "lot_name"), ("p_owner", "owner"),
                              ("p_muni", "muni"), ("p_depto", "depto"), ("p_country", "country"),
                              ("p_ref", "reference"), ("p_streets", "streets"), ("p_lots", "total_lots"),
                              ("p_m2", "area_m2"), ("p_v2", "area_v2")])
        self.lab(fp, "p_hint", wraplength=420, justify="left").grid(row=6, column=0, columnspan=4, sticky="w", padx=4, pady=(0, 4))
        fs = tk.LabelFrame(right, text=self.tr("f_surv")); self.reg.append((fs, "f_surv"))
        fs.pack(fill="x", padx=6, pady=2)
        self._grid_pairs(fs, [("s_title", "title"), ("s_name", "surveyor"), ("s_body", "lic_body"),
                              ("s_no", "lic_no"), ("s_equip", "equip"), ("s_scale", "scale"),
                              ("s_sheet", "sheet"), ("s_date", "date")])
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
        for c, w in zip(cols, (55, 130, 80, 80, 80, 95, 95, 220)):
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
        for i, k in enumerate(["m_sides", "m_per", "m_area", "m_v2", "m_close", "m_prec", "m_tol", "m_inter"]):
            r, c = divmod(i, 2)
            l = tk.Label(mf, text=self.tr(k)); l.grid(row=r, column=c * 2, sticky="w", padx=6, pady=2)
            if k != "m_tol":
                self.reg.append((l, k))
            else:
                self.tol_lbl = l
            v = tk.Label(mf, text="—", anchor="w"); v.grid(row=r, column=c * 2 + 1, sticky="w", padx=6)
            self.mv[k] = v
        self.btn(mf, "b_bowditch", self.do_bowditch).grid(row=4, column=0, columnspan=2, sticky="w", padx=6, pady=4)
        self.btn(mf, "b_smartfix", self.open_smartfix).grid(row=4, column=2, columnspan=2, sticky="w", padx=6, pady=4)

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
        fe = tk.LabelFrame(left, text=self.tr("n_elev")); self.reg.append((fe, "n_elev"))
        fe.pack(fill="x", pady=6)
        self.btn(fe, "n_elevbtn", self.fetch_elev).pack(side="left", padx=4, pady=4)
        fl = tk.LabelFrame(right, text=self.tr("n_lib")); self.reg.append((fl, "n_lib"))
        fl.pack(fill="x")
        self.btn(fl, "n_libbtn", self.lib_check).pack(side="left", padx=4, pady=4)
        self.btn(fl, "b_installpdf", self.install_pdf).pack(side="left", padx=4, pady=4)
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
        for i, (lk, vk) in enumerate([("o_tol", "tol"), ("o_vara", "vara"), ("o_n0", "n0"),
                                      ("o_e0", "e0"), ("o_dec", "dec")]):
            self.lab(f, lk).grid(row=i, column=0, sticky="w", padx=6, pady=3)
            tk.Entry(f, textvariable=self.ov[vk], width=14).grid(row=i, column=1, sticky="w", padx=6)
        self.lab(f, "o_angle").grid(row=5, column=0, sticky="w", padx=6, pady=3)
        self.angle_cb = ttk.Combobox(f, state="readonly", width=24, values=[self.tr(k) for k in ANGLE_TR])
        self.angle_cb.current(ANGLE_KEYS.index(self.angle_key)); self.angle_cb.grid(row=5, column=1, sticky="w", padx=6)
        self.angle_cb.bind("<<ComboboxSelected>>", lambda e: setattr(self, "angle_key", ANGLE_KEYS[self.angle_cb.current()]))
        self.lab(f, "o_unit").grid(row=6, column=0, sticky="w", padx=6, pady=3)
        self.unit_cb = ttk.Combobox(f, state="readonly", width=24, values=[self.tr(k) for k in UNIT_TR])
        self.unit_cb.current(UNIT_KEYS.index(self.unit_key)); self.unit_cb.grid(row=6, column=1, sticky="w", padx=6)
        self.unit_cb.bind("<<ComboboxSelected>>", lambda e: setattr(self, "unit_key", UNIT_KEYS[self.unit_cb.current()]))
        self.lab(f, "o_pdfengine").grid(row=7, column=0, sticky="w", padx=6, pady=3)
        self.eng_cb = ttk.Combobox(f, state="readonly", width=24, values=[self.tr(k) for k in ENG_TR])
        self.eng_cb.current(ENG_KEYS.index(self.eng_key)); self.eng_cb.grid(row=7, column=1, sticky="w", padx=6)
        self.eng_cb.bind("<<ComboboxSelected>>", lambda e: setattr(self, "eng_key", ENG_KEYS[self.eng_cb.current()]))
        self.pdf_lbl = tk.Label(f, text="", anchor="w"); self.pdf_lbl.grid(row=8, column=0, columnspan=2, sticky="w", padx=6, pady=3)
        self.btn(f, "b_installpdf", self.install_pdf).grid(row=8, column=2, sticky="w", padx=12)
        for i, k in enumerate(("o_autoparse", "o_autopreview", "o_openafter", "o_autosave")):
            c = tk.Checkbutton(f, text=self.tr(k), variable=self.ov[k[2:]])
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
        ex.add_command(label=self.tr("mi_geojson"), command=self.export_geojson)
        fm.add_cascade(label=self.tr("mi_export"), menu=ex)
        fm.add_separator(); fm.add_command(label=self.tr("mi_exit"), command=self.on_close)
        m.add_cascade(label=self.tr("m_file"), menu=fm)
        em = tk.Menu(m, tearoff=0)
        em.add_command(label=self.tr("mi_paste"), command=self.paste_input)
        em.add_command(label=self.tr("mi_copy"), command=self.copy_doc)
        em.add_command(label=self.tr("mi_clear"), command=self.new_project)
        m.add_cascade(label=self.tr("m_edit"), menu=em)
        xm = tk.Menu(m, tearoff=0)
        for k in EX_KEYS:
            xm.add_command(label=self.tr("mi_" + k), command=lambda kk=k: self.load_example(kk))
        m.add_cascade(label=self.tr("m_examples"), menu=xm)
        tm = tk.Menu(m, tearoff=0)
        tm.add_command(label=self.tr("mi_parse"), command=self.do_parse)
        tm.add_command(label=self.tr("mi_validate"), command=self.validate)
        tm.add_command(label=self.tr("mi_smart"), command=self.open_smartfix)
        tm.add_command(label=self.tr("mi_closing"), command=self.do_closing)
        tm.add_command(label=self.tr("mi_bowditch"), command=self.do_bowditch)
        tm.add_separator()
        tm.add_command(label=self.tr("mi_selftest"), command=self.selftest)
        tm.add_command(label=self.tr("mi_batch"), command=self.batch_export)
        tm.add_command(label=self.tr("mi_installpdf"), command=self.install_pdf)
        tm.add_separator()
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

    def set_language(self, lang):
        self.lang = lang; self.settings["lang"] = lang; self.retranslate()

    def retranslate(self):
        self.root.title(self.tr("app_title"))
        for w, k in self.reg:
            try:
                w.config(text=self.tr(k))
            except Exception:
                pass
        for i, k in enumerate(["tab_input", "tab_traverse", "tab_sketch", "tab_preview", "tab_network", "tab_settings"]):
            self.nb.tab(i, text=self.tr(k))
        for c, k in zip(("side", "brg", "dist", "dn", "de", "n", "e", "nb"),
                        ("c_side", "c_brg", "c_dist", "c_dn", "c_de", "c_n", "c_e", "c_nb")):
            self.tree.heading(c, text=self.tr(k))
        self.lang_cb.config(values=[self.tr("lang_en"), self.tr("lang_es")])
        self.lang_cb.current(0 if self.lang == "en" else 1)
        self.mode_cb.config(values=[self.tr(k) for k in MODE_TR]); self.mode_cb.current(MODE_KEYS.index(self.mode_key))
        self.dl_cb.config(values=[self.tr(k) for k in DL_TR]); self.dl_cb.current(DL_KEYS.index(self.doclang_key))
        self.st_cb.config(values=[self.tr(k) for k in STYLE_TR]); self.st_cb.current(STYLE_KEYS.index(self.style_key))
        self.angle_cb.config(values=[self.tr(k) for k in ANGLE_TR]); self.angle_cb.current(ANGLE_KEYS.index(self.angle_key))
        self.unit_cb.config(values=[self.tr(k) for k in UNIT_TR]); self.unit_cb.current(UNIT_KEYS.index(self.unit_key))
        self.eng_cb.config(values=[self.tr(k) for k in ENG_TR]); self.eng_cb.current(ENG_KEYS.index(self.eng_key))
        self.folder_lbl.config(text=self.tr("o_datafolder", path=self.data_dir))
        if hasattr(self, "_lang_var"):
            self._lang_var.set(self.lang)
        self.build_menus(); self.refresh_pdf_state()
        self.refresh_metrics(); self.refresh_status(); self.refresh_preview(); self._net_label()
        self._render_report()

    def refresh_pdf_state(self):
        ok, ver = fpdf_state()
        self.pdf_lbl.config(text=self.tr("pdf_ok", v=ver) if ok else self.tr("pdf_missing"))

    def install_pdf(self):
        if "dep" in self.busy:
            self.status(self.tr("msg_busy")); return
        self.status(self.tr("msg_installing"))
        self._run("dep", bootstrap_fpdf2,
                  lambda r: (self.refresh_pdf_state(), self.status(self.tr("msg_installok", r=r))),
                  lambda e: (self.refresh_pdf_state(), messagebox.showerror(self.tr("msg_err"), self.tr("msg_installfail", e=e))))

    def _on_doclang(self, e):
        self.doclang_key = DL_KEYS[self.dl_cb.current()]; self.schedule_refresh()

    def _on_style(self, e):
        self.style_key = STYLE_KEYS[self.st_cb.current()]; self.schedule_refresh()

    def _on_lot(self, e):
        i = self.lot_cb.current()
        if 0 <= i < len(self.blocks):
            try:
                r = parse_one(self.blocks[i][1], self.mode_key, self.parse_opts())
                if r["sides"]:
                    self.sides = r["sides"]; self.apply_meta(r["meta"])
                    self.report = r; self.refresh_all()
            except Exception:
                logging.exception("lot")

    def _auto_paste(self):
        if self.ov["autoparse"].get() and not self._parsing:
            if len(self.input.get("1.0", "end").strip()) > 20:
                self.do_parse(silent=True)

    def paste_input(self):
        try:
            txt = self.root.clipboard_get()
            self.input.delete("1.0", "end"); self.input.insert("1.0", txt)
            if self.ov["autoparse"].get():
                self.do_parse(silent=True)
        except Exception:
            pass

    def do_parse(self, silent=False):
        if self._parsing:
            return
        txt = self.input.get("1.0", "end").strip()
        if not txt:
            if not silent:
                messagebox.showinfo(self.tr("msg_info"), self.tr("msg_none"))
            return
        self._parsing = True
        try:
            res = parse_input(txt, self.mode_key, self.parse_opts())
            self.blocks = res.get("blocks", [("1", txt)])
            self.lot_cb.config(values=[b[0] for b in self.blocks])
            self.lot_cb.current(min(res.get("chosen", 0), len(self.blocks) - 1))
            self.report = res
            if not res["sides"]:
                self.det_lbl.config(text=self.tr("in_detected", kind=self.tr("kind_unknown"), conf=0))
                self._render_report()
                if not silent:
                    messagebox.showinfo(self.tr("msg_info"), self.tr("msg_none"))
                return
            self.sides = res["sides"]
            self.apply_meta(res["meta"])
            vv = res["meta"].get("_vara")
            if vv:
                try:
                    if abs(float(vv) - self.opt_float("vara", VARA_DEFAULT)) > 0.0008:
                        self.ov["vara"].set(vv)
                except Exception:
                    pass
            conf = int(res.get("conf", 0) * 100)
            self.det_lbl.config(text=self.tr("in_detected", kind=self.tr("kind_" + res["kind"]), conf=conf))
            self.refresh_all()
            self.status(self.tr("msg_parsed", n=len(self.sides), kind=self.tr("kind_" + res["kind"]), conf=conf))
        except Exception as ex:
            logging.exception("parse")
            if not silent:
                messagebox.showerror(self.tr("msg_err"), str(ex))
        finally:
            self._parsing = False

    def _render_report(self):
        r = getattr(self, "report", {}) or {}
        lines = []
        if r:
            conf = int(r.get("conf", 0) * 100)
            lines.append(self.tr("rep_kind", kind=self.tr("kind_" + r.get("kind", "unknown")), conf=conf))
            lines.append(self.tr("rep_sides", n=len(r.get("sides", []))))
            notes = r.get("notes", []); warns = r.get("warnings", [])
            if notes:
                lines.append(self.tr("rep_notes")); seen = set()
                for nt in notes:
                    args = {k: v for k, v in nt.items() if k != "code"}
                    s = self.tr("note_" + nt.get("code", ""), **args)
                    if s not in seen:
                        seen.add(s); lines.append("  - " + s)
            if warns:
                lines.append(self.tr("rep_warn"))
                for w in warns:
                    args = {k: v for k, v in w.items() if k != "code"}
                    lines.append("  - " + self.tr("warn_" + w.get("code", ""), **args))
            if not notes and not warns:
                lines.append(self.tr("rep_clean"))
            if self.comp and self.sides:
                try:
                    a = float(str(self.get_meta().get("area_m2", "")).replace(",", "."))
                    b = self.comp["area"]
                    if a > 0 and b > 0:
                        lines.append(self.tr("rep_area_check", a="%.2f" % a, b="%.2f" % b,
                                             d="%.3f" % (100 * abs(a - b) / b)))
                except (ValueError, TypeError):
                    pass
        self.report_txt.config(state="normal")
        self.report_txt.delete("1.0", "end")
        self.report_txt.insert("1.0", "\n".join(lines))
        self.report_txt.config(state="disabled")

    def load_example(self, which, silent=False):
        self._defaults()
        self.input.delete("1.0", "end"); self.input.insert("1.0", SAMPLES[which])
        self.mode_key = "auto"; self.mode_cb.current(0)
        self.do_parse(silent=silent)

    def import_file(self):
        p = filedialog.askopenfilename(filetypes=[("Data", "*.txt *.csv *.json *.dat *.pdf *.docx *.dxf *.png *.jpg *.jpeg *.tif *.tiff *.bmp"), ("All", "*.*")])
        if not p:
            return
        try:
            if p.lower().endswith(".dxf"):
                sides = parse_dxf(p)
                if sides:
                    self.sides = sides; self.refresh_all()
                    self.status(self.tr("msg_parsed", n=len(sides), kind="DXF", conf=90))
                    return
            txt = read_any_file(p)
            self.input.delete("1.0", "end"); self.input.insert("1.0", txt)
            self.mode_key = "auto"; self.mode_cb.current(0)
            self.do_parse()
        except Exception as ex:
            messagebox.showerror(self.tr("msg_err"), str(ex))

    def _sel_index(self):
        s = self.tree.selection()
        return int(s[0]) if s else None

    def on_tree_select(self, e):
        i = self._sel_index()
        if i is None or i >= len(self.sides):
            return
        s = self.sides[i]
        self.e_brg.set(fmt_bearing(s["az"]))
        self.e_dist.set(fmt_dist(s["dist"], self.opt_int("dec", 2)))
        self.e_nb.set(s.get("nb", ""))

    def _read_side_entries(self):
        try:
            az = parse_bearing_str(self.e_brg.get(), self.angle_key)
        except Exception:
            messagebox.showerror(self.tr("msg_err"), self.tr("msg_badbearing")); return None
        try:
            d = parse_num(self.e_dist.get())
            if d <= 0:
                raise ValueError
        except Exception:
            messagebox.showerror(self.tr("msg_err"), self.tr("msg_baddist")); return None
        return {"a": 0, "b": 0, "az": az, "dist": d, "nb": self.e_nb.get().strip()}

    def add_side(self):
        s = self._read_side_entries()
        if s:
            self.sides.append(s); self.sides, _ = repair_chain(self.sides); self.refresh_all()

    def update_side(self):
        i = self._sel_index()
        if i is None:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_selectside")); return
        s = self._read_side_entries()
        if s:
            self.sides[i] = s; self.sides, _ = repair_chain(self.sides); self.refresh_all()

    def delete_side(self):
        i = self._sel_index()
        if i is None:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_selectside")); return
        self.sides.pop(i); self.sides, _ = repair_chain(self.sides); self.refresh_all()

    def move_side(self, delta):
        i = self._sel_index()
        if i is None:
            return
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

    def schedule_refresh(self):
        if self._pv_job:
            try:
                self.root.after_cancel(self._pv_job)
            except Exception:
                pass
        self._pv_job = self.root.after(250, self.refresh_all)

    def refresh_all(self):
        self._pv_job = None
        self.comp = compute_geometry(self.sides, self.opt_float("n0", 1000.0),
                                     self.opt_float("e0", 1000.0)) if self.sides else None
        self.refresh_tree(); self.refresh_metrics(); self.draw_sketch()
        self.refresh_preview(); self.refresh_status(); self._render_report()

    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        if not self.comp:
            return
        dec = self.opt_int("dec", 2)
        for i, s in enumerate(self.sides):
            n, e = self.comp["verts"][i]
            self.tree.insert("", "end", iid=str(i), values=(
                "%d-%d" % (s["a"], s["b"]), fmt_bearing(s["az"]), fmt_dist(s["dist"], dec),
                "%.3f" % self.comp["dn"][i], "%.3f" % self.comp["de"][i],
                "%.3f" % n, "%.3f" % e, s.get("nb", "")))

    def refresh_metrics(self):
        vara = self.opt_float("vara", VARA_DEFAULT); tol = self.opt_int("tol", 5000)
        self.tol_lbl.config(text=self.tr("m_tol", tol=tol))
        if not self.comp or not self.sides:
            for v in self.mv.values():
                v.config(text=self.tr("v_none"))
            return
        c = self.comp
        prec = "inf" if c["prec"] == float("inf") else "%d" % round(c["prec"])
        self.mv["m_sides"].config(text=str(len(self.sides)))
        self.mv["m_per"].config(text="%.2f m" % c["per"])
        self.mv["m_area"].config(text="%.2f m²" % c["area"])
        self.mv["m_v2"].config(text="%.2f v²" % (c["area"] / vara ** 2))
        self.mv["m_close"].config(text="%+.3f / %+.3f m" % (c["cn"], c["ce"]))
        self.mv["m_prec"].config(text="%.3f m  ·  1:%s" % (c["err"], prec))
        self.mv["m_tol"].config(text=self.tr("v_pass") if c["prec"] >= tol else self.tr("v_fail"))
        self.mv["m_inter"].config(text=str(self_intersections(c["verts"])))

    def refresh_status(self):
        if self.comp and self.sides:
            prec = "inf" if self.comp["prec"] == float("inf") else "%d" % round(self.comp["prec"])
            self.sum_lbl.config(text="%d  |  %.2f m²  |  1:%s" % (len(self.sides), self.comp["area"], prec))
        else:
            self.sum_lbl.config(text="")

    def refresh_preview(self):
        if not self.ov["autopreview"].get():
            return
        txt = gen_document(self.get_meta(), self.sides, self.comp, self.style_key, self.doc_lang(),
                           self.opt_int("dec", 2), self.opt_float("vara", VARA_DEFAULT)) if self.sides else ""
        self.preview.config(state="normal"); self.preview.delete("1.0", "end")
        self.preview.insert("1.0", txt); self.preview.config(state="disabled")

    def copy_doc(self):
        txt = self.preview.get("1.0", "end").strip()
        if txt:
            self.root.clipboard_clear(); self.root.clipboard_append(txt)
            self.status(self.tr("msg_copied"))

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
        if not self.comp or len(self.sides) < 2:
            return
        w = max(c.winfo_width(), 50); h = max(c.winfo_height(), 50)
        verts = self.comp["verts"]
        ns = [v[0] for v in verts]; es = [v[1] for v in verts]
        dn = (max(ns) - min(ns)) or 1.0; de = (max(es) - min(es)) or 1.0
        sc = min((w - 90) / de, (h - 90) / dn) * self.sk["zoom"]
        ox = w / 2 - (min(es) + de / 2) * sc + self.sk["px"]
        oy = h / 2 + (min(ns) + dn / 2) * sc + self.sk["py"]
        pt = lambda n, e: (ox + e * sc, oy - n * sc)
        if self.ov["k_grid"].get():
            step = 10 ** math.floor(math.log10(max(dn, de) / 5 or 1))
            gx = math.floor(min(es) / step) * step; x1 = math.ceil(max(es) / step) * step
            while gx <= x1:
                x, _ = pt(0, gx); c.create_line(x, 0, x, h, fill="#dddddd"); gx += step
            gy = math.floor(min(ns) / step) * step; y1 = math.ceil(max(ns) / step) * step
            while gy <= y1:
                _, y = pt(gy, 0); c.create_line(0, y, w, y, fill="#dddddd"); gy += step
        cn = sum(ns) / len(ns); ce = sum(es) / len(es)
        dec = self.opt_int("dec", 2)
        for i in range(len(self.sides)):
            xa, ya = pt(*verts[i]); xb, yb = pt(*verts[i + 1])
            c.create_line(xa, ya, xb, yb, width=2)
            if self.ov["k_labels"].get():
                mn, me = (verts[i][0] + verts[i + 1][0]) / 2, (verts[i][1] + verts[i + 1][1]) / 2
                x, y = pt(mn, me)
                vn, ve = mn - cn, me - ce; vl = math.hypot(vn, ve) or 1.0
                c.create_text(x + (ve / vl) * 16, y - (vn / vl) * 16,
                              text=fmt_dist(self.sides[i]["dist"], dec), font=("TkDefaultFont", 8))
                if self.ov["k_nb"].get() and self.sides[i].get("nb"):
                    c.create_text(x + (ve / vl) * 32, y - (vn / vl) * 32,
                                  text=self.sides[i]["nb"], font=("TkDefaultFont", 8))
        for i, (n, e) in enumerate(verts[:-1]):
            x, y = pt(n, e)
            c.create_oval(x - 3, y - 3, x + 3, y + 3, fill="black")
            c.create_text(x + 9, y - 9, text=str(self.sides[i]["a"]), font=("TkDefaultFont", 9))
        tol = self.opt_int("tol", 5000)
        if self.comp["err"] > self.comp["per"] / max(tol, 1):
            xa, ya = pt(*verts[-1]); xb, yb = pt(*verts[0])
            c.create_line(xa, ya, xb, yb, fill="red", dash=(4, 3), width=2)
        ax, ay = w - 30, 40
        c.create_line(ax, ay + 26, ax, ay, width=2, arrow="last")
        c.create_text(ax, ay - 12, text="N", font=("TkDefaultFont", 10, "bold"))
        nice = 1.0
        for cand in (1, 2, 5, 10, 20, 50, 100, 200, 500, 1000, 2000):
            if cand * sc <= 120:
                nice = cand
        bar = nice * sc; sx, sy = 20, h - 24
        c.create_line(sx, sy, sx + bar, sy, width=3)
        c.create_line(sx, sy - 5, sx, sy + 5); c.create_line(sx + bar, sy - 5, sx + bar, sy + 5)
        c.create_text(sx + bar / 2, sy - 12, text="%g m" % nice, font=("TkDefaultFont", 8))

    def _issues(self):
        issues = []; meta = self.get_meta()
        missing = [self.tr(k) for k, mk in [("p_owner", "owner"), ("s_name", "surveyor"),
                   ("s_no", "lic_no"), ("p_num", "lot_num"), ("p_muni", "muni"), ("p_depto", "depto")]
                   if not meta.get(mk)]
        if missing:
            issues.append(self.tr("msg_missing", fields=", ".join(missing)))
        if self.comp and len(self.sides) >= 3:
            tol = self.opt_int("tol", 5000)
            if self.comp["prec"] < tol:
                issues.append(self.tr("msg_closure", prec="%d" % round(self.comp["prec"]), tol=tol))
            ni = self_intersections(self.comp["verts"])
            if ni:
                issues.append(self.tr("msg_inter", n=ni))
            try:
                man = float(str(meta.get("area_m2", "")).replace(",", "."))
                if self.comp["area"] > 0 and abs(man - self.comp["area"]) / self.comp["area"] > 0.005:
                    issues.append(self.tr("msg_areadiff", d="%.2f" % (100 * abs(man - self.comp["area"]) / self.comp["area"])))
            except (ValueError, TypeError):
                pass
        return issues

    def validate(self):
        if len(self.sides) < 3:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        issues = self._issues()
        if issues:
            messagebox.showwarning(self.tr("msg_warn"), "\n".join("- " + i for i in issues))
        else:
            prec = "inf" if self.comp["prec"] == float("inf") else "%d" % round(self.comp["prec"])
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

    def do_closing(self):
        if not self.comp or len(self.sides) < 3:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        cs = infer_closing_side(self.sides, self.comp)
        if not cs:
            messagebox.showinfo(self.tr("msg_info"), self.tr("sf_closingnone")); return
        self.sides.append(cs); self.sides, _ = repair_chain(self.sides)
        self.refresh_all(); self.status(self.tr("note_closing_added"))

    def open_smartfix(self):
        if not self.comp or len(self.sides) < 3:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        sides = [dict(s) for s in self.sides]
        n0 = self.opt_float("n0", 1000.0); e0 = self.opt_float("e0", 1000.0); tol = self.opt_int("tol", 5000)
        self.status(self.tr("sf_computing"))
        self._run("smart", lambda: smart_repair(sides, n0, e0, tol),
                  lambda r: self._smart_dialog(r[0]),
                  lambda e: messagebox.showerror(self.tr("msg_err"), self.tr("sf_fail", e=e)))

    def _smart_dialog(self, sugg):
        w = tk.Toplevel(self.root); w.title(self.tr("sf_title")); w.geometry("700x430")
        tk.Label(w, text=self.tr("sf_hint"), wraplength=660, justify="left").pack(fill="x", padx=8, pady=6)
        tv = ttk.Treeview(w, columns=("side", "change", "before", "after"), show="headings", height=10)
        for c, k, wd in zip(("side", "change", "before", "after"),
                            ("sf_side", "sf_change", "sf_before", "sf_after"), (60, 330, 120, 120)):
            tv.heading(c, text=self.tr(k)); tv.column(c, width=wd, anchor="w")
        tv.pack(fill="both", expand=True, padx=8, pady=4)
        for i, sg in enumerate(sugg):
            old = sg["old"]; new = sg["new"]
            if sg["kind"] in ("ns", "ew", "rev"):
                desc = "%s  %s -> %s" % (self.tr("fix_" + sg["kind"]), fmt_bearing(old["az"]), fmt_bearing(new["az"]))
            elif sg["kind"] == "swap":
                desc = self.tr("fix_swap")
            else:
                desc = "%s  %.3f -> %.3f" % (self.tr("fix_" + sg["kind"]), old["dist"], new["dist"])
            tv.insert("", "end", iid=str(i), values=("%d-%d" % (old["a"], old["b"]), desc,
                      "%.3f m" % sg["before"], "%.3f m" % sg["after"]))
        if not sugg:
            tv.insert("", "end", values=("", self.tr("sf_none"), "", ""))
        br = tk.Frame(w); br.pack(fill="x", padx=8, pady=6)
        def apply(idx_list):
            if not idx_list:
                return
            for i in sorted(idx_list):
                sg = sugg[i]
                if sg["i"] >= len(self.sides):
                    continue
                if sg["kind"] == "swap" and sg["i"] + 1 < len(self.sides):
                    d1 = self.sides[sg["i"]]["dist"]; d2 = self.sides[sg["i"] + 1]["dist"]
                    self.sides[sg["i"]] = dict(self.sides[sg["i"]], dist=d2)
                    self.sides[sg["i"] + 1] = dict(self.sides[sg["i"] + 1], dist=d1)
                else:
                    self.sides[sg["i"]] = dict(sg["new"])
            self.sides, _ = repair_chain(self.sides); self.refresh_all()
            self.status(self.tr("sf_applied", n=len(idx_list), err="%.3f" % self.comp["err"]))
            w.destroy()
        tk.Button(br, text=self.tr("sf_apply"), command=lambda: apply([int(s) for s in tv.selection()])).pack(side="left", padx=4)
        tk.Button(br, text=self.tr("sf_applyall"), command=lambda: apply(list(range(len(sugg))))).pack(side="left", padx=4)
        tk.Button(br, text=self.tr("sf_closing"), command=lambda: (self.do_closing(), w.destroy())).pack(side="left", padx=4)
        tk.Button(br, text=self.tr("sf_close"), command=w.destroy).pack(side="right", padx=4)
        w.transient(self.root)

    def selftest(self):
        self.status(self.tr("st_run"))
        def ok(rows):
            w = tk.Toplevel(self.root); w.title(self.tr("st_title")); w.geometry("680x300")
            t = scrolledtext.ScrolledText(w, wrap="none", font="TkFixedFont")
            t.pack(fill="both", expand=True, padx=8, pady=8)
            lines = [self.tr("st_head")]
            for key, n, area, prec, good in rows:
                p = "inf" if prec == float("inf") else "%d" % round(prec)
                lines.append("%-17s %-8d %-12.2f 1:%-10s %s" %
                             (self.tr("mi_" + key)[:17], n, area, p,
                              self.tr("v_pass") if good else self.tr("v_fail")))
            t.insert("1.0", "\n".join(lines)); t.config(state="disabled")
            tk.Button(w, text=self.tr("msg_ok"), command=w.destroy).pack(pady=(0, 8))
            w.transient(self.root)
            self.status(self.tr("ready"))
        self._run("selftest", engine_selftest, ok,
                  lambda e: messagebox.showerror(self.tr("msg_err"), str(e)))

    def batch_export(self):
        if len(self.blocks) < 2:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_batch_none")); return
        d = filedialog.askdirectory(title=self.tr("msg_batch_dir"))
        if not d:
            return
        blocks = list(self.blocks); meta = self.get_meta(); opts = self.parse_opts()
        dec = self.opt_int("dec", 2); vara = self.opt_float("vara", VARA_DEFAULT)
        lang = self.doc_lang(); style = self.style_key; eng = self.eng_key
        def work():
            if eng != "mini" and not fpdf_state()[0]:
                try:
                    bootstrap_fpdf2()
                except Exception:
                    pass
            n = 0; errs = []
            for i, (title, seg) in enumerate(blocks):
                try:
                    r = parse_one(seg, "auto", opts)
                    if len(r["sides"]) < 3:
                        continue
                    mm = dict(meta)
                    for k, v in r["meta"].items():
                        if v and not k.startswith("_"):
                            mm[k] = v
                    mm["streets"] = meta.get("streets", [])
                    c = compute_geometry(r["sides"], opts.get("n0", 1000.0), opts.get("e0", 1000.0))
                    name = re.sub(r"[^\w\-]+", "_", "Lote_%s" % (mm.get("lot_num") or (i + 1)))
                    write_pdf(os.path.join(d, name + ".pdf"), mm, r["sides"], c, style, lang, dec, vara, eng)
                    n += 1
                except Exception as ex:
                    errs.append(str(ex)[:60])
            return n, "; ".join(errs[:3])
        self._run("batch", work,
                  lambda r: messagebox.showinfo(self.tr("msg_ok"), self.tr("msg_batch_done", n=r[0], e=r[1])),
                  lambda e: messagebox.showerror(self.tr("msg_err"), str(e)))

    def _default_name(self, ext):
        meta = self.get_meta()
        base = ("Lote_%s_%s" % (meta.get("lot_num") or "X", meta.get("lot_name") or "")).strip("_ ")
        return (re.sub(r"[^\w\-]+", "_", base) or "proyecto") + "." + ext

    def _ask_save(self, ext, ftypes):
        return filedialog.asksaveasfilename(defaultextension="." + ext,
                                            initialfile=self._default_name(ext), filetypes=ftypes)

    def _after_export(self, path):
        self.status(self.tr("msg_exported", path=path))
        if self.ov["openafter"].get():
            try:
                if hasattr(os, "startfile"):
                    os.startfile(path)
                else:
                    import subprocess
                    subprocess.Popen(["xdg-open", path])
            except Exception:
                pass

    def export_pdf(self, style):
        if len(self.sides) < 3:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        issues = self._issues()
        if issues and not messagebox.askyesno(self.tr("msg_warn"), self.tr("msg_askcontinue", issues="\n".join("- " + i for i in issues))):
            return
        p = self._ask_save("pdf", [("PDF", "*.pdf")])
        if not p:
            return
        args = (self.get_meta(), [dict(s) for s in self.sides], self.comp, style, self.doc_lang(),
                self.opt_int("dec", 2), self.opt_float("vara", VARA_DEFAULT))
        def finish(engine):
            try:
                write_pdf(p, *args, engine=engine)
                self.last_pdf = p
                self._after_export(p)
                if engine == "mini":
                    self.status(self.tr("msg_usingmini"))
            except Exception as ex:
                logging.exception("pdf")
                messagebox.showerror(self.tr("msg_err"), self.tr("msg_exporterr", e=str(ex)))
        if self.eng_key == "mini":
            finish("mini"); return
        if fpdf_state()[0]:
            finish(self.eng_key); return
        if "dep" in self.busy:
            self.status(self.tr("msg_busy")); return
        self.status(self.tr("msg_installing"))
        if self.eng_key == "fpdf2":
            self._run("dep", bootstrap_fpdf2, lambda r: (self.refresh_pdf_state(), finish("fpdf2")),
                      lambda e: messagebox.showerror(self.tr("msg_err"), self.tr("msg_installfail", e=e)))
        else:
            self._run("dep", bootstrap_fpdf2,
                      lambda r: (self.refresh_pdf_state(), finish("auto")),
                      lambda e: (self.refresh_pdf_state(), finish("mini")))

    def export_txt(self):
        if not self.sides:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        p = self._ask_save("txt", [("Text", "*.txt")])
        if not p:
            return
        try:
            txt = gen_document(self.get_meta(), self.sides, self.comp, self.style_key,
                               self.doc_lang(), self.opt_int("dec", 2), self.opt_float("vara", VARA_DEFAULT))
            with open(p, "w", encoding="utf-8") as f:
                f.write(txt)
            self._after_export(p)
        except Exception as ex:
            messagebox.showerror(self.tr("msg_err"), self.tr("msg_exporterr", e=str(ex)))

    def export_csv(self):
        if not self.sides:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        p = self._ask_save("csv", [("CSV", "*.csv")])
        if p:
            try:
                build_csv(p, self.sides, self.comp, self.doc_lang(), self.opt_int("dec", 2))
                self._after_export(p)
            except Exception as ex:
                messagebox.showerror(self.tr("msg_err"), self.tr("msg_exporterr", e=str(ex)))

    def export_dxf(self):
        if not self.sides:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        p = self._ask_save("dxf", [("DXF", "*.dxf")])
        if p:
            try:
                build_dxf(p, self.sides, self.comp); self._after_export(p)
            except Exception as ex:
                messagebox.showerror(self.tr("msg_err"), self.tr("msg_exporterr", e=str(ex)))

    def export_geojson(self):
        if not self.sides:
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_needsides")); return
        p = self._ask_save("geojson", [("GeoJSON", "*.geojson")])
        if p:
            try:
                build_geojson(p, self.get_meta(), self.sides, self.comp,
                              self.opt_float("n0", 1000.0), self.opt_float("e0", 1000.0))
                self._after_export(p)
            except Exception as ex:
                messagebox.showerror(self.tr("msg_err"), self.tr("msg_exporterr", e=str(ex)))

    def new_project(self):
        if self.sides and not messagebox.askyesno(self.tr("msg_warn"), self.tr("msg_confirmnew")):
            return
        self._defaults(); self.sides = []; self.project_path = None; self.report = {}
        self.input.delete("1.0", "end"); self.refresh_all(); self.status(self.tr("msg_new"))

    def save_project(self, ask):
        p = self.project_path if (not ask and self.project_path) else self._ask_save("json", [("JSON", "*.json")])
        if not p:
            return
        try:
            with open(p, "w", encoding="utf-8") as f:
                json.dump(project_json(self.get_meta(), self.sides), f, ensure_ascii=False, indent=1)
            self.project_path = p; self.status(self.tr("msg_saved", path=p))
        except Exception as ex:
            messagebox.showerror(self.tr("msg_err"), str(ex))

    def open_project(self):
        p = filedialog.askopenfilename(filetypes=[("JSON", "*.json"), ("All", "*.*")])
        if not p:
            return
        try:
            with open(p, "r", encoding="utf-8-sig") as f:
                data = json.load(f)
            sides, meta, _n = parse_json_flex(json.dumps(data), self.parse_opts())
            self.sides = sides; self._defaults(); self.apply_meta(meta)
            self.project_path = p; self.refresh_all(); self.status(self.tr("msg_loaded", path=p))
        except Exception as ex:
            messagebox.showerror(self.tr("msg_err"), str(ex))

    def _gather_settings(self):
        s = dict(self.settings)
        s.update(lang=self.lang, doc_lang=self.doclang_key, style=self.style_key,
                 tol=self.opt_int("tol", 5000), vara=self.opt_float("vara", VARA_DEFAULT),
                 n0=self.opt_float("n0", 1000.0), e0=self.opt_float("e0", 1000.0),
                 dec=self.opt_int("dec", 2), angle_unit=self.angle_key, assume_unit=self.unit_key,
                 pdf_engine=self.eng_key,
                 autoparse=self.ov["autoparse"].get(), autopreview=self.ov["autopreview"].get(),
                 openafter=self.ov["openafter"].get(), autosave=self.ov["autosave"].get(),
                 hook_url=self.ov["hook_url"].get().strip(), hook_token=self.ov["hook_token"].get().strip())
        try:
            s["geo"] = self.root.geometry()
        except Exception:
            pass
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
                loaded = json.load(f)
            if isinstance(loaded, dict):
                self.settings.update(loaded)
        except Exception:
            pass

    def reset_settings(self):
        self.settings = default_settings()
        for k in ("tol", "vara", "n0", "e0", "dec"):
            self.ov[k].set(str(self.settings[k]))
        self.angle_key = self.settings["angle_unit"]; self.unit_key = self.settings["assume_unit"]
        self.eng_key = self.settings["pdf_engine"]
        for k in ("autoparse", "autopreview", "openafter", "autosave"):
            self.ov[k].set(self.settings[k])
        self.ov["hook_url"].set(""); self.ov["hook_token"].set("")
        self.style_key = self.settings["style"]; self.doclang_key = self.settings["doc_lang"]
        self.retranslate(); self.refresh_all(); self.status(self.tr("msg_setreset"))

    def open_folder(self):
        try:
            if hasattr(os, "startfile"):
                os.startfile(self.data_dir)
            else:
                import subprocess
                subprocess.Popen(["xdg-open", self.data_dir])
        except Exception:
            pass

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
        except Exception:
            pass
        self.root.destroy()

    def show_text(self, title_key, text_key, **kw):
        w = tk.Toplevel(self.root); w.title(self.tr(title_key)); w.geometry("680x560")
        t = scrolledtext.ScrolledText(w, wrap="word", font="TkFixedFont")
        t.pack(fill="both", expand=True, padx=8, pady=8)
        t.insert("1.0", self.tr(text_key, **kw)); t.config(state="disabled")
        tk.Button(w, text=self.tr("msg_ok"), command=w.destroy).pack(pady=(0, 8))
        w.transient(self.root)

    def _run(self, name, fn, ok, err):
        if name in self.busy:
            self.status(self.tr("msg_busy")); return
        self.busy.add(name); self._cbs[name] = (ok, err)
        def worker():
            try:
                payload = fn()
            except Exception as ex:
                self.q.put((name, False, str(ex)))
            else:
                self.q.put((name, True, payload))
        threading.Thread(target=worker, daemon=True).start()

    def _poll(self):
        try:
            while True:
                name, okflag, payload = self.q.get_nowait()
                self.busy.discard(name)
                ok, err = self._cbs.get(name, (None, None))
                cb = ok if okflag else err
                if cb:
                    try:
                        cb(payload)
                    except Exception:
                        logging.exception("callback")
        except queue.Empty:
            pass
        try:
            self.root.after(80, self._poll)
        except Exception:
            pass

    def _net_label(self):
        txt = self.tr({"online": "st_online", "offline": "st_offline",
                       "checking": "st_checking"}.get(self.net_state, "st_unknown"))
        self.net_lbl.config(text=txt)
        if hasattr(self, "conn_lbl"):
            self.conn_lbl.config(text=txt)

    def check_conn(self):
        self.net_state = "checking"; self._net_label()
        def work():
            for host, url in (("google.com", "https://www.google.com/generate_204"),
                              ("pypi.org", "https://pypi.org/simple/")):
                try:
                    st, _ = _http(url, timeout=6)
                    if st in (200, 204):
                        return host
                except Exception:
                    continue
            raise RuntimeError("no connection")
        def ok(host):
            self.net_state = "online"; self._net_label(); self.status(self.tr("msg_netok", host=host))
        def err(e):
            self.net_state = "offline"; self._net_label(); self.status(self.tr("msg_netfail", e=e))
        self._run("conn", work, ok, err)

    def geocode(self):
        q = self.geo_query.get().strip()
        if not q:
            return
        lang = self.lang
        def work():
            import urllib.parse
            url = ("https://nominatim.openstreetmap.org/search?format=jsonv2&addressdetails=1&limit=5&accept-language="
                   + lang + "&q=" + urllib.parse.quote(q))
            st, body = _http(url, timeout=8)
            return json.loads(body.decode("utf-8"))
        def ok(res):
            self.geo_results = res; self.geo_lb.delete(0, "end")
            if not res:
                self.status(self.tr("msg_geonone")); return
            for r in res:
                self.geo_lb.insert("end", r.get("display_name", "")[:110])
            self.net_state = "online"; self._net_label()
        def err(e):
            self.net_state = "offline"; self._net_label(); self.status(self.tr("msg_netfail", e=e))
        self._run("geo", work, ok, err)

    def apply_geo(self):
        sel = self.geo_lb.curselection()
        if not sel or not self.geo_results:
            self.status(self.tr("msg_geonone")); return
        r = self.geo_results[sel[0]]; addr = r.get("address", {})
        muni = (addr.get("city") or addr.get("town") or addr.get("village") or
                addr.get("municipality") or addr.get("hamlet") or addr.get("county") or "")
        depto = addr.get("state", "")
        if muni:
            self.vars["muni"].set(fuzzy_place(muni, "muni")[0])
        if depto:
            self.vars["depto"].set(fuzzy_place(depto, "depto")[0])
        if addr.get("country"):
            self.vars["country"].set(addr["country"])
        lat = float(r.get("lat", 0)); lon = float(r.get("lon", 0))
        self.lat_v.set("%.6f" % lat); self.lon_v.set("%.6f" % lon)
        self.vars["lat0"].set("%.8f" % lat); self.vars["lon0"].set("%.8f" % lon)
        zone = int((lon + 180) / 6) + 1; hem = "N" if lat >= 0 else "S"
        self.refresh_all()
        self.status(self.tr("msg_geoapplied", place=muni or r.get("display_name", "")[:40],
                            lat="%.5f" % lat, lon="%.5f" % lon, zone=zone, hem=hem))

    def reverse_geo(self):
        try:
            lat = float(self.lat_v.get()); lon = float(self.lon_v.get())
        except ValueError:
            return
        lang = self.lang
        def work():
            url = ("https://nominatim.openstreetmap.org/reverse?format=jsonv2&addressdetails=1&accept-language="
                   + lang + "&lat=%f&lon=%f" % (lat, lon))
            st, body = _http(url, timeout=8)
            return [json.loads(body.decode("utf-8"))]
        def ok(res):
            self.geo_results = res; self.geo_lb.delete(0, "end")
            self.geo_lb.insert("end", res[0].get("display_name", "")[:110])
            self.geo_lb.selection_set(0); self.apply_geo()
        self._run("rev", work, ok, lambda e: self.status(self.tr("msg_netfail", e=e)))

    def fetch_time(self):
        def work():
            try:
                st, body = _http("https://worldtimeapi.org/api/timezone/America/Tegucigalpa", timeout=6)
                return json.loads(body.decode("utf-8"))["datetime"][:10]
            except Exception:
                st, body = _http("https://timeapi.io/api/Time/current/zone?timeZone=America/Tegucigalpa", timeout=6)
                return json.loads(body.decode("utf-8"))["dateTime"][:10]
        self._run("time", work,
                  lambda d: (self.vars["date"].set(d), self.status(self.tr("msg_timeok", date=d))),
                  lambda e: self.status(self.tr("msg_timefail", e=e)))

    def fetch_elev(self):
        try:
            lat = float(self.lat_v.get()); lon = float(self.lon_v.get())
        except ValueError:
            self.status(self.tr("msg_geonone")); return
        def work():
            data = json.dumps({"locations": [{"latitude": lat, "longitude": lon}]}).encode("utf-8")
            st, body = _http("https://api.open-elevation.com/api/v1/lookup", data=data,
                             headers={"Content-Type": "application/json"}, timeout=10)
            return json.loads(body.decode("utf-8"))["results"][0]["elevation"]
        self._run("elev", work, lambda ev: self.status(self.tr("msg_elevok", elev=ev)),
                  lambda e: self.status(self.tr("msg_elevfail", e=e)))

    def lib_check(self):
        def work():
            ok, cur = fpdf_state()
            if not ok:
                cur = "not installed"
            st, body = _http("https://pypi.org/pypi/fpdf2/json", timeout=8)
            return cur, json.loads(body.decode("utf-8"))["info"]["version"]
        self._run("lib", work,
                  lambda r: messagebox.showinfo(self.tr("msg_info"), self.tr("msg_libok", cur=r[0], latest=r[1])),
                  lambda e: self.status(self.tr("msg_libfail", e=e)))

    def _hook_headers(self, ctype):
        h = {"Content-Type": ctype}
        tok = self.ov["hook_token"].get().strip()
        if tok:
            h["Authorization"] = "Bearer " + tok
        return h

    def hook_test(self):
        url = self.ov["hook_url"].get().strip()
        if not url:
            return
        headers = self._hook_headers("application/json")
        def work():
            data = json.dumps({"event": "test", "app": APP_NAME, "version": APP_VERSION}).encode("utf-8")
            st, body = _http(url, data=data, headers=headers, timeout=10)
            return st, body[:200].decode("utf-8", "replace")
        self._run("hook", work,
                  lambda r: messagebox.showinfo(self.tr("msg_ok"), self.tr("msg_hookok", code=r[0], body=r[1])),
                  lambda e: messagebox.showerror(self.tr("msg_err"), self.tr("msg_hookfail", e=e)))

    def hook_upload(self):
        url = self.ov["hook_url"].get().strip()
        if not url:
            return
        if not self.last_pdf or not os.path.exists(self.last_pdf):
            messagebox.showinfo(self.tr("msg_info"), self.tr("msg_nopdf")); return
        path = self.last_pdf
        boundary = "----CadastralConverterBoundary7ma4d9"
        headers = self._hook_headers("multipart/form-data; boundary=" + boundary)
        def work():
            fname = os.path.basename(path)
            with open(path, "rb") as f:
                content = f.read()
            body = (("--%s\r\nContent-Disposition: form-data; name=\"file\"; filename=\"%s\"\r\n"
                     "Content-Type: application/pdf\r\n\r\n" % (boundary, fname)).encode("utf-8")
                    + content + ("\r\n--%s--\r\n" % boundary).encode("utf-8"))
            st, resp = _http(url, data=body, headers=headers, timeout=20)
            return st, resp[:200].decode("utf-8", "replace")
        self._run("upload", work,
                  lambda r: messagebox.showinfo(self.tr("msg_ok"), self.tr("msg_uploadok", code=r[0], body=r[1])),
                  lambda e: messagebox.showerror(self.tr("msg_err"), self.tr("msg_uploadfail", e=e)))

def main():
    if os.name == "nt":
        try:
            import ctypes
            try:
                ctypes.windll.shcore.SetProcessDpiAwareness(1)
            except Exception:
                try:
                    ctypes.windll.user32.SetProcessDPIAware()
                except Exception:
                    pass
        except Exception:
            pass
    root = tk.Tk()
    App(root)
    def _tk_exc(exc, val, tb):
        msg = "".join(traceback.format_exception(exc, val, tb))
        try:
            logging.error(msg)
        except Exception:
            pass
        try:
            messagebox.showerror(APP_NAME, msg[:1500])
        except Exception:
            pass
    root.report_callback_exception = _tk_exc
    root.mainloop()

if __name__ == "__main__":
    try:
        main()
    except Exception:
        err = traceback.format_exc()
        try:
            with open(os.path.join(data_dir(), "crash.log"), "a", encoding="utf-8") as f:
                f.write("\n" + datetime.datetime.now().isoformat() + "\n" + err)
        except Exception:
            pass
        try:
            logging.error(err)
        except Exception:
            pass
        try:
            messagebox.showerror(APP_NAME, err[:1500])
        except Exception:
            pass
        if sys.stderr is not None:
            try:
                sys.stderr.write(err)
            except Exception:
                pass
