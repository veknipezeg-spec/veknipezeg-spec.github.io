#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# ============================================================================
#  QTO·HN  v3.1.0 — CUANTIFICACIÓN Y PRESUPUESTO DE OBRA · HONDURAS
#  Python 3.9+ · SOLO BIBLIOTECA ESTÁNDAR · LISTO PARA PYINSTALLER
#
#  COMPILAR A .EXE (Windows):
#     python -m pip install pyinstaller
#     pyinstaller --onefile --name QTO_HN qto_hn.py
#     (opcional: --noconsole --icon obra.ico)
#     Ejecutable: dist\QTO_HN.exe
#
#  DATOS: qto_hn_datos.db junto al .exe (o %LOCALAPPDATA%\QTO_HN si no escribible)
#  RED:  solo conexiones salientes HTTPS. Servidor escucha ÚNICAMENTE 127.0.0.1.
# ============================================================================
import os, sys, io, re, csv, json, math, time, html, uuid, gzip, ssl, socket
import threading, traceback, webbrowser, unicodedata, difflib
import urllib.request, urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from datetime import datetime, date
from collections import deque, OrderedDict
import sqlite3

VERSION = "3.1.0"
APP     = "QTO·HN"
INICIO  = time.time()
PUERTO  = 8420
SRV     = None
LOGS    = deque(maxlen=400)
JOBS    = OrderedDict()
JOB_N   = [0]
JLOCK   = threading.Lock()

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

def cprint(*a):
    try: print(*a, flush=True)
    except Exception: pass

def log(msg, nivel="INFO"):
    linea = f"[{datetime.now().strftime('%H:%M:%S')}] {nivel}: {msg}"
    LOGS.appendleft(linea); cprint(linea)

def now_iso(): return datetime.now().strftime("%Y-%m-%d %H:%M:%S")
def hoy():     return datetime.now().strftime("%Y-%m-%d")

# ---------------------------------------------------------------------------
#  RUTAS / DIRECTORIO DE DATOS (compatible .exe congelado)
# ---------------------------------------------------------------------------
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def _escribible(d):
    try:
        p = os.path.join(d, ".qto_test")
        open(p, "w").write("x"); os.remove(p); return True
    except Exception:
        return False

DATA_DIR = BASE_DIR if _escribible(BASE_DIR) else os.path.join(
    os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "QTO_HN")
os.makedirs(DATA_DIR, exist_ok=True)
DB_PATH = os.path.join(DATA_DIR, "qto_hn_datos.db")

DB = sqlite3.connect(DB_PATH, check_same_thread=False)
DB.row_factory = sqlite3.Row
DBLOCK = threading.Lock()

def db_exec(sql, args=()):
    with DBLOCK:
        c = DB.execute(sql, args); DB.commit(); return c

def db_q(sql, args=()):
    with DBLOCK:
        return DB.execute(sql, args).fetchall()

def meta_get(k, d=None):
    r = db_q("SELECT v FROM meta WHERE k=?", (k,))
    return r[0]["v"] if r else d

def meta_set(k, v):
    db_exec("INSERT INTO meta(k,v) VALUES(?,?) ON CONFLICT(k) DO UPDATE SET v=?",
            (k, str(v), str(v)))

def init_db():
    with DBLOCK:
        DB.executescript("""
        CREATE TABLE IF NOT EXISTS meta(k TEXT PRIMARY KEY, v TEXT);
        CREATE TABLE IF NOT EXISTS override(key TEXT PRIMARY KEY, precio REAL,
            fuente TEXT, url TEXT, nota TEXT, ts TEXT);
        CREATE TABLE IF NOT EXISTS custom_items(key TEXT PRIMARY KEY, nombre TEXT,
            cat TEXT, unidad TEXT, precio REAL, ts TEXT);
        CREATE TABLE IF NOT EXISTS fx(id INTEGER PRIMARY KEY AUTOINCREMENT,
            rate REAL, source TEXT, ts TEXT);
        CREATE TABLE IF NOT EXISTS findings(id INTEGER PRIMARY KEY AUTOINCREMENT,
            ts TEXT, dominio TEXT, url TEXT, titulo TEXT, precio REAL,
            moneda TEXT, key_sug TEXT, score REAL, estado TEXT DEFAULT 'pendiente');
        CREATE TABLE IF NOT EXISTS projects(id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT, ciudad TEXT, area REAL, tipo TEXT, data TEXT,
            creado TEXT, modif TEXT);
        """)
        DB.commit()

# ---------------------------------------------------------------------------
#  CATÁLOGO MAESTRO — PRECIOS DE REFERENCIA HONDURAS (HNL), BASE 2025-10-01
#  (key, nombre, categoría, unidad, precio_base, alias de búsqueda)
# ---------------------------------------------------------------------------
FECHA_BASE = "2025-10-01"
CATS = ["AGLOMERANTES","AGREGADOS","MAMPOSTERÍA","ACERO Y ALAMBRES","MADERA",
        "CUBIERTA","PISOS Y ACABADOS","PINTURA","CIELO RASO","ELÉCTRICO",
        "SANITARIO","PUERTAS Y VENTANAS","VARIOS","MANO DE OBRA","EQUIPO"]

CAT = [
("cem_gris","Cemento gris Portland 42.5 kg (bolsa)","AGLOMERANTES","bolsa",248.0,"cemento|cemento gris|bolsa de cemento|cemento 42.5|portland|cempro|fortaleza"),
("arena","Arena de río lavada (m³)","AGREGADOS","m3",650.0,"arena|arena lavada|arena de rio|arena amarilla"),
("grava","Grava 3/4\" (m³)","AGREGADOS","m3",720.0,"grava|piedra|piedrin|piedra cuarta|grava 3/4|material granular"),
("mat_selecto","Material selecto para relleno (m³)","AGREGADOS","m3",480.0,"material selecto|relleno|base granular|material de relleno"),
("bloque15","Bloque de concreto 15×20×40 cm","MAMPOSTERÍA","unidad",18.5,"bloque 15|bloque de 15|bloque 15x20x40|block 15"),
("bloque10","Bloque de concreto 10×20×40 cm","MAMPOSTERÍA","unidad",15.5,"bloque 10|bloque de 10|block 10"),
("bloque20","Bloque de concreto 20×20×40 cm","MAMPOSTERÍA","unidad",24.0,"bloque 20|bloque de 20|block 20"),
("ladrillo","Ladrillo de barro (unidad)","MAMPOSTERÍA","unidad",6.5,"ladrillo|ladrillo de barro|ladrillo rojo"),
("var38","Varilla 3/8\" G60 × 6 m (#3)","ACERO Y ALAMBRES","unidad",133.0,"varilla 3/8|hierro 3/8|acero 3/8|varilla 3|3/8"),
("var12","Varilla 1/2\" G60 × 6 m (#4)","ACERO Y ALAMBRES","unidad",236.0,"varilla 1/2|hierro 1/2|acero 1/2|varilla 4|1/2"),
("var58","Varilla 5/8\" G60 × 6 m (#5)","ACERO Y ALAMBRES","unidad",368.0,"varilla 5/8|hierro 5/8|acero 5/8|varilla 5|5/8"),
("var34","Varilla 3/4\" G60 × 6 m (#6)","ACERO Y ALAMBRES","unidad",530.0,"varilla 3/4|hierro 3/4|acero 3/4|varilla 6|3/4"),
("var1","Varilla 1\" G60 × 6 m (#8)","ACERO Y ALAMBRES","unidad",942.0,"varilla 1|hierro 1 pulgada|acero 1"),
("alambron","Alambrón 1/4\" (kg)","ACERO Y ALAMBRES","kg",42.0,"alambron|alambrón|alambron 1/4|estribos 1/4"),
("alambre_amarre","Alambre de amarre recocido (kg)","ACERO Y ALAMBRES","kg",55.0,"alambre de amarre|alambre recocido|alambre negro"),
("malla","Malla electrosoldada 6×6-10/10 (m²)","ACERO Y ALAMBRES","m2",95.0,"malla electrosoldada|malla 6x6|electrosoldada|malla de piso"),
("clavos","Clavos de acero (kg)","ACERO Y ALAMBRES","kg",48.0,"clavos|clavo"),
("madera_pino","Madera de pino cepillada (pie tablar)","MADERA","pt",25.0,"madera|pino|pie tablar|regla|costanera|2x3|2x4"),
("lamina","Lámina aluzinc cal.26 0.80×3.66 m","CUBIERTA","unidad",415.0,"lamina|lámina|aluzinc|zinc|lamina de zinc|lamina 12 pies|techo"),
("cumbrera","Cumbrera aluzinc 2.44 m","CUBIERTA","unidad",195.0,"cumbrera|caballete"),
("tornillo_techo","Tornillo p/techo c/arandela 2\"","CUBIERTA","unidad",4.5,"tornillo de techo|tornillo con arandela|tornillo lamina"),
("perfil_metal","Perfín estructural metálico (kg)","CUBIERTA","kg",65.0,"perfin|perfín|costanera metalica|perfil metalico|canal c"),
("ceramica","Cerámica de piso (m²)","PISOS Y ACABADOS","m2",240.0,"ceramica|cerámica|piso ceramico|baldosa|azulejo piso"),
("porcelanato","Porcelanato (m²)","PISOS Y ACABADOS","m2",385.0,"porcelanato|porcelanato piso"),
("pegapiso","Pegamento p/piso 20 kg (bolsa)","PISOS Y ACABADOS","bolsa",145.0,"pegapiso|pegamento de piso|pegamento ceramico|adhesivo piso|pega piso"),
("lechada","Lechada / emboquillador (kg)","PISOS Y ACABADOS","kg",28.0,"lechada|emboquillador|grout|junta ceramica"),
("pint_latex","Pintura látex acrílica (galón)","PINTURA","gal",300.0,"pintura latex|latex|pintura acrilica|pintura de pared|galon pintura"),
("pint_aceite","Pintura de aceite / esmalte (galón)","PINTURA","gal",380.0,"pintura de aceite|esmalte|pintura aceite|anticorrosivo"),
("sellador","Sellador de paredes (galón)","PINTURA","gal",195.0,"sellador|primer|imprimante"),
("thinner","Thinner / disolvente (galón)","PINTURA","gal",130.0,"thinner|disolvente|aguarras"),
("impermeab","Impermeabilizante acrílico (galón)","PINTURA","gal",320.0,"impermeabilizante|impermeabilizacion|sellador de techo"),
("pvc_cielo","Cielo raso PVC (m²)","CIELO RASO","m2",165.0,"cielo raso pvc|cieloraso|pvc cielo|laminas pvc"),
("perfileria_cielo","Perfilería p/cielo raso (m²)","CIELO RASO","m2",55.0,"perfileria|omega|estructura cielo raso"),
("tubo_pvc_12","Tubo PVC presión 1/2\" × 6 m","ELÉCTRICO","unidad",55.0,"tubo pvc 1/2|pvc media|tubo presion 1/2"),
("tubo_pvc_34","Tubo PVC presión 3/4\" × 6 m","ELÉCTRICO","unidad",78.0,"tubo pvc 3/4|pvc 3/4"),
("cable12","Cable THW #12 (m)","ELÉCTRICO","m",9.5,"cable 12|cable #12|thw 12|alambre electrico"),
("cable10","Cable THW #10 (m)","ELÉCTRICO","m",15.0,"cable 10|cable #10|thw 10"),
("conduit12","Ducto conduit 1/2\" × 3 m","ELÉCTRICO","unidad",28.0,"conduit|ducto|tubo conduit|poliducto"),
("caja_rect","Caja rectangular metálica","ELÉCTRICO","unidad",12.0,"caja rectangular|caja electrica|caja de salida"),
("breaker_1x20","Breaker 1×20 A","ELÉCTRICO","unidad",95.0,"breaker|flipon|interruptor termico|breaker 20"),
("tablero8","Tablero eléctrico 8 polos","ELÉCTRICO","unidad",480.0,"tablero|centro de carga|tablero electrico|caja de breakers"),
("tubo_san_2","Tubo sanitario PVC 2\" × 6 m","SANITARIO","unidad",165.0,"tubo sanitario 2|pvc 2|desague 2"),
("tubo_san_4","Tubo sanitario PVC 4\" × 6 m","SANITARIO","unidad",285.0,"tubo sanitario 4|pvc 4|desague 4"),
("inodoro","Inodoro c/tanque (juego)","SANITARIO","unidad",1450.0,"inodoro|sanitario|toilet|wc"),
("lavamanos","Lavamanos c/pedestal","SANITARIO","unidad",950.0,"lavamanos|lavatorio|lavamanos pedestal"),
("fregadero","Fregadero acero inox 2 pozos","SANITARIO","unidad",1250.0,"fregadero|lavatrastes|lavaplatos|pileta cocina"),
("ducha_elec","Ducha eléctrica","SANITARIO","unidad",850.0,"ducha electrica|ducha|regadera electrica|lorenzetti"),
("griferia","Juego de grifería p/lavamanos","SANITARIO","unidad",650.0,"griferia|llave lavamanos|mezcladora|chorro"),
("puerta_madera","Puerta tambor c/marco (juego)","PUERTAS Y VENTANAS","unidad",1850.0,"puerta de madera|puerta tambor|puerta interior|puerta mdf"),
("puerta_metal","Puerta metálica exterior","PUERTAS Y VENTANAS","unidad",2450.0,"puerta metalica|puerta de hierro|puerta exterior"),
("herrajes","Herrajes p/puerta (juego)","PUERTAS Y VENTANAS","unidad",265.0,"herrajes|cerradura|bisagras|chapa"),
("ventana_alum","Ventana aluminio + vidrio (m²)","PUERTAS Y VENTANAS","m2",1450.0,"ventana aluminio|ventana|aluminio y vidrio|ventanal"),
("silicon","Silicón sellador (tubo)","PUERTAS Y VENTANAS","unidad",95.0,"silicon|silicón|sellador silicon"),
("agua","Agua potable (m³)","VARIOS","m3",25.0,"agua|agua sanaa|m3 agua"),
("flete","Flete de materiales (viaje)","VARIOS","viaje",1200.0,"flete|transporte|acarreo|viaje de materiales"),
("volquete","Botada de material — volquete 6 m³ (viaje)","VARIOS","viaje",1800.0,"volquete|botada|bote|retiro de material|escombros"),
("mo_albanil","Albañil (jornal)","MANO DE OBRA","jornal",600.0,"albanil|albañil|oficial"),
("mo_ayudante","Ayudante (jornal)","MANO DE OBRA","jornal",380.0,"ayudante|peon|peón"),
("mo_carpintero","Carpintero / encofrador (jornal)","MANO DE OBRA","jornal",650.0,"carpintero|encofrador"),
("mo_fierrero","Fierrero (jornal)","MANO DE OBRA","jornal",650.0,"fierrero|armador"),
("mo_electricista","Electricista (jornal)","MANO DE OBRA","jornal",750.0,"electricista"),
("mo_fontanero","Fontanero (jornal)","MANO DE OBRA","jornal",700.0,"fontanero|plomero"),
("mo_pintor","Pintor (jornal)","MANO DE OBRA","jornal",550.0,"pintor"),
("mo_maestro","Maestro de obras (jornal)","MANO DE OBRA","jornal",800.0,"maestro de obras|maestro|supervisor"),
("mezcladora","Alquiler mezcladora (día)","EQUIPO","dia",450.0,"mezcladora|alquiler mezcladora|trompo"),
("vibrador","Alquiler vibrador de concreto (día)","EQUIPO","dia",350.0,"vibrador|vibradora"),
("andamio","Alquiler andamio (cuerpo/día)","EQUIPO","dia",120.0,"andamio|andamios"),
]
CATD = {c[0]: {"nombre":c[1],"cat":c[2],"unidad":c[3],"precio":c[4],
               "alias":c[5],"fecha":FECHA_BASE} for c in CAT}

# Corrección de categoría de tubos de presión (agua potable → SANITARIO)
CATD["tubo_pvc_12"]["cat"] = "SANITARIO"
CATD["tubo_pvc_34"]["cat"] = "SANITARIO"

# ---------------------------------------------------------------------------
#  TABLAS TÉCNICAS (Honduras)
# ---------------------------------------------------------------------------
# Dosificaciones por m³ — cemento en bolsas de 42.5 kg
MIXES = OrderedDict([
 ("1:2:3", {"label":"Concreto 1:2:3 (f'c≈250 kg/cm²)","c":9.0,"a":0.52,"g":0.66,"w":0.19}),
 ("1:2:4", {"label":"Concreto 1:2:4 (f'c≈210 kg/cm²)","c":8.0,"a":0.55,"g":0.68,"w":0.19}),
 ("1:3:5", {"label":"Concreto 1:3:5 (f'c≈150 kg/cm²)","c":6.5,"a":0.60,"g":0.75,"w":0.18}),
 ("1:3:6", {"label":"Concreto pobre 1:3:6 (ciclópeo)","c":5.0,"a":0.65,"g":0.80,"w":0.17}),
])
MORT = OrderedDict([
 ("1:4", {"label":"Mortero 1:4 (pega fuerte / repello)","c":8.5,"a":1.10,"w":0.22}),
 ("1:5", {"label":"Mortero 1:5 (repello)","c":7.0,"a":1.15,"w":0.22}),
 ("1:6", {"label":"Mortero 1:6 (pega de bloque)","c":6.0,"a":1.20,"w":0.22}),
])
# barra: (kg/m, key catálogo, diámetro mm)
BARS = OrderedDict([
 ("var38", {"label":"#3 · 3/8\"","kgm":0.560,"mm":9.5}),
 ("var12", {"label":"#4 · 1/2\"","kgm":0.994,"mm":12.7}),
 ("var58", {"label":"#5 · 5/8\"","kgm":1.552,"mm":15.9}),
 ("var34", {"label":"#6 · 3/4\"","kgm":2.235,"mm":19.1}),
 ("var1",  {"label":"#8 · 1\"",  "kgm":3.973,"mm":25.4}),
])
KG_QQ = 45.3592          # 1 quintal = 100 lb
VARA  = 0.8359           # 1 vara hondureña = 0.8359 m
BOLSA = 42.5             # kg cemento por bolsa
GAL   = 3.7854           # litros
PT    = 0.0023597        # m³ por pie tablar (144 in³)

# Rendimientos: jornales por unidad de trabajo (editables en AJUSTES)
REND = {
 "muro":        {"mo_albanil":1/9.0,  "mo_ayudante":1/12.0},   # por m²
 "repello":     {"mo_albanil":1/12.0, "mo_ayudante":1/18.0},   # por m²
 "concreto":    {"mo_albanil":1/3.0,  "mo_ayudante":2/3.0},    # por m³ (cuadrilla)
 "acero":       {"mo_fierrero":1/90.0,"mo_ayudante":1/180.0},  # por kg
 "formaleta":   {"mo_carpintero":1/8.0,"mo_ayudante":1/16.0},  # por m²
 "excav_suelto":{"mo_ayudante":1/1.6},                          # por m³
 "excav_duro":  {"mo_ayudante":1/1.0},
 "relleno":     {"mo_ayudante":1/2.5},
 "ceramica":    {"mo_albanil":1/10.0, "mo_ayudante":1/20.0},
 "pintura":     {"mo_pintor":1/25.0},                           # m² a 2 manos
 "cubierta":    {"mo_albanil":1/18.0, "mo_ayudante":1/18.0},
 "cielo":       {"mo_carpintero":1/15.0,"mo_ayudante":1/30.0},
 "elec":        {"mo_electricista":1/6.0,"mo_ayudante":1/12.0}, # por punto
 "san":         {"mo_fontanero":1/4.0, "mo_ayudante":1/8.0},
 "artefacto":   {"mo_fontanero":1/3.0},
 "puerta":      {"mo_carpintero":1/2.0},
 "ventana":     {"mo_carpintero":1/4.0, "mo_ayudante":1/8.0},   # por m²
 "malla":       {"mo_ayudante":1/40.0},
 "imperm":      {"mo_pintor":1/20.0},
}

UNIT_ROUND = {"bolsa":"ceil","unidad":"ceil","gal":"ceil","viaje":"ceil",
 "pt":"ceil","dia":"ceil","kg":"medio","m":"ceil","m2":"none","m3":"cuarto",
 "jornal":"medio","global":"none"}

DEF_SET = {
 "ciudad":"Tegucigalpa","moneda":"HNL","infl":7.0,
 "adm":10.0,"imp":3.0,"uti":10.0,"isv_on":True,"isv":15.0,"fx_manual":0.0,
 "ws":{"bloque":5.0,"mortero":5.0,"acero":3.0,"ceramica":7.0,"pintura":5.0,
       "lamina":10.0,"concreto":5.0,"malla":10.0,"pvc":5.0},
 "equipo_auto":True,"amarre_auto":True,
 "dominios":"www.larach.com\nlarach.com",
 "keywords":"cemento\nbloque\nvarilla 3/8\nlamina aluzinc\narena\nceramica piso\npegamento piso\npintura latex",
 "rend":{},
}
CIUDADES = ["Tegucigalpa","San Pedro Sula","La Ceiba","Comayagua","Choluteca",
            "El Progreso","Danlí","Siguatepeque","Juticalpa","Santa Rosa de Copán"]

def settings_get():
    s = json.loads(json.dumps(DEF_SET))
    try:
        stored = json.loads(meta_get("settings","{}"))
        for k,v in stored.items():
            if k in ("ws","rend") and isinstance(v,dict): s[k].update(v)
            else: s[k]=v
    except Exception: pass
    return s

def settings_set(s): meta_set("settings", json.dumps(s, ensure_ascii=False))
def ws(k):  return 1.0 + settings_get()["ws"].get(k,0.0)/100.0
def rend_get(k):
    r = dict(REND.get(k,{})); r.update(settings_get()["rend"].get(k,{})); return r

# ---------------------------------------------------------------------------
#  INSUMOS: catálogo base + personalizados + precios vigentes
# ---------------------------------------------------------------------------
def items_all():
    d = {k:dict(v) for k,v in CATD.items()}
    for r in db_q("SELECT * FROM custom_items"):
        d[r["key"]] = {"nombre":r["nombre"],"cat":r["cat"],"unidad":r["unidad"],
                       "precio":r["precio"],"alias":"","fecha":r["ts"][:10],"custom":True}
    return d

def item_get(k): return items_all().get(k)

def dias_desde(f):
    try: return max(0,(date.today()-date.fromisoformat(f[:10])).days)
    except Exception: return 0

def eff_price(k):
    """Precio vigente: cotización/override gana; si no, base envejecido por inflación."""
    it = item_get(k)
    if not it: return {"precio":0.0,"fuente":"—","fecha":"—","clase":"SIN PRECIO"}
    ov = db_q("SELECT * FROM override WHERE key=?", (k,))
    if ov:
        o = ov[0]
        return {"precio":o["precio"],"fuente":o["fuente"],"fecha":o["ts"][:10],
                "clase":"COTIZADO","url":o["url"] or ""}
    s = settings_get(); d = dias_desde(it["fecha"])
    factor = (1.0 + s["infl"]/100.0)**(d/365.25)
    p = it["precio"]*factor
    clase = "REF" if d < 30 else "REF+INF"
    return {"precio":round(p,2),"fuente":"REFERENCIA INTERNA","fecha":it["fecha"],
            "clase":clase,"factor":factor}

def fx_actual():
    s = settings_get()
    if s.get("fx_manual",0) > 0:
        return {"rate":s["fx_manual"],"source":"MANUAL (AJUSTES)","ts":"—"}
    r = db_q("SELECT * FROM fx ORDER BY id DESC LIMIT 1")
    if r: return {"rate":r[0]["rate"],"source":r[0]["source"],"ts":r[0]["ts"]}
    return {"rate":26.30,"source":"REFERENCIA — ACTUALICE","ts":"—"}

def fx_guardar(rate, source):
    db_exec("INSERT INTO fx(rate,source,ts) VALUES(?,?,?)",(rate,source,now_iso()))
    log(f"Tipo de cambio actualizado: L {rate:.4f} / USD · {source}")

# ---------------------------------------------------------------------------
#  FORMATO / PARSEO
# ---------------------------------------------------------------------------
def esc(x): return html.escape(str(x), quote=True)

def N(s, d=0.0):
    if s is None: return d
    if isinstance(s,(int,float)): return float(s)
    t = str(s).strip().replace("L","").replace("l","").replace(" ","").replace("$","")
    if not t: return d
    if "," in t and "." in t: t = t.replace(",","")
    elif "," in t and "." not in t:
        parts = t.split(",")
        t = t.replace(",",".") if len(parts)==2 and len(parts[1])<=2 else t.replace(",","")
    try: return float(t)
    except Exception: return d

def fmtL(x): return f"L {x:,.2f}"
def fmtU(x, fx): return f"$ {x/fx:,.2f}" if fx>0 else "$ —"
def fq(x):
    if abs(x-round(x))<1e-9: return f"{int(round(x)):,}"
    return f"{x:,.2f}"

def strip_acc(s):
    return "".join(c for c in unicodedata.normalize("NFKD",s) if not unicodedata.combining(c))

def fuzzy_key(texto):
    t = strip_acc(str(texto).lower())
    best, score = None, 0.0
    for k,it in items_all().items():
        cand = [strip_acc(it["nombre"].lower()), k] + [strip_acc(a) for a in it["alias"].split("|") if a]
        for c in cand:
            r = difflib.SequenceMatcher(None, t, c).ratio()
            if c and (c in t or t in c): r = max(r, 0.85)
            if r > score: score, best = r, k
    return best, score

# ---------------------------------------------------------------------------
#  RED — HTTPS con fallbacks, timeouts y registro honesto
# ---------------------------------------------------------------------------
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) QTO-HN/3.1"

def net_get(url, timeout=8):
    req = urllib.request.Request(url, headers={
        "User-Agent":UA,"Accept":"*/*","Accept-Encoding":"gzip",
        "Accept-Language":"es-HN,es;q=0.9,en;q=0.5"})
    try:
        ctx = ssl.create_default_context()
        r = urllib.request.urlopen(req, timeout=timeout, context=ctx)
    except (ssl.SSLError, urllib.error.URLError) as e:
        if isinstance(e, urllib.error.URLError) and not isinstance(getattr(e,"reason",None), ssl.SSLError):
            raise
        log(f"Certificado no verificado en {url} — reintentando", "AVISO")
        r = urllib.request.urlopen(req, timeout=timeout, context=ssl._create_unverified_context())
    raw = r.read(2_500_000)
    if r.headers.get("Content-Encoding")=="gzip":
        try: raw = gzip.decompress(raw)
        except Exception: pass
    ctype = r.headers.get("Content-Type","")
    return raw.decode("utf-8","replace"), r.geturl(), ctype

def net_probe():
    try:
        s = socket.create_connection(("1.1.1.1",443), timeout=2); s.close()
        meta_set("net_ok","1"); meta_set("net_ts",now_iso()); return True
    except Exception:
        meta_set("net_ok","0"); meta_set("net_ts",now_iso()); return False

# --- Trabajos en segundo plano ---------------------------------------------
def job_new(tipo):
    with JLOCK:
        JOB_N[0]+=1; jid=JOB_N[0]
        JOBS[jid]={"tipo":tipo,"estado":"EN CURSO","prog":"","ini":now_iso(),"res":""}
        if len(JOBS)>12: JOBS.popitem(last=False)
    return jid

def job_set(jid,**kw):
    with JLOCK: JOBS[jid].update(kw)

def jobs_activos():
    with JLOCK: return any(j["estado"]=="EN CURSO" for j in JOBS.values())

def run_fx(jid):
    try:
        online = net_probe()
        if not online:
            job_set(jid,estado="ERROR",res="SIN CONEXIÓN — modo local"); return
        rate=None; src=None
        # 1) BCH — mejor esfuerzo sobre portal oficial
        try:
            job_set(jid,prog="BCH (oficial)…")
            txt,_,_ = net_get("https://www.bch.hn/", timeout=7)
            m = re.search(r'[Vv]enta[^0-9]{0,80}(2[0-9][.,][0-9]{2,4})', txt)
            if m:
                r = N(m.group(1))
                if 15 < r < 60: rate, src = r, "BCH (portal — verificar)"
        except Exception as e: log(f"BCH no disponible: {e}","AVISO")
        # 2) open.er-api.com
        if rate is None:
            try:
                job_set(jid,prog="open.er-api.com…")
                txt,_,_ = net_get("https://open.er-api.com/v6/latest/USD")
                j = json.loads(txt); r = float(j["rates"]["HNL"])
                if 15 < r < 60: rate, src = r, "open.er-api.com (mercado)"
            except Exception as e: log(f"er-api falló: {e}","AVISO")
        # 3) jsDelivr currency-api
        if rate is None:
            try:
                job_set(jid,prog="currency-api (jsDelivr)…")
                txt,_,_ = net_get("https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@latest/v1/currencies/usd.json")
                j = json.loads(txt); r = float(j["usd"]["hnl"])
                if 15 < r < 60: rate, src = r, "currency-api/jsDelivr"
            except Exception as e: log(f"jsDelivr falló: {e}","AVISO")
        # 4) FloatRates
        if rate is None:
            try:
                job_set(jid,prog="FloatRates…")
                txt,_,_ = net_get("https://www.floatrates.com/daily/usd.json")
                j = json.loads(txt); r = float(j["hnl"]["rate"])
                if 15 < r < 60: rate, src = r, "FloatRates"
            except Exception as e: log(f"FloatRates falló: {e}","AVISO")
        if rate:
            fx_guardar(round(rate,4), src)
            job_set(jid,estado="TERMINADO",res=f"L {rate:.4f} / USD · {src}")
        else:
            job_set(jid,estado="ERROR",res="Ninguna fuente respondió — use FX manual en AJUSTES")
    except Exception as e:
        log(traceback.format_exc(),"ERROR"); job_set(jid,estado="ERROR",res=str(e))

# --- Sondeo de tiendas en línea (WooCommerce / JSON-LD / HTML) ----------------
def _precio_html_num(s):
    s = re.sub(r"<[^>]+>","",s)
    m = re.search(r'([0-9][0-9,]*(?:\.[0-9]{1,2})?)', s)
    return N(m.group(1)) if m else 0.0

def parse_store(txt, dominio, url, out):
    j = json.loads(txt)
    if not isinstance(j,list): return 0
    n=0
    for p in j[:10]:
        try:
            nombre = html.unescape(re.sub(r"<[^>]+>","",p.get("name","")))
            pr = p.get("prices",{})
            minor = int(pr.get("currency_minor_unit",2))
            val = int(pr.get("price","0"))/(10**minor)
            code = pr.get("currency_code","HNL")
            if code=="USD": val *= fx_actual()["rate"]
            elif code not in ("HNL",""): continue
            if val>0 and nombre:
                out.append({"dominio":dominio,"url":p.get("permalink",url),
                            "titulo":nombre,"precio":round(val,2),"moneda":"HNL"}); n+=1
        except Exception: continue
    return n

def parse_html_prices(txt, dominio, url, kw, out):
    n=0
    # JSON-LD (schema.org Product/Offer)
    for bloque in re.findall(r'<script[^>]*application/ld\+json[^>]*>(.*?)</script>', txt, re.S|re.I):
        try:
            j = json.loads(bloque.strip())
            objs = j if isinstance(j,list) else j.get("@graph",[j])
            for o in objs:
                if not isinstance(o,dict): continue
                offers = o.get("offers",{})
                if isinstance(offers,list): offers = offers[0] if offers else {}
                precio = N(offers.get("price",0))
                nombre = o.get("name","")
                if precio>0 and nombre:
                    out.append({"dominio":dominio,"url":url,"titulo":str(nombre),
                                "precio":precio,"moneda":offers.get("priceCurrency","HNL")}); n+=1
        except Exception: continue
    # WooCommerce clásico
    nombres = re.findall(r'woocommerce-loop-product__title[^>]*>(.*?)</h2>', txt, re.S)
    precios = re.findall(r'woocommerce-Price-amount[^>]*>(.*?)</(?:bdi|span)>', txt, re.S)
    for nom,pre in zip(nombres,precios):
        v = _precio_html_num(pre)
        if v>0:
            out.append({"dominio":dominio,"url":url,
                        "titulo":html.unescape(re.sub(r"<[^>]+>","",nom)).strip(),
                        "precio":v,"moneda":"HNL"}); n+=1
    if n: return n
    # Genérico: ventana alrededor de la palabra clave
    t = strip_acc(txt.lower()); k = strip_acc(kw.lower())
    for m in list(re.finditer(re.escape(k), t))[:6]:
        seg = txt[max(0,m.start()-350):m.end()+350]
        pm = re.search(r'(?:L\.?|LPS|HNL)\s*([0-9][0-9,]*(?:\.[0-9]{1,2})?)', seg, re.I) \
          or re.search(r'([0-9][0-9,]*\.[0-9]{2})\s*(?:L\b|Lps)', seg, re.I)
        if pm:
            v = N(pm.group(1))
            if 1 < v < 200000:
                titulo = re.sub(r"<[^>]+>"," ",seg); titulo = re.sub(r"\s+"," ",titulo).strip()[:110]
                out.append({"dominio":dominio,"url":url,"titulo":f"[{kw}] {titulo}",
                            "precio":v,"moneda":"HNL"}); n+=1
    return n

def probe_dominio(dom, kw, out):
    dom = dom.strip().rstrip("/")
    if not dom.startswith("http"): dom = "https://"+dom
    q = urllib.parse.quote(kw)
    modo = meta_get(f"modo:{dom}")
    rutas = [("store1",f"{dom}/wp-json/wc/store/v1/products?search={q}&per_page=8"),
             ("store0",f"{dom}/wp-json/wc/store/products?search={q}&per_page=8"),
             ("woo",   f"{dom}/?s={q}&post_type=product"),
             ("gen",   f"{dom}/?s={q}")]
    if modo: rutas = [r for r in rutas if r[0]==modo] + [r for r in rutas if r[0]!=modo]
    for nombre,u in rutas:
        try:
            txt,final,ctype = net_get(u, timeout=8)
            n = parse_store(txt,dom,final,out) if ("json" in ctype or txt.lstrip().startswith("[")) \
                else parse_html_prices(txt,dom,final,kw,out)
            if n>0:
                meta_set(f"modo:{dom}",nombre); return n
        except Exception as e:
            log(f"{dom} · {nombre}: {type(e).__name__}","AVISO"); continue
    return 0

def run_buscar(jid):
    try:
        if not net_probe():
            job_set(jid,estado="ERROR",res="SIN CONEXIÓN — modo local"); return
        s = settings_get()
        doms = [d.strip() for d in s["dominios"].splitlines() if d.strip()][:6]
        kws  = [k.strip() for k in s["keywords"].splitlines() if k.strip()][:10]
        if not doms or not kws:
            job_set(jid,estado="ERROR",res="Configure dominios y palabras clave en AJUSTES"); return
        total=0; pasos=len(doms)*len(kws); paso=0
        existentes = {(r["dominio"],r["titulo"],r["precio"]) for r in
                      db_q("SELECT dominio,titulo,precio FROM findings WHERE estado='pendiente'")}
        for dom in doms:
            for kw in kws:
                paso+=1; job_set(jid,prog=f"{paso}/{pasos} · {dom} · «{kw}»")
                out=[]
                try: probe_dominio(dom,kw,out)
                except Exception as e: log(f"Sondeo falló {dom}/{kw}: {e}","AVISO")
                for h in out:
                    sig=(h["dominio"],h["titulo"],h["precio"])
                    if sig in existentes: continue
                    existentes.add(sig)
                    k_sug,sc = fuzzy_key(h["titulo"])
                    db_exec("""INSERT INTO findings(ts,dominio,url,titulo,precio,moneda,key_sug,score)
                               VALUES(?,?,?,?,?,?,?,?)""",
                            (now_iso(),h["dominio"],h["url"],h["titulo"][:200],
                             h["precio"],h["moneda"],k_sug or "",sc))
                    total+=1
                time.sleep(0.6)   # cortesía con el servidor remoto
        job_set(jid,estado="TERMINADO",res=f"{total} hallazgos nuevos — revise y adopte")
        log(f"Búsqueda finalizada: {total} hallazgos")
    except Exception as e:
        log(traceback.format_exc(),"ERROR"); job_set(jid,estado="ERROR",res=str(e))

# ---------------------------------------------------------------------------
#  PARSER DE COTIZACIONES PEGADAS (texto libre → precios)
# ---------------------------------------------------------------------------
RX_PRECIO = [
 re.compile(r'(?:L\.?|LPS\.?|HNL|Lps\.?)\s*\$?\s*([0-9][0-9,]*(?:\.[0-9]{1,2})?)', re.I),
 re.compile(r'([0-9][0-9,]*\.[0-9]{2})\s*(?:L\b|Lps\b|lempiras)', re.I),
 re.compile(r'\$\s*([0-9][0-9,]*(?:\.[0-9]{1,2})?)'),
]
def parse_cotizacion(texto):
    sug, no = [], []
    fx = fx_actual()["rate"]
    for ln in texto.splitlines():
        ln = ln.strip()
        if not ln or len(ln)<4: continue
        precio=None; moneda="HNL"; span=None
        for i,rx in enumerate(RX_PRECIO):
            m = rx.search(ln)
            if m:
                precio=N(m.group(1)); span=m.span(); moneda="USD" if i==2 else "HNL"; break
        if not precio or precio<=0:
            no.append(ln); continue
        nombre = (ln[:span[0]]+" "+ln[span[1]:]).strip(" ·:-—\t")
        nombre = re.sub(r'\b\d+\s*(unid|unidades|u|bolsas|sacos|qq|quintales|m2|m3|ml|gal|galones|lbs?|kg)\b','',nombre,flags=re.I).strip()
        if moneda=="USD": precio*=fx
        k,sc = fuzzy_key(nombre or ln)
        sug.append({"linea":ln[:160],"nombre":nombre or ln[:80],
                    "precio":round(precio,2),"key":k,"score":sc,"moneda":moneda})
    return sug, no

# ---------------------------------------------------------------------------
#  MOTOR DE CUANTIFICACIÓN — helpers de filas
# ---------------------------------------------------------------------------
def mk(k, q, meta=None):
    it = item_get(k)
    return {"k":k,"d":it["nombre"] if it else k,"q":float(q),
            "u":it["unidad"] if it else "unidad","cat":it["cat"] if it else "VARIOS",
            "pu":None,"meta":dict(meta or {})}

def man(d, q, u, pu, cat="VARIOS"):
    return {"k":None,"d":d,"q":float(q),"u":u,"cat":cat,"pu":float(pu),"meta":{}}

def lab(kind, qty):
    return [mk(mo, qty*r) for mo,r in rend_get(kind).items() if r>0]

def hormigon(vol, mixkey, con_ws=True):
    m = MIXES.get(mixkey, MIXES["1:2:4"]); f = ws("concreto") if con_ws else 1.0
    rows = [mk("cem_gris",vol*m["c"]*f), mk("arena",vol*m["a"]*f),
            mk("grava",vol*m["g"]*f), mk("agua",vol*m["w"])]
    rows[0]["meta"]["met"]=[("concreto",vol)]
    rows += lab("concreto",vol)
    return rows

def mortero_rows(vol, prop):
    m = MORT.get(prop, MORT["1:5"]); f = ws("mortero")
    rows = [mk("cem_gris",vol*m["c"]*f), mk("arena",vol*m["a"]*f), mk("agua",vol*m["w"])]
    rows[0]["meta"]["met"]=[("mortero",vol)]
    return rows

def acero_row(metros, barkey):
    r = mk(barkey, metros, {"bar":True}); r["u"]="m"; return r

def estribo_len(b,h): return 2*(b+h)+0.15

def norm_params(tipo, p):
    out={}
    for (name,label,kind,default,opts) in TIPOS[tipo]["campos"]:
        v = p.get(name, default)
        if kind in ("num","int"): v = N(v, default)
        elif kind=="bool": v = bool(v) in (True,) or str(v).lower() in ("1","true","on","si","sí")
        else: v = str(v)
        out[name]=v
    return out

# ---------------------------------------------------------------------------
#  CÁLCULOS POR TIPO DE ELEMENTO  (p = parámetros normalizados)
# ---------------------------------------------------------------------------
def calc_muro(p):
    rows=[]; L=p["largo"]; H=p["alto"]; esp=p["espesor"]/100.0
    area=max(L*H-p["vanos"],0.0)
    bkey={10:"bloque10",15:"bloque15",20:"bloque20"}.get(int(p["espesor"]),"bloque15")
    ub=area*12.5*ws("bloque")
    r=mk(bkey,ub); r["meta"]["met"]=[("muro",area),("bloque",ub)]; rows.append(r)
    vpega=area*0.02*(p["espesor"]/15.0)*ws("mortero")
    rows+=mortero_rows(vpega,p["prop_pega"]); rows+=lab("muro",area)
    if p["repello_caras"]>0:
        ar=area*p["repello_caras"]
        rows+=mortero_rows(ar*(p["repello_esp"]/1000.0)*1.25, p["prop_repello"])
        rows+=lab("repello",ar)
        if p["afinado"]: rows.append(mk("cem_gris",ar*2.0/BOLSA))
    if p["pintura_caras"]>0:
        ar=area*p["pintura_caras"]; gal=ar*p["manos"]/35.0*ws("pintura")
        pk="pint_latex" if p["pint_tipo"]=="latex" else "pint_aceite"
        r=mk(pk,gal); r["meta"]["met"]=[("pintura",ar)]; rows.append(r)
        rows+=lab("pintura",ar*p["manos"]/2.0)
    mix=p["mix_conf"]; bc=p["cast_b"]; hc=p["cast_h"]
    if p["castillos"]:
        nc=math.ceil(L/p["cast_sep"])+1
        vol=nc*bc*hc*H
        rows+=hormigon(vol,mix)
        m_main=nc*p["cast_nb"]*(H+0.60)
        rows.append(acero_row(m_main*ws("acero"),p["cast_bar"]))
        n_est=nc*(math.ceil(H/p["est_sep"])+1)
        rows.append(mk("alambron",n_est*estribo_len(bc,hc)*0.249,{"wire_m":n_est*estribo_len(bc,hc)}))
        fm=nc*2*(bc+hc)*H
        rows.append(mk("madera_pino",fm*4.0)); rows.append(mk("clavos",fm*0.10))
        rows+=lab("formaleta",fm)
        rows+=lab("acero",m_main*BARS[p["cast_bar"]]["kgm"])
    if p["soleras"]:
        vol=L*esp*0.20
        rows+=hormigon(vol,mix)
        m_sol=4*L*1.10
        rows.append(acero_row(m_sol*ws("acero"),"var38"))
        n_est=math.ceil(L/0.25)+1
        rows.append(mk("alambron",n_est*estribo_len(esp,0.20)*0.249,{"wire_m":n_est*estribo_len(esp,0.20)}))
        fm=L*2*0.20
        rows.append(mk("madera_pino",fm*4.0)); rows.append(mk("clavos",fm*0.10))
        rows+=lab("formaleta",fm); rows+=lab("acero",m_sol*BARS["var38"]["kgm"])
    return rows

def calc_zapata(p):
    rows=[]; n=p["n"]; a=p["a"]; b=p["b"]; h=p["h"]
    exc=n*a*b*(h+0.05)
    r=lab("excav_suelto",exc); 
    if r: r[0]["meta"]["met"]=[("excav",exc)]
    rows+=r
    rows+=hormigon(n*a*b*h,p["mix"])
    na=math.ceil(b/p["sep"])+1; nb=math.ceil(a/p["sep"])+1
    m=n*(na*max(a-0.10,0.1)+nb*max(b-0.10,0.1))*ws("acero")
    rows.append(acero_row(m,p["bar"]))
    rows+=lab("acero",m*BARS[p["bar"]]["kgm"])
    if p["formaleta"]:
        fm=n*2*(a+b)*h
        rows.append(mk("madera_pino",fm*4.0)); rows.append(mk("clavos",fm*0.10))
        rows+=lab("formaleta",fm)
    return rows

def _col_viga(p, es_viga):
    rows=[]; n=p["n"]; b=p["b"]; h=p["h"]; L=p["largo"]
    vol=n*b*h*L
    rows+=hormigon(vol,p["mix"])
    m=n*p["nb"]*(L+0.60)*ws("acero")
    rows.append(acero_row(m,p["bar"]))
    n_est=n*(math.ceil(L/p["est_sep"])+1)
    rows.append(mk("alambron",n_est*estribo_len(b,h)*0.249,{"wire_m":n_est*estribo_len(b,h)}))
    fm=n*((2*h+b) if es_viga else 2*(b+h))*L
    rows.append(mk("madera_pino",fm*4.5)); rows.append(mk("clavos",fm*0.12))
    rows+=lab("formaleta",fm); rows+=lab("acero",m*BARS[p["bar"]]["kgm"])
    return rows

def calc_columna(p): return _col_viga(p,False)
def calc_viga(p):    return _col_viga(p,True)

def calc_losa(p):
    rows=[]; L=p["largo"]; A=p["ancho"]; area=L*A; e=p["espesor"]/100.0
    rows+=hormigon(area*e,p["mix"])
    if p["refuerzo"]=="malla":
        r=mk("malla",area*ws("malla")); rows.append(r); rows+=lab("malla",area)
    else:
        sep=p["sep"]
        m=((math.ceil(A/sep)+1)*L+(math.ceil(L/sep)+1)*A)*ws("acero")
        rows.append(acero_row(m,p["bar"])); rows+=lab("acero",m*BARS[p["bar"]]["kgm"])
    fm=area+2*(L+A)*e
    rows.append(mk("madera_pino",fm*5.0)); rows.append(mk("clavos",fm*0.12))
    rows+=lab("formaleta",fm)
    r=mk("arena",0); rows=[x for x in rows if x["q"]>0]
    return rows

def calc_piso(p):
    rows=[]; area=p["area"]
    if p["contrapiso"]:
        rows+=hormigon(area*0.05,"1:3:6")
    key="ceramica" if p["tipo"]=="ceramica" else "porcelanato"
    q=area*ws("ceramica")
    meta={"met":[("piso",area)]}
    if p["m2caja"]>0: meta["caja"]=p["m2caja"]
    rows.append(mk(key,q,meta))
    rows.append(mk("pegapiso",area/4.5)); rows.append(mk("lechada",area*0.5))
    rows+=lab("ceramica",area)
    return rows

def calc_cubierta(p):
    rows=[]; f=math.sqrt(1+(p["pendiente"]/100.0)**2)
    ai=p["area"]*f
    lam=ai*ws("lamina")/2.55
    r=mk("lamina",lam); r["meta"]["met"]=[("cubierta",ai)]; rows.append(r)
    rows.append(mk("tornillo_techo",ai*6))
    if p["cumbrera_ml"]>0: rows.append(mk("cumbrera",math.ceil(p["cumbrera_ml"]/2.44)))
    if p["estructura"]=="madera":
        ml=ai/p["sep_cost"]; pt=ml*1.64
        rows.append(mk("madera_pino",pt)); rows.append(mk("clavos",pt*0.03))
    else:
        rows.append(mk("perfil_metal",ai*8.0))
        rows.append(mk("pint_aceite",ai*8.0/30.0))   # anticorrosivo
    rows+=lab("cubierta",ai)
    return rows

def calc_repello(p):
    rows=[]; area=p["area"]
    rows+=mortero_rows(area*(p["esp"]/1000.0)*1.25,p["prop"])
    if p["afinado"]: rows.append(mk("cem_gris",area*2.0/BOLSA))
    rows+=lab("repello",area)
    return rows

def calc_pintura(p):
    rows=[]; area=p["area"]; manos=p["manos"]
    pk={"latex":"pint_latex","aceite":"pint_aceite"}[p["tipo"]]
    r=mk(pk,area*manos/35.0*ws("pintura")); r["meta"]["met"]=[("pintura",area)]; rows.append(r)
    if p["sellador"]: rows.append(mk("sellador",area/40.0))
    if p["tipo"]=="aceite": rows.append(mk("thinner",area*manos/35.0*0.15))
    rows+=lab("pintura",area*manos/2.0)
    return rows

def calc_cielo(p):
    area=p["area"]
    return [mk("pvc_cielo",area*1.05), mk("perfileria_cielo",area)] + lab("cielo",area)

def calc_excavacion(p):
    vol=p["largo"]*p["ancho"]*p["prof"]*p["n"]
    kind="excav_suelto" if p["suelo"]=="suelto" else "excav_duro"
    rows=lab(kind,vol)
    if rows: rows[0]["meta"]["met"]=[("excav",vol)]
    if p["botada"]: rows.append(mk("volquete",math.ceil(vol*1.25/6.0)))
    return rows

def calc_relleno(p):
    key={"selecto":"mat_selecto","arena":"arena","grava":"grava"}[p["material"]]
    return [mk(key,p["m3"]*1.25)] + lab("relleno",p["m3"])

def calc_concreto(p):
    rows=hormigon(p["m3"],p["mix"])
    if p["formaleta"]>0:
        rows.append(mk("madera_pino",p["formaleta"]*4.5))
        rows.append(mk("clavos",p["formaleta"]*0.12)); rows+=lab("formaleta",p["formaleta"])
    if p["acero_kg"]>0:
        m=p["acero_kg"]/BARS[p["bar"]]["kgm"]
        rows.append(acero_row(m*ws("acero"),p["bar"]))
        rows+=lab("acero",p["acero_kg"])
    return rows

def calc_acero(p):
    m = p["metros"] if p["metros"]>0 else p["barras"]*6.0
    rows=[acero_row(m*ws("acero"),p["bar"])]
    if p["colocado"]: rows+=lab("acero",m*BARS[p["bar"]]["kgm"])
    return rows

def calc_elec(p):
    n=p["puntos"]; rows=[]
    rows.append(mk("cable12",n*8.0*ws("pvc")))
    rows.append(mk("conduit12",n*0.5*ws("pvc")))
    rows.append(mk("caja_rect",n))
    acc=0.15*(n*8.0*eff_price("cable12")["precio"]+n*0.5*eff_price("conduit12")["precio"])
    rows.append(man("Accesorios eléctricos (cinta, conectores, tornillos)",1,"global",acc,"ELÉCTRICO"))
    if p["circuitos"]>0:
        rows.append(mk("breaker_1x20",p["circuitos"]))
        rows.append(mk("tablero8",math.ceil(p["circuitos"]/8.0)))
    rows+=lab("elec",n)
    return rows

def calc_san(p):
    rows=[]; na=p["agua"]; nd=p["desague"]
    if na>0:
        t=na*0.5*ws("pvc"); rows.append(mk("tubo_pvc_12",t))
        rows.append(man("Accesorios PVC presión (codos, tees, unión)",1,"global",
                        0.25*t*eff_price("tubo_pvc_12")["precio"],"SANITARIO"))
    if nd>0:
        t=nd*(2.0/6.0)*ws("pvc"); rows.append(mk("tubo_san_2",t))
        rows.append(mk("tubo_san_4",nd*(1.0/6.0)*ws("pvc")))
        rows.append(man("Accesorios sanitarios (codos, tees, yees, pegamento)",1,"global",
                        0.30*(t*eff_price("tubo_san_2")["precio"]+nd/6.0*eff_price("tubo_san_4")["precio"]),"SANITARIO"))
    rows+=lab("san",na+nd)
    return rows

def calc_artefactos(p):
    rows=[]; tot=0; costo=0
    for k in ("inodoro","lavamanos","fregadero","ducha_elec","griferia"):
        n=p[k]
        if n>0:
            rows.append(mk(k,n)); tot+=n; costo+=n*eff_price(k)["precio"]
    if tot>0:
        rows.append(man("Accesorios de instalación (anillos, mangueras, teflón)",1,"global",0.10*costo,"SANITARIO"))
        rows+=lab("artefacto",tot)
    return rows

def calc_puertas(p):
    key="puerta_madera" if p["tipo"]=="madera" else "puerta_metal"
    rows=[mk(key,p["n"])]
    if p["herrajes"]: rows.append(mk("herrajes",p["n"]))
    rows+=lab("puerta",p["n"])
    return rows

def calc_ventanas(p):
    m2=p["m2"]; rows=[mk("ventana_alum",m2)]
    if m2>0: rows.append(mk("silicon",max(1,math.ceil(m2/4.0))))
    rows+=lab("ventana",m2)
    return rows

def calc_imperm(p):
    rows=[mk("impermeab",p["area"]/2.5*ws("pintura"))]
    rows+=lab("imperm",p["area"])
    return rows

def calc_insumo(p):
    return [mk(p["key"],p["qty"])]

def calc_libre(p):
    return [man(p["desc"],p["qty"],p["unidad"],p["precio"],"VARIOS")]

def calc_jornal(p):
    return [mk(p["oficio"],p["qty"])]

# ---------------------------------------------------------------------------
#  REGISTRO DE TIPOS DE ELEMENTO (campos y valores por defecto)
# ---------------------------------------------------------------------------
def _sel_mix():  return [(k,v["label"]) for k,v in MIXES.items()]
def _sel_mort(): return [(k,v["label"]) for k,v in MORT.items()]
def _sel_bar():  return [(k,v["label"]) for k,v in BARS.items()]

TIPOS = OrderedDict()
def T(key,nombre,campos,calc): TIPOS[key]={"nombre":nombre,"campos":campos,"calc":calc}

T("muro_bloque","Muro de bloque (c/castillos, soleras, repello y pintura)",[
 ("largo","Largo del muro (m)","num",6.0,None),
 ("alto","Alto (m)","num",2.8,None),
 ("espesor","Espesor de bloque (cm)","sel","15",[("10","10 cm"),("15","15 cm"),("20","20 cm")]),
 ("vanos","Vanos a descontar (m²)","num",0.0,None),
 ("prop_pega","Mortero de pega","sel","1:6",_sel_mort()),
 ("castillos","Castillos de confinamiento","bool",True,None),
 ("cast_sep","Separación máx. castillos (m)","num",3.0,None),
 ("cast_b","Castillo — base (m)","num",0.15,None),
 ("cast_h","Castillo — fondo (m)","num",0.20,None),
 ("cast_nb","Barras longitudinales (n)","int",4,None),
 ("cast_bar","Barra longitudinal","sel","var38",_sel_bar()),
 ("est_sep","Separación estribos alambrón (m)","num",0.20,None),
 ("soleras","Solera superior","bool",True,None),
 ("mix_conf","Concreto de confinamiento","sel","1:2:4",_sel_mix()),
 ("repello_caras","Repello (caras)","sel","2",[("0","Sin repello"),("1","1 cara"),("2","2 caras")]),
 ("repello_esp","Espesor repello (mm)","num",15.0,None),
 ("prop_repello","Mortero de repello","sel","1:5",_sel_mort()),
 ("afinado","Afinado de cemento","bool",False,None),
 ("pintura_caras","Pintura (caras)","sel","2",[("0","Sin pintura"),("1","1 cara"),("2","2 caras")]),
 ("pint_tipo","Tipo de pintura","sel","latex",[("latex","Látex"),("aceite","Aceite/esmalte")]),
 ("manos","Manos de pintura","int",2,None),
],calc_muro)

T("zapata","Zapata aislada (excavación + concreto + parrilla)",[
 ("n","Cantidad","int",1,None),
 ("a","Dimensión A (m)","num",1.0,None),
 ("b","Dimensión B (m)","num",1.0,None),
 ("h","Peralte (m)","num",0.30,None),
 ("mix","Dosificación","sel","1:2:4",_sel_mix()),
 ("bar","Barra de parrilla","sel","var12",_sel_bar()),
 ("sep","Separación parrilla (m)","num",0.15,None),
 ("formaleta","Formaleta perimetral","bool",True,None),
],calc_zapata)

T("columna","Columna de concreto",[
 ("n","Cantidad","int",1,None),
 ("b","Sección b (m)","num",0.20,None),
 ("h","Sección h (m)","num",0.20,None),
 ("largo","Altura (m)","num",3.0,None),
 ("nb","Barras longitudinales (n)","int",4,None),
 ("bar","Barra longitudinal","sel","var12",_sel_bar()),
 ("est_sep","Separación estribos (m)","num",0.15,None),
 ("mix","Dosificación","sel","1:2:3",_sel_mix()),
],calc_columna)

T("viga","Viga de concreto",[
 ("n","Cantidad","int",1,None),
 ("b","Ancho (m)","num",0.20,None),
 ("h","Peralte (m)","num",0.30,None),
 ("largo","Longitud (m)","num",4.0,None),
 ("nb","Barras longitudinales (n)","int",4,None),
 ("bar","Barra longitudinal","sel","var12",_sel_bar()),
 ("est_sep","Separación estribos (m)","num",0.15,None),
 ("mix","Dosificación","sel","1:2:3",_sel_mix()),
],calc_viga)

T("losa","Losa de concreto (malla o varilla)",[
 ("largo","Largo (m)","num",6.0,None),
 ("ancho","Ancho (m)","num",4.0,None),
 ("espesor","Espesor (cm)","num",12.0,None),
 ("mix","Dosificación","sel","1:2:4",_sel_mix()),
 ("refuerzo","Refuerzo","sel","malla",[("malla","Malla electrosoldada"),("varilla","Varilla en dos direcciones")]),
 ("bar","Barra (si varilla)","sel","var38",_sel_bar()),
 ("sep","Separación varilla (m)","num",0.20,None),
],calc_losa)

T("piso","Piso cerámico / porcelanato (+ contrapiso)",[
 ("area","Área (m²)","num",20.0,None),
 ("tipo","Acabado","sel","ceramica",[("ceramica","Cerámica"),("porcelanato","Porcelanato")]),
 ("m2caja","m² por caja (0 = sin redondeo)","num",1.8,None),
 ("contrapiso","Contrapiso 5 cm (concreto pobre)","bool",True,None),
],calc_piso)

T("cubierta","Cubierta de lámina aluzinc",[
 ("area","Área en planta (m²)","num",50.0,None),
 ("pendiente","Pendiente (%)","num",15.0,None),
 ("estructura","Estructura","sel","madera",[("madera","Costanera de madera 2×3"),("metal","Perfín metálico")]),
 ("sep_cost","Separación costaneras (m)","num",0.60,None),
 ("cumbrera_ml","Cumbrera (m lineales)","num",6.0,None),
],calc_cubierta)

T("repello","Repello / afinado (área suelta)",[
 ("area","Área total (m²)","num",30.0,None),
 ("esp","Espesor (mm)","num",15.0,None),
 ("prop","Mortero","sel","1:5",_sel_mort()),
 ("afinado","Afinado de cemento","bool",False,None),
],calc_repello)

T("pintura","Pintura (área suelta)",[
 ("area","Área (m²)","num",40.0,None),
 ("manos","Manos","int",2,None),
 ("tipo","Tipo","sel","latex",[("latex","Látex"),("aceite","Aceite/esmalte")]),
 ("sellador","Aplicar sellador","bool",True,None),
],calc_pintura)

T("cielo","Cielo raso PVC",[("area","Área (m²)","num",20.0,None)],calc_cielo)

T("excavacion","Excavación manual",[
 ("largo","Largo (m)","num",5.0,None),
 ("ancho","Ancho (m)","num",0.40,None),
 ("prof","Profundidad (m)","num",0.60,None),
 ("n","Cantidad","int",1,None),
 ("suelo","Suelo","sel","suelto",[("suelto","Suelto / blando"),("duro","Duro / compacto")]),
 ("botada","Botar material sobrante","bool",False,None),
],calc_excavacion)

T("relleno","Relleno compactado",[
 ("m3","Volumen compacto (m³)","num",5.0,None),
 ("material","Material","sel","selecto",[("selecto","Selecto"),("arena","Arena"),("grava","Grava")]),
],calc_relleno)

T("concreto","Concreto suelto (por m³)",[
 ("m3","Volumen (m³)","num",1.0,None),
 ("mix","Dosificación","sel","1:2:4",_sel_mix()),
 ("formaleta","Formaleta (m², 0=no)","num",0.0,None),
 ("acero_kg","Acero embebido (kg, 0=no)","num",0.0,None),
 ("bar","Barra del acero","sel","var12",_sel_bar()),
],calc_concreto)

T("acero","Acero de refuerzo suelto",[
 ("bar","Barra","sel","var38",_sel_bar()),
 ("metros","Metros totales (0 = usar conteo)","num",0.0,None),
 ("barras","Barras de 6 m (conteo)","num",0.0,None),
 ("colocado","Incluir habilitado y colocado","bool",True,None),
],calc_acero)

T("elec_puntos","Instalación eléctrica (por salidas)",[
 ("puntos","Salidas / puntos (n)","int",10,None),
 ("circuitos","Circuitos en tablero (n)","int",4,None),
],calc_elec)

T("san_puntos","Instalación sanitaria (puntos agua/desagüe)",[
 ("agua","Puntos de agua (n)","int",4,None),
 ("desague","Puntos de desagüe (n)","int",3,None),
],calc_san)

T("artefactos","Artefactos sanitarios",[
 ("inodoro","Inodoros (n)","int",1,None),
 ("lavamanos","Lavamanos (n)","int",1,None),
 ("fregadero","Fregaderos (n)","int",1,None),
 ("ducha_elec","Duchas eléctricas (n)","int",0,None),
 ("griferia","Griferías (n)","int",1,None),
],calc_artefactos)

T("puertas","Puertas",[
 ("n","Cantidad","int",1,None),
 ("tipo","Tipo","sel","madera",[("madera","Madera tambor c/marco"),("metal","Metálica exterior")]),
 ("herrajes","Incluir herrajes","bool",True,None),
],calc_puertas)

T("ventanas","Ventanas de aluminio",[("m2","Área total (m²)","num",4.0,None)],calc_ventanas)

T("imperm","Impermeabilización acrílica",[("area","Área (m²)","num",20.0,None)],calc_imperm)

T("insumo","Insumo del catálogo (cantidad directa)",[
 ("key","Insumo","sel","cem_g,None",None),   # opciones se generan dinámicamente
 ("qty","Cantidad","num",1.0,None),
],calc_insumo)

T("libre","Partida libre (descripción y precio manual)",[
 ("desc","Descripción","text","Partida varios",None),
 ("qty","Cantidad","num",1.0,None),
 ("unidad","Unidad","sel","unidad",[(u,u) for u in ["unidad","m","m2","m3","kg","gal","bolsa","viaje","dia","global","jornal"]]),
 ("precio","Precio unitario (L)","num",100.0,None),
],calc_libre)

T("jornal","Jornales sueltos (mano de obra)",[
 ("oficio","Oficio","sel","mo_albanil",[(k,CATD[k]["nombre"]) for k in CATD if k.startswith("mo_")]),
 ("qty","Jornales","num",1.0,None),
],calc_jornal)

# ---------------------------------------------------------------------------
#  PROYECTOS
# ---------------------------------------------------------------------------
def proj_get(pid=None):
    if pid is None: pid = meta_get("activo")
    if not pid: return None
    r = db_q("SELECT * FROM projects WHERE id=?", (pid,))
    if not r: return None
    p = dict(r[0]); p["elementos"]=json.loads(p["data"] or "[]"); return p

def proj_save(p):
    db_exec("UPDATE projects SET nombre=?,ciudad=?,area=?,tipo=?,data=?,modif=? WHERE id=?",
            (p["nombre"],p["ciudad"],p["area"],p["tipo"],
             json.dumps(p["elementos"],ensure_ascii=False),now_iso(),p["id"]))

def proj_activo():
    p = proj_get()
    if p: return p
    r = db_q("SELECT id FROM projects ORDER BY id LIMIT 1")
    if r: meta_set("activo",r[0]["id"]); return proj_get(r[0]["id"])
    return None

def seed_demo():
    if meta_get("sembrado"): return
    meta_set("sembrado","1")
    elems=[
     {"id":"d1","tipo":"muro_bloque","nombre":"Muros perimetrales e interiores","mult":1,
      "params":norm_params("muro_bloque",{"largo":28,"alto":2.8,"espesor":"15","vanos":8.4})},
     {"id":"d2","tipo":"zapata","nombre":"Zapatas Z-1 (1.00×1.00×0.30)","mult":1,
      "params":norm_params("zapata",{"n":8})},
     {"id":"d3","tipo":"cubierta","nombre":"Techo a dos aguas","mult":1,
      "params":norm_params("cubierta",{"area":54,"pendiente":15,"cumbrera_ml":7})},
     {"id":"d4","tipo":"piso","nombre":"Piso cerámico interior","mult":1,
      "params":norm_params("piso",{"area":48})},
     {"id":"d5","tipo":"elec_puntos","nombre":"Salidas eléctricas","mult":1,
      "params":norm_params("elec_puntos",{"puntos":14,"circuitos":4})},
     {"id":"d6","tipo":"san_puntos","nombre":"Red agua y desagüe","mult":1,
      "params":norm_params("san_puntos",{"agua":5,"desague":4})},
     {"id":"d7","tipo":"artefactos","nombre":"Aparatos sanitarios","mult":1,
      "params":norm_params("artefactos",{})},
     {"id":"d8","tipo":"puertas","nombre":"Puertas interiores","mult":1,
      "params":norm_params("puertas",{"n":4})},
     {"id":"d9","tipo":"ventanas","nombre":"Ventanería","mult":1,
      "params":norm_params("ventanas",{"m2":6.0})},
    ]
    db_exec("INSERT INTO projects(nombre,ciudad,area,tipo,data,creado,modif) VALUES(?,?,?,?,?,?,?)",
            ("VIVIENDA EJEMPLO 48 m² (editable)","Tegucigalpa",48.0,"Vivienda",
             json.dumps(elems,ensure_ascii=False),now_iso(),now_iso()))
    r=db_q("SELECT id FROM projects ORDER BY id DESC LIMIT 1")
    meta_set("activo",r[0]["id"])
    log("Proyecto de ejemplo creado — puede editarlo o borrarlo")

# ---------------------------------------------------------------------------
#  AGREGACIÓN · REDONDEO DE COMPRA · COSTOS · MÉTRICAS
# ---------------------------------------------------------------------------
def round_qty(q, unidad, meta):
    if meta.get("caja",0)>0:
        cajas=math.ceil(q/meta["caja"]); return cajas*meta["caja"], f"{cajas} cajas de {fq(meta['caja'])} m²"
    r=UNIT_ROUND.get(unidad,"none")
    if r=="ceil":  return float(math.ceil(q-1e-9)),""
    if r=="medio": return math.ceil(q*2-1e-9)/2.0,""
    if r=="cuarto":return math.ceil(q*4-1e-9)/4.0,""
    return round(q,2),""

def aggregate(p):
    s=settings_get(); fx=fx_actual()["rate"]
    mats={}; labs_={}; equ={}; rebar={}; wire_m=0.0; manuals=[]
    met={"concreto":0.0,"mortero":0.0,"muro":0.0,"bloque":0.0,"piso":0.0,
         "pintura":0.0,"excav":0.0,"cubierta":0.0}
    for el in p["elementos"]:
        t=el["tipo"]
        if t not in TIPOS: continue
        prm=norm_params(t,el.get("params",{}))
        try: rows=TIPOS[t]["calc"](prm)
        except Exception as e:
            log(f"Error calculando «{el.get('nombre','?')}»: {e}","ERROR"); continue
        mult=N(el.get("mult",1),1)
        for r in rows:
            r["q"]*=mult
            for tag,v in r["meta"].get("met",[]): met[tag]=met.get(tag,0)+v*mult
            if r["q"]<=1e-9: continue
            if r["meta"].get("bar"):
                rebar[r["k"]]=rebar.get(r["k"],0)+r["q"]; continue
            if r["meta"].get("wire_m"):
                wire_m+=r["meta"]["wire_m"]*mult
            if r["k"] is None:
                manuals.append(r); continue
            cat=r["cat"]
            bucket = labs_ if cat=="MANO DE OBRA" else (equ if cat=="EQUIPO" else mats)
            if r["k"] not in bucket: bucket[r["k"]]={"q":0.0,"meta":{}}
            bucket[r["k"]]["q"]+=r["q"]
            if r["meta"].get("caja"): bucket[r["k"]]["meta"]["caja"]=r["meta"]["caja"]
    # acero → barras de 6 m
    acero_kg=0.0; varillas=0
    for bk,m in rebar.items():
        kg=m*BARS[bk]["kgm"]; acero_kg+=kg; bars=math.ceil(m/6.0-1e-9); varillas+=bars
        mats[bk]={"q":bars,"meta":{"extra":f"{fq(m)} m · {fq(kg)} kg · {kg/KG_QQ:,.2f} qq",
                                   "forced_unit":"varilla 6 m"}}
    if wire_m>0:
        mats["alambron"]={"q":wire_m*0.249,"meta":{}}
        acero_kg+=wire_m*0.249
    if s["amarre_auto"] and acero_kg>0:
        e=mats.setdefault("alambre_amarre",{"q":0,"meta":{}}); e["q"]+=acero_kg*0.025
    # equipo automático
    if s["equipo_auto"]:
        volc=met["concreto"]; volm=met["mortero"]
        if volc+volm>0:
            e=equ.setdefault("mezcladora",{"q":0,"meta":{"auto":True}})
            e["q"]=max(e["q"],math.ceil((volc+volm)/5.0))
        if volc>3:
            e=equ.setdefault("vibrador",{"q":0,"meta":{"auto":True}})
            e["q"]=max(e["q"],math.ceil(volc/8.0))
        if met["muro"]>15:
            e=equ.setdefault("andamio",{"q":0,"meta":{"auto":True}})
            e["q"]=max(e["q"],math.ceil(met["muro"]/40.0))
    # construir líneas finales
    def lineas(bucket, es_mo=False):
        out=[]
        items=items_all()
        for k,d in bucket.items():
            it=items.get(k)
            if not it: continue
            u=d["meta"].get("forced_unit",it["unidad"])
            qc,nota=round_qty(d["q"],it["unidad"],d["meta"])
            if d["meta"].get("forced_unit"): qc=d["q"]; nota=d["meta"].get("extra","")
            ep=eff_price(k)
            out.append({"k":k,"nombre":it["nombre"],"cat":it["cat"],"u":u,
                        "neto":d["q"],"compra":qc,"pu":ep["precio"],"total":qc*ep["precio"],
                        "fuente":ep["fuente"],"fecha":ep["fecha"],"clase":ep["clase"],
                        "nota":nota or d["meta"].get("extra",""),"auto":d["meta"].get("auto",False)})
        out.sort(key=lambda x:(CATS.index(x["cat"]) if x["cat"] in CATS else 99, x["nombre"]))
        return out
    Lmat=lineas(mats); Lmo=lineas(labs_,True); Leq=lineas(equ)
    for r in manuals:
        qc,_=round_qty(r["q"],r["u"],{})
        Lmat.append({"k":None,"nombre":r["d"],"cat":r["cat"],"u":r["u"],"neto":r["q"],
                     "compra":qc,"pu":r["pu"],"total":qc*r["pu"],"fuente":"PARTIDA LIBRE",
                     "fecha":hoy(),"clase":"LIBRE","nota":"","auto":False})
    sub_m=sum(x["total"] for x in Lmat); sub_mo=sum(x["total"] for x in Lmo)
    sub_eq=sum(x["total"] for x in Leq)
    directo=sub_m+sub_mo+sub_eq
    A=directo*s["adm"]/100.0; I=directo*s["imp"]/100.0; U=directo*s["uti"]/100.0
    subtot=directo+A+I+U
    isv=subtot*s["isv"]/100.0 if s["isv_on"] else 0.0
    total=subtot+isv
    cem=next((x["compra"] for x in Lmat if x["k"]=="cem_gris"),0)
    met.update({"acero_kg":acero_kg,"acero_qq":acero_kg/KG_QQ,"varillas":varillas,"cemento":cem})
    area=N(p.get("area",0),0)
    return {"mat":Lmat,"mo":Lmo,"eq":Leq,"sub_m":sub_m,"sub_mo":sub_mo,"sub_eq":sub_eq,
            "directo":directo,"A":A,"I":I,"U":U,"isv":isv,"total":total,
            "m2":total/area if area>0 else 0,"area":area,"met":met,"fx":fx,
            "fx_src":fx_actual()["source"],"fx_ts":fx_actual()["ts"],"s":s}

def coste_rapido(el):
    t=el["tipo"]
    if t not in TIPOS: return 0.0
    prm=norm_params(t,el.get("params",{})); tot=0.0
    try: rows=TIPOS[t]["calc"](prm)
    except Exception: return 0.0
    mult=N(el.get("mult",1),1)
    for r in rows:
        q=r["q"]*mult
        if r["meta"].get("bar"):
            tot+=math.ceil(q/6.0)*eff_price(r["k"])["precio"]
        elif r["k"]: tot+=q*eff_price(r["k"])["precio"]
        elif r["pu"] is not None: tot+=q*r["pu"]
    return tot

def advisor(p, ag):
    W=[]; s=ag["s"]; met=ag["met"]
    sin=[x["nombre"] for x in ag["mat"]+ag["mo"]+ag["eq"] if x["pu"]<=0]
    if sin: W.append(("ERROR","SIN PRECIO: "+", ".join(sin[:6])+("…" if len(sin)>6 else "")))
    if not p["elementos"]: W.append(("INFO","Proyecto vacío — agregue elementos para cuantificar."))
    if met["concreto"]>0:
        ratio=met["acero_kg"]/met["concreto"]
        if ratio>180: W.append(("AVISO",f"Acero/concreto = {ratio:.0f} kg/m³ — inusualmente alto. Verifique secciones y separaciones."))
        elif ratio<35 and met["acero_kg"]>0: W.append(("INFO",f"Acero/concreto = {ratio:.0f} kg/m³ — estructura poco armada. Verifique diseño estructural."))
    for el in p["elementos"]:
        prm=norm_params(el["tipo"],el.get("params",{})) if el["tipo"] in TIPOS else {}
        if el["tipo"]=="losa" and prm.get("espesor",12)<8:
            W.append(("AVISO",f"«{el['nombre']}»: espesor de losa < 8 cm — verifique diseño."))
        if el["tipo"]=="muro_bloque":
            esp=prm.get("espesor",15)/100.0
            if esp>0 and prm.get("alto",0)/esp>25:
                W.append(("AVISO",f"«{el['nombre']}»: esbeltez alto/espesor > 25 — revise confinamiento."))
            if not prm.get("castillos"):
                W.append(("INFO",f"«{el['nombre']}»: muro sin castillos de confinamiento."))
    if s["ws"]["bloque"]<3: W.append(("INFO","Desperdicio de bloque < 3% — lo usual en Honduras es 5%."))
    fx=fx_actual()
    if fx["ts"]=="—": W.append(("AVISO","Tipo de cambio sin actualizar — vaya a RED y actualice."))
    else:
        try:
            d=(datetime.now()-datetime.fromisoformat(fx["ts"])).days
            if d>3: W.append(("AVISO",f"Tipo de cambio de hace {d} días — actualice en RED."))
        except Exception: pass
    n_ov=db_q("SELECT COUNT(*) c FROM override")[0]["c"]
    if n_ov==0 and dias_desde(FECHA_BASE)>200:
        W.append(("INFO","Catálogo operando solo con referencias envejecidas — busque precios en RED o pegue una cotización."))
    if ag["m2"]>0:
        if ag["m2"]<6000: W.append(("AVISO",f"Costo/m² = {fmtL(ag['m2'])} — inusualmente bajo para Honduras. Revique partidas faltantes."))
        elif ag["m2"]>30000: W.append(("INFO",f"Costo/m² = {fmtL(ag['m2'])} — rango alto; corresponde a acabados de lujo o error de cantidades."))
    if ag["sub_mo"]<=0 and p["elementos"]: W.append(("AVISO","Presupuesto sin mano de obra."))
    if not s["isv_on"]: W.append(("INFO","ISV (15%) desactivado — el total no incluye impuesto de venta."))
    if met["excav"]>15: W.append(("INFO",f"Excavación {fq(met['excav'])} m³ — confirme si requiere botada (volquete)."))
    return W

# ---------------------------------------------------------------------------
#  HTML — INTERFAZ
# ---------------------------------------------------------------------------
CSS="""
body{background:#C0C0C0;color:#000;font-family:"Times New Roman",serif;margin:8px;font-size:15px}
pre{font-family:"Courier New",monospace;font-size:12px;line-height:1.05;margin:4px 0}
.logo{font-size:11px;color:#000080}
.sub{font-family:"Courier New",monospace;font-weight:bold;font-size:13px;margin:2px 0 6px}
table{border-collapse:collapse;background:#FFF;margin:4px 0}
td,th{border:1px solid #000;padding:3px 6px;font-family:"Courier New",monospace;font-size:13px;vertical-align:top}
th{background:#000080;color:#FFF;text-align:left;font-size:12px}
.barra{background:#000080;color:#FFF;font-weight:bold;padding:4px 8px;font-family:"Courier New",monospace;border:2px outset #DFDFDF;margin:16px 0 6px;font-size:14px}
input,select,textarea{font-family:"Courier New",monospace;font-size:13px;background:#FFF;border:2px inset #DFDFDF;padding:2px}
input[type=checkbox]{border:none}
button,.btn{font-family:"Courier New",monospace;font-size:13px;background:#C0C0C0;border:2px outset #DFDFDF;padding:3px 10px;font-weight:bold;cursor:pointer;text-decoration:none;color:#000 !important;display:inline-block}
button:active,.btn:active{border-style:inset}
a{color:#0000EE}a:visited{color:#551A8B}
.alerta{background:#FFFF00;border:2px solid #000;padding:6px;margin:6px 0;font-family:"Courier New",monospace;font-size:13px}
.err{background:#FF0000;color:#FFF;border:2px solid #000;padding:6px;margin:4px 0;font-family:"Courier New",monospace;font-size:13px;font-weight:bold}
.ok{color:#008000;font-weight:bold}
.num{text-align:right}
.totalrow td{background:#000;color:#00FF00;font-weight:bold;font-size:14px}
.subrow td{background:#E0E0E0;font-weight:bold}
.marq{background:#000;color:#00FF00;font-family:"Courier New",monospace;padding:3px;border:2px inset #DFDFDF;font-size:13px}
.contador{background:#000;color:#00FF00;padding:2px 8px;font-family:"Courier New",monospace;border:2px inset #DFDFDF;letter-spacing:3px}
.parp{animation:parp 1s steps(2,start) infinite}
@keyframes parp{to{visibility:hidden}}
hr{border:0;border-top:3px double #000;margin:12px 0}
fieldset{border:2px groove #DFDFDF;margin:8px 0;padding:8px}
legend{font-family:"Courier New",monospace;font-weight:bold;font-size:13px}
.small{font-size:11px;font-family:"Courier New",monospace}
.badge{border:2px outset #DFDFDF;background:#E0E0E0;padding:1px 6px;font-family:"Courier New",monospace;font-size:11px;font-weight:bold}
.nav td{border:none;background:#C0C0C0;padding:2px}
h1{font-size:22px;margin:6px 0}h2{font-size:18px;margin:6px 0}
.fnd{background:#FFFFCC}
@media print{.noprint{display:none !important}body{background:#FFF}}
"""
LOGO=r"""
 ██████╗ ████████╗ ██████╗        ██╗  ██╗ ███╗   ██╗
██╔═══██╗╚══██╔══╝██╔═══██╗       ██║  ██║ ████╗  ██║
██║   ██║   ██║   ██║   ██║ █████╗███████║ ██╔██╗ ██║
██║▄▄ ██║   ██║   ██║   ██║ ╚════╝██╔══██║ ██║╚██╗██║
╚██████╔╝   ██║   ╚██████╔╝       ██║  ██║ ██║ ╚████║
 ╚══▀▀═╝    ╚═╝    ╚═════╝        ╚═╝  ╚═╝ ╚═╝  ╚═══╝"""

NAV=[("/","PROYECTO"),("/catalogo","CATÁLOGO"),("/red","RED·PRECIOS"),
     ("/cotizacion","COTIZACIONES"),("/proyectos","PROYECTOS"),
     ("/ajustes","AJUSTES"),("/reporte","REPORTE"),("/ayuda","AYUDA")]

def ticker():
    fx=fx_actual(); p=proj_activo()
    txt=f"★ USD/HNL: L {fx['rate']:.4f} ({esc(fx['source'])} · {esc(fx['ts'])}) "
    if p:
        ag=aggregate(p)
        txt+=f"★ PROYECTO: {esc(p['nombre'])} ★ TOTAL: {fmtL(ag['total'])} ({fmtU(ag['total'],fx['rate'])}) "
    txt+=f"★ {len(items_all())} INSUMOS EN CATÁLOGO ★ {datetime.now().strftime('%d/%m/%Y %H:%M')} ★ HONDURAS C.A. ★"
    return f'<div class="marq"><marquee scrollamount="4">{txt}</marquee></div>'

def page(titulo, cuerpo, refresh=None, activo="/"):
    mr=f'<meta http-equiv="refresh" content="{refresh}">' if refresh else ""
    navcells="".join(
        f'<td><a class="btn" href="{u}"'+(f' style="text-decoration:underline"' if u==activo else "")+f'>{n}</a></td>'
        for u,n in NAV)
    up=int(time.time()-INICIO); uptime=f"{up//3600:02d}:{(up%3600)//60:02d}:{up%60:02d}"
    visitas=meta_get("visitas","0")
    return f"""<!DOCTYPE html><html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{APP} — {esc(titulo)}</title>{mr}<style>{CSS}</style></head><body>
<pre class="logo">{LOGO}</pre>
<div class="sub">SISTEMA DE CUANTIFICACIÓN Y PRESUPUESTO DE OBRA · REPÚBLICA DE HONDURAS · v{VERSION}</div>
{ticker()}
<table class="nav" width="100%"><tr>{navcells}</tr></table>
<hr>
{cuerpo}
<hr>
<table width="100%"><tr>
<td style="border:none;background:#C0C0C0" class="small">
SERVIDOR LOCAL 127.0.0.1:{PUERTO} · ACTIVO {uptime} · DATOS: {esc(DATA_DIR)}<br>
SESIONES: <span class="contador">{int(visitas):07d}</span>
<span class="badge">800×600 OK</span> <span class="badge">SIN COOKIES</span>
<span class="badge">100% LOCAL</span> <span class="badge">HECHO EN HONDURAS</span>
</td><td style="border:none;background:#C0C0C0;text-align:right">
<form method="POST" action="/apagar" onsubmit="return confirm('¿Detener el servidor local?')">
<button>■ APAGAR SERVIDOR</button></form>
</td></tr></table>
<div class="small">LOS PRECIOS DE REFERENCIA DEBEN VERIFICARSE CON SU PROVEEDOR. ESTE SISTEMA NO SUSTITUYE EL DISEÑO ESTRUCTURAL PROFESIONAL.</div>
</body></html>"""

def barra(t): return f'<div class="barra">▓▒░ {esc(t)} ░▒▓</div>'

def campo_html(name,label,kind,val,opts,items=None):
    if kind=="bool":
        c="checked" if val else ""
        return f'<tr><td>{esc(label)}</td><td><input type="checkbox" name="{name}" {c}></td></tr>'
    if kind=="sel":
        if name=="key" and items: opts=[(k,it["nombre"]) for k,it in sorted(items.items(),key=lambda x:x[1]["nombre"])]
        o="".join(f'<option value="{esc(v)}"'+(" selected" if str(v)==str(val) else "")+f'>{esc(l)}</option>' for v,l in (opts or []))
        return f'<tr><td>{esc(label)}</td><td><select name="{name}">{o}</select></td></tr>'
    if kind=="text":
        return f'<tr><td>{esc(label)}</td><td><input type="text" name="{name}" value="{esc(val)}" size="46"></td></tr>'
    step='step="any"' if kind=="num" else 'step="1"'
    return f'<tr><td>{esc(label)}</td><td><input type="number" {step} name="{name}" value="{esc(val)}" size="12"></td></tr>'

# ---------------------------------------------------------------------------
#  PÁGINAS
# ---------------------------------------------------------------------------
def pg_inicio(qs):
    meta_set("visitas", int(meta_get("visitas","0"))+1)
    p=proj_activo()
    if not p:
        return page("PROYECTO", barra("SIN PROYECTO")+
          '<div class="alerta">No hay proyectos. <a href="/proyectos">CREE UNO NUEVO →</a></div>',activo="/")
    ag=aggregate(p); s=ag["s"]; fx=ag["fx"]; met=ag["met"]
    msg=qs.get("msg","")
    h=[barra(f"PROYECTO ACTIVO ► {p['nombre']}")]
    if msg: h.append(f'<div class="alerta">{esc(msg)}</div>')
    h.append(f"""<table><tr><td>CIUDAD: <b>{esc(p['ciudad'])}</b></td>
<td>TIPO: <b>{esc(p['tipo'])}</b></td><td>ÁREA: <b>{fq(N(p['area']))} m²</b></td>
<td>MONEDA: <b>{esc(s['moneda'])}</b> · FX L {fx:.4f}</td>
<td><a class="btn" href="/proyectos">CAMBIAR / EDITAR</a></td></tr></table>""")
    # resumen de cuantificación
    h.append(barra("RESUMEN DE CUANTIFICACIÓN"))
    h.append(f"""<table width="100%"><tr>
<td>CONCRETO<br><b>{fq(met['concreto'])} m³</b></td>
<td>MORTERO<br><b>{fq(met['mortero'])} m³</b></td>
<td>CEMENTO<br><b>{fq(met['cemento'])} bolsas</b></td>
<td>ACERO<br><b>{fq(met['acero_kg'])} kg · {met['acero_qq']:,.2f} qq</b><br><span class="small">{met['varillas']} varillas 6 m</span></td>
<td>BLOQUES<br><b>{fq(met['bloque'])} u</b></td>
<td>MURO<br><b>{fq(met['muro'])} m²</b></td>
<td>EXCAV.<br><b>{fq(met['excav'])} m³</b></td>
</tr></table>""")
    # elementos
    h.append(barra("ELEMENTOS DE OBRA"))
    h.append('<table width="100%"><tr><th>#</th><th>TIPO</th><th>DESCRIPCIÓN</th><th>MULT.</th><th>PARÁMETROS</th><th class="num">COSTO APROX.</th><th>ACCIONES</th></tr>')
    for i,el in enumerate(p["elementos"],1):
        t=el["tipo"]; tn=TIPOS[t]["nombre"] if t in TIPOS else t
        prm=norm_params(t,el.get("params",{})) if t in TIPOS else {}
        spec=TIPOS[t]["campos"] if t in TIPOS else []
        resumen=" · ".join(f"{c[0]}={fq(prm[c[0]]) if c[2] in('num','int') else ('Sí' if prm[c[0]] else 'No') if c[2]=='bool' else prm[c[0]]}" for c in spec[:4])
        h.append(f"""<tr><td>{i}</td><td class="small">{esc(tn)}</td><td><b>{esc(el['nombre'])}</b></td>
<td class="num">{fq(N(el.get('mult',1),1))}</td><td class="small">{esc(resumen)}…</td>
<td class="num">{fmtL(coste_rapido(el))}</td>
<td><a class="btn" href="/elemento_form?tipo={t}&eid={el['id']}">EDITAR</a>
<form style="display:inline" method="POST" action="/elemento_duplicar"><input type="hidden" name="eid" value="{el['id']}"><button>×</button></form>
<form style="display:inline" method="POST" action="/elemento_borrar" onsubmit="return confirm('¿Eliminar elemento?')"><input type="hidden" name="eid" value="{el['id']}"><button>DEL</button></form></td></tr>""")
    h.append("</table>")
    quick=["muro_bloque","zapata","columna","viga","losa","piso","cubierta","excavacion","elec_puntos","san_puntos"]
    h.append("<p><b>AGREGAR:</b> "+" ".join(f'<a class="btn" href="/elemento_form?tipo={t}">+{t.split("_")[0].upper()}</a>' for t in quick))
    opts="".join(f'<option value="{k}">{esc(v["nombre"])}</option>' for k,v in TIPOS.items())
    h.append(f""" <form style="display:inline" method="GET" action="/elemento_form">
<select name="tipo">{opts}</select><button>+ AGREGAR ELEMENTO</button></form></p>""")
    # BOM
    def tabla_lineas(lineas_,titulo,sub):
        o=[barra(titulo),'<table width="100%"><tr><th>CATEGORÍA</th><th>INSUMO</th><th>UNIDAD</th><th class="num">CANT. NETA</th><th class="num">CANT. COMPRA</th><th class="num">P. UNIT.</th><th class="num">TOTAL L</th><th>FUENTE / FECHA</th></tr>']
        for x in lineas:
            sin=' <span class="err parp" style="padding:0 4px">SIN PRECIO</span>' if x["pu"]<=0 else ""
            nota=f'<br><span class="small">{esc(x["nota"])}</span>' if x["nota"] else ""
            auto=' <span class="badge">AUTO</span>' if x["auto"] else ""
            o.append(f"""<tr><td class="small">{esc(x['cat'])}</td><td>{esc(x['nombre'])}{sin}{auto}{nota}</td>
<td>{esc(x['u'])}</td><td class="num">{fq(x['neto'])}</td><td class="num"><b>{fq(x['compra'])}</b></td>
<td class="num">{fmtL(x['pu'])}</td><td class="num">{fmtL(x['total'])}</td>
<td class="small">{esc(x['clase'])} · {esc(x['fuente'])}<br>{esc(x['fecha'])}</td></tr>""")
        o.append(f'<tr class="subrow"><td colspan="6">SUBTOTAL {esc(titulo)}</td><td class="num">{fmtL(sub)}</td><td>{fmtU(sub,fx)}</td></tr></table>')
        return "".join(o)
    h.append(tabla_lineas(ag["mat"],"LISTA DE MATERIALES (BOM)",ag["sub_m"]))
    h.append(tabla_lineas(ag["mo"],"MANO DE OBRA (JORNALES)",ag["sub_mo"]))
    h.append(tabla_lineas(ag["eq"],"EQUIPO Y ALQUILERES",ag["sub_eq"]))
    # totales
    h.append(barra("PRESUPUESTO — ROLLUP"))
    h.append(f"""<table width="60%">
<tr><td>COSTO DIRECTO (Materiales + M.O. + Equipo)</td><td class="num">{fmtL(ag['directo'])}</td><td class="num">{fmtU(ag['directo'],fx)}</td></tr>
<tr><td>Administración ({s['adm']:g}%)</td><td class="num">{fmtL(ag['A'])}</td><td></td></tr>
<tr><td>Imprevistos ({s['imp']:g}%)</td><td class="num">{fmtL(ag['I'])}</td><td></td></tr>
<tr><td>Utilidad ({s['uti']:g}%)</td><td class="num">{fmtL(ag['U'])}</td><td></td></tr>
<tr><td>ISV ({s['isv']:g}%){'' if s['isv_on'] else ' — DESACTIVADO'}</td><td class="num">{fmtL(ag['isv'])}</td><td></td></tr>
<tr class="totalrow"><td>TOTAL PRESUPUESTO</td><td class="num">{fmtL(ag['total'])}</td><td class="num">{fmtU(ag['total'],fx)}</td></tr>
<tr><td>COSTO POR m² ({fq(ag['area'])} m²)</td><td class="num">{fmtL(ag['m2']) if ag['area']>0 else '—'}</td><td class="num">{fmtU(ag['m2'],fx) if ag['area']>0 else '—'}</td></tr>
</table>""")
    # asistente
    W=advisor(p,ag)
    if W:
        h.append(barra("ASISTENTE TÉCNICO"))
        for niv,txt in W:
            cls="err" if niv=="ERROR" else "alerta"
            h.append(f'<div class="{cls}">[{niv}] {esc(txt)}</div>')
    h.append(f"""<p><a class="btn" href="/reporte">▓ REPORTE IMPRIMIBLE</a>
<a class="btn" href="/export_bom.csv">↓ BOM .CSV</a>
<a class="btn" href="/export_presupuesto.csv">↓ PRESUPUESTO .CSV</a>
<a class="btn" href="/export_proyecto.json">↓ PROYECTO .JSON</a>
<a class="btn" href="/red">↻ ACTUALIZAR PRECIOS EN RED</a>
<a class="btn" href="/cotizacion">✎ PEGAR COTIZACIÓN</a></p>""")
    return page("PROYECTO","".join(h),activo="/")

def pg_elemento_form(qs):
    t=qs.get("tipo","muro_bloque")
    if t not in TIPOS: return page("ERROR",'<div class="err">Tipo desconocido.</div>')
    eid=qs.get("eid",""); p=proj_activo(); el=None
    if p and eid:
        el=next((e for e in p["elementos"] if e["id"]==eid),None)
    prm=norm_params(t,el["params"]) if el else norm_params(t,{})
    nombre=el["nombre"] if el else TIPOS[t]["nombre"]
    mult=N(el.get("mult",1),1) if el else 1
    h=[barra(("EDITAR" if el else "NUEVO")+" ELEMENTO — "+TIPOS[t]["nombre"])]
    h.append(f"""<form method="POST" action="/elemento_guardar">
<input type="hidden" name="tipo" value="{t}"><input type="hidden" name="eid" value="{esc(eid)}">
<table width="100%">
<tr><td>Descripción del elemento</td><td><input type="text" name="nombre" value="{esc(nombre)}" size="60"></td></tr>
<tr><td>Multiplicador (repeticiones del elemento)</td><td><input type="number" step="any" name="mult" value="{mult}"></td></tr>""")
    for (name,label,kind,default,opts) in TIPOS[t]["campos"]:
        h.append(campo_html(name,label,kind,prm[name],opts,items_all()))
    h.append('</table><p><button>▓ GUARDAR ELEMENTO</button> <a class="btn" href="/">CANCELAR</a></p></form>')
    h.append('<div class="small">Las fórmulas de cada ensamblaje están documentadas en AYUDA. Desperdicios y rendimientos se editan en AJUSTES.</div>')
    return page("ELEMENTO","".join(h),activo="/")

def guardar_elemento(form):
    p=proj_activo()
    if not p: return ("redirect","/proyectos")
    t=form.get("tipo","")
    if t not in TIPOS: return ("redirect","/?msg=Tipo+inválido")
    prm={}
    for (name,label,kind,default,opts) in TIPOS[t]["campos"]:
        if kind=="bool": prm[name]= name in form
        elif kind in ("num","int"): prm[name]=N(form.get(name),default)
        else: prm[name]=form.get(name,str(default))
    eid=form.get("eid","") or uuid.uuid4().hex[:8]
    el={"id":eid,"tipo":t,"nombre":form.get("nombre",TIPOS[t]["nombre"])[:120],
        "mult":max(N(form.get("mult"),1),0.0),"params":prm}
    idx=next((i for i,e in enumerate(p["elementos"]) if e["id"]==eid),None)
    if idx is None: p["elementos"].append(el)
    else: p["elementos"][idx]=el
    proj_save(p)
    return ("redirect","/?msg=Elemento+guardado")

def pg_catalogo(qs):
    items=items_all(); q=qs.get("q","").strip().lower()
    h=[barra(f"CATÁLOGO MAESTRO — {len(items)} INSUMOS · PRECIOS EN LEMPIRAS")]
    h.append("""<div class="small">REF = referencia interna · REF+INF = referencia envejecida por inflación configurada · COTIZADO = precio verificado por usted o adoptado de la red. El precio COTIZADO siempre gana.</div>""")
    h.append(f"""<p><form method="GET" action="/catalogo" style="display:inline">
BUSCAR: <input type="text" name="q" value="{esc(q)}" size="30"><button>FILTRAR</button></form>
<form method="POST" action="/snapshot_precios" style="display:inline" onsubmit="return confirm('¿Congelar todos los precios vigentes como cotizados hoy?')">
<button>▓ FIJAR TODOS LOS VIGENTES COMO COTIZADOS</button></form></p>""")
    for cat in CATS:
        rows=[]
        for k,it in sorted(items.items(),key=lambda x:x[1]["nombre"]):
            if it["cat"]!=cat: continue
            if q and q not in strip_acc((it["nombre"]+" "+it["alias"]).lower()): continue
            ep=eff_price(k); fx=fx_actual()["rate"]
            ov=db_q("SELECT * FROM override WHERE key=?",(k,))
            reset=f'<form style="display:inline" method="POST" action="/precio_reset"><input type="hidden" name="key" value="{k}"><button>RESET</button></form>' if ov else ""
            custom='<span class="badge">PROPIO</span>' if it.get("custom") else ""
            dele=f'<form style="display:inline" method="POST" action="/catalogo_del" onsubmit="return confirm(\'¿Eliminar insumo propio?\')"><input type="hidden" name="key" value="{k}"><button>DEL</button></form>' if it.get("custom") else ""
            rows.append(f"""<tr><td>{esc(it['nombre'])} {custom}<br><span class="small">clave: {k}</span></td>
<td>{esc(it['unidad'])}</td><td class="num">{fmtL(it['precio'])}<br><span class="small">{esc(it['fecha'])}</span></td>
<td class="num"><b>{fmtL(ep['precio'])}</b><br><span class="small">{fmtU(ep['precio'],fx)}</span></td>
<td class="small">{esc(ep['clase'])}<br>{esc(ep['fuente'])}<br>{esc(ep['fecha'])}</td>
<td><form method="POST" action="/precio_override">
<input type="hidden" name="key" value="{k}">
<input type="number" step="any" name="precio" value="{ep['precio']:.2f}" size="9">
<input type="text" name="fuente" placeholder="Ferretería / fuente" size="16" value="{esc(ov[0]['fuente']) if ov else ''}">
<button>FIJAR</button></form>{reset}{dele}</td></tr>""")
        if rows:
            h.append(barra(cat))
            h.append('<table width="100%"><tr><th>INSUMO</th><th>UNIDAD</th><th class="num">BASE</th><th class="num">VIGENTE</th><th>ESTADO</th><th>COTIZAR / FIJAR PRECIO (L)</th></tr>'+"".join(rows)+"</table>")
    h.append(barra("AGREGAR INSUMO PROPIO"))
    cats="".join(f'<option>{c}</option>' for c in CATS)
    units="".join(f'<option>{u}</option>' for u in UNIT_ROUND)
    h.append(f"""<form method="POST" action="/catalogo_add"><table>
<tr><td>Nombre</td><td><input name="nombre" size="40"></td>
<td>Categoría</td><td><select name="cat">{cats}</select></td>
<td>Unidad</td><td><select name="unidad">{units}</select></td>
<td>Precio L</td><td><input name="precio" type="number" step="any" size="10"></td>
<td><button>+ AGREGAR</button></td></tr></table></form>""")
    return page("CATÁLOGO","".join(h),activo="/catalogo")

def pg_red(qs):
    fx=fx_actual(); s=settings_get()
    netok=meta_get("net_ok"); netts=meta_get("net_ts","nunca")
    estado = '<span class="ok">EN LÍNEA</span>' if netok=="1" else ('<span class="err parp" style="padding:0 4px">SIN CONEXIÓN</span>' if netok=="0" else "SIN VERIFICAR")
    h=[barra("CENTRAL DE RED — PRECIOS Y TIPO DE CAMBIO")]
    h.append(f"""<table width="100%"><tr>
<td>CONEXIÓN: {estado}<br><span class="small">última verificación: {esc(netts)}</span></td>
<td>USD → HNL: <b style="font-size:18px">L {fx['rate']:.4f}</b><br>
<span class="small">FUENTE: {esc(fx['source'])}<br>FECHA: {esc(fx['ts'])}</span></td>
<td><form method="POST" action="/red/fx"><button>↻ ACTUALIZAR TIPO DE CAMBIO AHORA</button></form>
<div class="small">Intenta: BCH (oficial) → open.er-api → currency-api → FloatRates</div></td></tr></table>""")
    h.append(barra("BÚSQUEDA DE PRECIOS EN FERRETERÍAS EN LÍNEA"))
    h.append(f"""<div class="small">Sondea tiendas en línea (API pública WooCommerce, datos estructurados JSON-LD y HTML) en los dominios configurados. Los hallazgos NUNCA se aplican solos: usted los revisa y adopta. Dominios actuales: {esc(', '.join(s['dominios'].splitlines()))} — <a href="/ajustes">editar en AJUSTES</a>.</div>
<form method="POST" action="/red/buscar"><p><button>► INICIAR BÚSQUEDA EN RED</button></p></form>""")
    if JOBS:
        h.append('<table width="100%"><tr><th>#</th><th>TRABAJO</th><th>ESTADO</th><th>PROGRESO</th><th>INICIO</th><th>RESULTADO</th></tr>')
        for jid,j in list(JOBS.items())[::-1]:
            est=f'<span class="ok">{j["estado"]}</span>' if j["estado"]=="TERMINADO" else (f'<span class="err" style="padding:0 4px">{j["estado"]}</span>' if j["estado"]=="ERROR" else f'<span class="parp">{j["estado"]}</span>')
            h.append(f'<tr><td>{jid}</td><td>{esc(j["tipo"])}</td><td>{est}</td><td>{esc(j["prog"])}</td><td class="small">{esc(j["ini"])}</td><td>{esc(j["res"])}</td></tr>')
        h.append("</table>")
    fnd=db_q("SELECT * FROM findings WHERE estado='pendiente' ORDER BY id DESC LIMIT 120")
    h.append(barra(f"HALLAZGOS PENDIENTES DE REVISIÓN ({len(fnd)})"))
    if fnd:
        items=items_all()
        opts="".join(f'<option value="{k}">{esc(it["nombre"])}</option>' for k,it in sorted(items.items(),key=lambda x:x[1]["nombre"]))
        h.append('<table width="100%"><tr><th>FECHA</th><th>FUENTE</th><th>PRODUCTO ENCONTRADO</th><th class="num">PRECIO</th><th>ASIGNAR A INSUMO</th><th>ACCIÓN</th></tr>')
        for f in fnd:
            sel=opts.replace(f'value="{f["key_sug"]}"',f'value="{f["key_sug"]}" selected') if f["key_sug"] else opts
            sc=f'{f["score"]*100:.0f}%' if f["score"] else "—"
            h.append(f"""<tr class="fnd"><td class="small">{esc(f['ts'][:16])}</td>
<td class="small"><a href="{esc(f['url'])}" target="_blank">{esc(f['dominio'])}</a></td>
<td>{esc(f['titulo'])}</td><td class="num"><b>{fmtL(f['precio'])}</b></td>
<td><form method="POST" action="/red/adoptar"><input type="hidden" name="id" value="{f['id']}">
<select name="key">{sel}</select><br><span class="small">coincidencia: {sc}</span> · precio:
<input type="number" step="any" name="precio" value="{f['precio']:.2f}" size="9"></td>
<td><button>ADOPTAR</button></form>
<form method="POST" action="/red/descartar"><input type="hidden" name="id" value="{f['id']}"><button>DESCARTAR</button></form></td></tr>""")
        h.append("</table>")
        h.append('<form method="POST" action="/red/limpiar" onsubmit="return confirm(\'¿Descartar todos los pendientes?\')"><button>DESCARTAR TODOS</button></form>')
    else:
        h.append('<div class="alerta">Sin hallazgos pendientes. Inicie una búsqueda o pegue una cotización de su ferretería.</div>')
    h.append(barra("REGISTRO DEL SISTEMA"))
    h.append('<pre style="background:#000;color:#0F0;padding:8px;border:2px inset">'+esc("\n".join(list(LOGS)[:35]))+"</pre>")
    return page("RED","".join(h),refresh=4 if jobs_activos() else None,activo="/red")

def pg_cotizacion(qs, sug=None, no=None):
    h=[barra("PARSER DE COTIZACIONES — PEGUE TEXTO DE SU PROVEEDOR")]
    h.append("""<div class="small">Pegue una cotización de WhatsApp, correo o página web. El sistema detecta precios (L, Lps, HNL, $) y sugiere el insumo correspondiente por coincidencia de texto. Usted confirma antes de aplicar. Precios en $ se convierten al FX vigente.</div>""")
    h.append(f"""<form method="POST" action="/cotizacion"><p>
<textarea name="texto" rows="9" cols="100" placeholder="Ejemplo:
Cemento gris 42.5kg bolsa .... L 252.00
Bloque de 15 unidad L 19.50
Varilla 3/8 G60 6m  L 138.00
Lamina aluzinc 12 pies L 428"></textarea></p>
<p><button>► ANALIZAR COTIZACIÓN</button></p></form>""")
    if sug is not None:
        h.append(barra(f"RESULTADO — {len(sug)} PRECIOS DETECTADOS"))
        if sug:
            items=items_all()
            opts="".join(f'<option value="{k}">{esc(it["nombre"])}</option>' for k,it in sorted(items.items(),key=lambda x:x[1]["nombre"]))
            h.append('<form method="POST" action="/cotizacion_aplicar"><table width="100%"><tr><th>✓</th><th>LÍNEA ORIGINAL</th><th class="num">PRECIO L</th><th>INSUMO SUGERIDO</th><th>CONF.</th></tr>')
            for i,x in enumerate(sug):
                sel=opts.replace(f'value="{x["key"]}"',f'value="{x["key"]}" selected') if x["key"] else opts
                chk="checked" if x["score"]>=0.6 else ""
                h.append(f"""<tr><td><input type="checkbox" name="usar_{i}" {chk}></td>
<td class="small">{esc(x['linea'])}{' <span class="badge">USD→HNL</span>' if x['moneda']=='USD' else ''}</td>
<td class="num"><input type="number" step="any" name="precio_{i}" value="{x['precio']:.2f}" size="9"></td>
<td><select name="key_{i}">{sel}</select></td><td>{x['score']*100:.0f}%</td></tr>""")
            h.append(f'</table><input type="hidden" name="n" value="{len(sug)}"><p><button>▓ APLICAR SELECCIONADOS COMO PRECIOS COTIZADOS</button></p></form>')
        if no:
            h.append('<div class="small"><b>Líneas sin precio detectado:</b><br>'+esc(" · ".join(no[:15]))+"</div>")
    return page("COTIZACIONES","".join(h),activo="/cotizacion")

def pg_ajustes(qs):
    s=settings_get()
    h=[barra("AJUSTES DEL SISTEMA")]
    h.append('<form method="POST" action="/ajustes">')
    h.append(f"""<fieldset><legend>GENERAL</legend><table>
<tr><td>Ciudad de la obra</td><td><select name="ciudad">{''.join(f'<option'+(' selected' if c==s['ciudad'] else '')+f'>{c}</option>' for c in CIUDADES)}</select></td></tr>
<tr><td>Moneda principal</td><td><select name="moneda"><option{' selected' if s['moneda']=='HNL' else ''}>HNL</option><option{' selected' if s['moneda']=='USD' else ''}>USD</option></select></td></tr>
</table></fieldset>""")
    h.append(f"""<fieldset><legend>ECONOMÍA</legend><table>
<tr><td>Inflación anual de materiales (%) — envejecimiento de referencias</td><td><input type="number" step="any" name="infl" value="{s['infl']}"></td></tr>
<tr><td>Administración (%)</td><td><input type="number" step="any" name="adm" value="{s['adm']}"></td></tr>
<tr><td>Imprevistos (%)</td><td><input type="number" step="any" name="imp" value="{s['imp']}"></td></tr>
<tr><td>Utilidad (%)</td><td><input type="number" step="any" name="uti" value="{s['uti']}"></td></tr>
<tr><td>ISV activado</td><td><input type="checkbox" name="isv_on" {'checked' if s['isv_on'] else ''}></td></tr>
<tr><td>ISV (%)</td><td><input type="number" step="any" name="isv" value="{s['isv']}"></td></tr>
<tr><td>FX manual L/USD (0 = usar red)</td><td><input type="number" step="any" name="fx_manual" value="{s['fx_manual']}"></td></tr>
</table></fieldset>""")
    h.append('<fieldset><legend>DESPERDICIOS (%)</legend><table><tr>')
    for k,v in s["ws"].items():
        h.append(f'<td>{k}<br><input type="number" step="any" name="ws_{k}" value="{v}" size="6"></td>')
    h.append("</tr></table></fieldset>")
    h.append(f"""<fieldset><legend>AUTOMÁTICOS</legend>
<input type="checkbox" name="equipo_auto" {'checked' if s['equipo_auto'] else ''}> Alquiler de equipo automático (mezcladora 5 m³/día · vibrador · andamios)<br>
<input type="checkbox" name="amarre_auto" {'checked' if s['amarre_auto'] else ''}> Alambre de amarre automático (2.5% del peso del acero)
</fieldset>""")
    h.append(f"""<fieldset><legend>RED — FUENTES</legend>
Dominios de ferreterías con tienda en línea (uno por línea):<br>
<textarea name="dominios" rows="4" cols="60">{esc(s['dominios'])}</textarea><br>
Palabras clave de búsqueda (una por línea):<br>
<textarea name="keywords" rows="6" cols="60">{esc(s['keywords'])}</textarea>
</fieldset>""")
    h.append('<fieldset><legend>RENDIMIENTOS (JORNALES POR UNIDAD)</legend><table><tr><th>TRABAJO</th><th>UNIDAD</th>')
    mos=sorted({m for r in REND.values() for m in r})
    for m in mos: h.append(f"<th>{esc(CATD[m]['nombre'].split(' (')[0])}</th>")
    h.append("</tr>")
    unidades={"muro":"m²","repello":"m²","concreto":"m³","acero":"kg","formaleta":"m²",
      "excav_suelto":"m³","excav_duro":"m³","relleno":"m³","ceramica":"m²","pintura":"m²(2 manos)",
      "cubierta":"m²","cielo":"m²","elec":"punto","san":"punto","artefacto":"pieza",
      "puerta":"unidad","ventana":"m²","malla":"m²","imperm":"m²"}
    for k,r in REND.items():
        rr=rend_get(k)
        h.append(f'<tr><td>{k}</td><td>{unidades.get(k,"")}</td>')
        for m in mos:
            v=rr.get(m,0.0)
            h.append(f'<td><input type="number" step="any" name="rend__{k}__{m}" value="{v:.5f}" size="8" style="width:76px"></td>')
        h.append("</tr>")
    h.append("</table></fieldset>")
    h.append('<p><button>▓ GUARDAR AJUSTES</button></form> ')
    h.append('<form style="display:inline" method="POST" action="/ajustes_reset" onsubmit="return confirm(\'¿Restablecer valores de fábrica?\')"><button>RESTABLECER FÁBRICA</button></form></p>')
    return page("AJUSTES","".join(h),activo="/ajustes")

def pg_proyectos(qs):
    h=[barra("PROYECTOS")]
    rows=db_q("SELECT * FROM projects ORDER BY id DESC")
    activo=meta_get("activo")
    h.append('<table width="100%"><tr><th></th><th>ID</th><th>NOMBRE</th><th>CIUDAD</th><th>TIPO</th><th class="num">ÁREA m²</th><th class="num">ELEM.</th><th>MODIFICADO</th><th class="num">TOTAL APROX.</th><th>ACCIONES</th></tr>')
    for r in rows:
        p=dict(r); p["elementos"]=json.loads(p["data"] or "[]")
        ag=aggregate(p)
        mark="►" if str(r["id"])==str(activo) else ""
        h.append(f"""<tr><td><b>{mark}</b></td><td>{r['id']}</td><td><b>{esc(r['nombre'])}</b></td>
<td>{esc(r['ciudad'])}</td><td>{esc(r['tipo'])}</td><td class="num">{fq(N(r['area']))}</td>
<td class="num">{len(p['elementos'])}</td><td class="small">{esc(r['modif'])}</td>
<td class="num">{fmtL(ag['total'])}</td>
<td><form style="display:inline" method="POST" action="/proyecto_abrir"><input type="hidden" name="id" value="{r['id']}"><button>ABRIR</button></form>
<form style="display:inline" method="POST" action="/proyecto_editar"><input type="hidden" name="id" value="{r['id']}">
<input name="nombre" value="{esc(r['nombre'])}" size="24">
<input name="area" value="{r['area']}" size="6" type="number" step="any">
<select name="ciudad">{''.join(f'<option'+(' selected' if c==r['ciudad'] else '')+f'>{c}</option>' for c in CIUDADES)}</select>
<button>OK</button></form>
<form style="display:inline" method="POST" action="/proyecto_duplicar"><input type="hidden" name="id" value="{r['id']}"><button>DUP</button></form>
<a class="btn" href="/export_proyecto.json?pid={r['id']}">JSON</a>
<form style="display:inline" method="POST" action="/proyecto_borrar" onsubmit="return confirm('¿Borrar proyecto definitivamente?')"><input type="hidden" name="id" value="{r['id']}"><button>DEL</button></form></td></tr>""")
    h.append("</table>")
    h.append(barra("NUEVO PROYECTO"))
    tipos="".join(f"<option>{t}</option>" for t in ["Vivienda","Comercial","Infraestructura","Remodelación","Muro perimetral","Otro"])
    h.append(f"""<form method="POST" action="/proyecto_nuevo"><table><tr>
<td>Nombre</td><td><input name="nombre" size="36" value="OBRA NUEVA"></td>
<td>Ciudad</td><td><select name="ciudad">{''.join(f'<option>{c}</option>' for c in CIUDADES)}</select></td>
<td>Tipo</td><td><select name="tipo">{tipos}</select></td>
<td>Área m²</td><td><input name="area" type="number" step="any" value="0" size="8"></td>
<td><button>+ CREAR</button></td></tr></table></form>""")
    h.append(barra("IMPORTAR PROYECTO (JSON)"))
    h.append("""<form method="POST" action="/proyecto_import"><textarea name="json" rows="6" cols="100" placeholder='Pegue aquí el contenido de un archivo .json exportado'></textarea><p><button>► IMPORTAR</button></p></form>""")
    return page("PROYECTOS","".join(h),activo="/proyectos")

def pg_reporte(qs):
    pid=qs.get("pid"); p=proj_get(pid) or proj_activo()
    if not p: return page("REPORTE",'<div class="err">Sin proyecto.</div>')
    ag=aggregate(p); s=ag["s"]; fx=ag["fx"]; met=ag["met"]
    h=[f"""<div class="noprint"><a class="btn" href="/">← VOLVER</a>
<button onclick="window.print()">▓ IMPRIMIR / GUARDAR PDF</button></div>""")
    h.append(f"""<h1>PRESUPUESTO DE OBRA — {esc(p['nombre'])}</h1>
<table width="100%"><tr><td>CIUDAD: {esc(p['ciudad'])}</td><td>TIPO: {esc(p['tipo'])}</td>
<td>ÁREA: {fq(N(p['area']))} m²</td><td>FECHA: {datetime.now().strftime('%d/%m/%Y')}</td>
<td>FX: L {fx:.4f}/USD<br><span class="small">{esc(ag['fx_src'])}</span></td></tr></table>""")
    h.append(barra("I. RESUMEN DE CUANTIFICACIÓN"))
    h.append(f"""<table width="100%"><tr><th>CONCEPTO</th><th class="num">CANTIDAD</th><th>CONCEPTO</th><th class="num">CANTIDAD</th></tr>
<tr><td>Concreto</td><td class="num">{fq(met['concreto'])} m³</td><td>Acero de refuerzo</td><td class="num">{fq(met['acero_kg'])} kg ({met['acero_qq']:,.2f} qq)</td></tr>
<tr><td>Mortero</td><td class="num">{fq(met['mortero'])} m³</td><td>Varillas 6 m</td><td class="num">{met['varillas']} u</td></tr>
<tr><td>Cemento</td><td class="num">{fq(met['cemento'])} bolsas 42.5 kg</td><td>Mampostería</td><td class="num">{fq(met['muro'])} m² ({fq(met['bloque'])} bloques)</td></tr>
<tr><td>Excavación</td><td class="num">{fq(met['excav'])} m³</td><td>Piso</td><td class="num">{fq(met['piso'])} m²</td></tr>
<tr><td>Cubierta</td><td class="num">{fq(met['cubierta'])} m²</td><td>Pintura</td><td class="num">{fq(met['pintura'])} m²</td></tr></table>""")
    def tabla(lineas_,titulo,sub):
        o=[barra(titulo),'<table width="100%"><tr><th>#</th><th>INSUMO</th><th>UND</th><th class="num">CANT.</th><th class="num">P.U. (L)</th><th class="num">TOTAL (L)</th><th>FUENTE</th></tr>']
        for i,x in enumerate(lineas_,1):
            o.append(f'<tr><td>{i}</td><td>{esc(x["nombre"])}{(" — "+esc(x["nota"])) if x["nota"] else ""}</td><td>{esc(x["u"])}</td><td class="num">{fq(x["compra"])}</td><td class="num">{x["pu"]:,.2f}</td><td class="num">{x["total"]:,.2f}</td><td class="small">{esc(x["clase"])} · {esc(x["fecha"])}</td></tr>')
        o.append(f'<tr class="subrow"><td colspan="5">SUBTOTAL {titulo}</td><td class="num">{sub:,.2f}</td><td></td></tr></table>')
        return "".join(o)
    h.append(tabla(ag["mat"],"II. MATERIALES",ag["sub_m"]))
    h.append(tabla(ag["mo"],"III. MANO DE OBRA",ag["sub_mo"]))
    h.append(tabla(ag["eq"],"IV. EQUIPO",ag["sub_eq"]))
    h.append(barra("V. RESUMEN ECONÓMICO"))
    h.append(f"""<table width="70%">
<tr><td>Costo directo</td><td class="num">{fmtL(ag['directo'])}</td></tr>
<tr><td>Administración {s['adm']:g}%</td><td class="num">{fmtL(ag['A'])}</td></tr>
<tr><td>Imprevistos {s['imp']:g}%</td><td class="num">{fmtL(ag['I'])}</td></tr>
<tr><td>Utilidad {s['uti']:g}%</td><td class="num">{fmtL(ag['U'])}</td></tr>
<tr><td>ISV {s['isv']:g}%{' (no aplicado)' if not s['isv_on'] else ''}</td><td class="num">{fmtL(ag['isv'])}</td></tr>
<tr class="totalrow"><td>TOTAL L</td><td class="num">{fmtL(ag['total'])}</td></tr>
<tr class="totalrow"><td>TOTAL USD</td><td class="num">{fmtU(ag['total'],fx)}</td></tr>
<tr><td>Costo por m²</td><td class="num">{fmtL(ag['m2']) if ag['area']>0 else '—'}</td></tr></table>""")
    # desglose por categoría
    por={}
    for x in ag["mat"]: por[x["cat"]]=por.get(x["cat"],0)+x["total"]
    h.append(barra("VI. DISTRIBUCIÓN DEL COSTO DE MATERIALES"))
    h.append('<table width="60%"><tr><th>CATEGORÍA</th><th class="num">MONTO L</th><th class="num">%</th></tr>')
    for c in CATS:
        if c in por and ag["sub_m"]>0:
            h.append(f'<tr><td>{c}</td><td class="num">{fmtL(por[c])}</td><td class="num">{por[c]/ag["sub_m"]*100:.1f}%</td></tr>')
    h.append("</table>")
    h.append(barra("CONDICIONES"))
    h.append("""<div class="small">1) Precios de referencia sujetos a verificación con proveedor; validez sugerida de la oferta: 15 días.
2) No incluye: permisos municipales, licencias ambientales, diseño, supervisión externa, acometidas, ni imprevistos de subsuelo salvo lo indicado.
3) Cantidades redondeadas a unidades comerciales de compra en Honduras (bolsa 42.5 kg, varilla 6 m, quintal = 100 lb, lámina, galón).
4) Mano de obra por jornales con rendimientos típicos de la región; ajuste a su cuadrilla real.
5) Documento generado localmente; no constituye diseño estructural. Consulte a un profesional colegiado (CICH).</div>""")
    h.append("""<br><table width="100%"><tr><td style="height:60px">ELABORÓ: ______________________</td>
<td>REVISÓ: ______________________</td><td>FECHA: ____________</td></tr></table>""")
    h.append(f'<div class="small">GENERADO POR {APP} v{VERSION} · {now_iso()} · HONDURAS C.A.</div>')
    return page("REPORTE","".join(h),activo="/reporte")

def pg_ayuda(qs):
    h=[barra("MANUAL DEL OPERADOR")]
    h.append(f"""<fieldset><legend>CONVERTIR A EJECUTABLE (.EXE)</legend><pre>
1. Instale Python 3.9 o superior (marque "Add to PATH").
2. En la carpeta del script, ejecute:

   python -m pip install pyinstaller
   pyinstaller --onefile --name QTO_HN qto_hn.py

   Variante sin ventana de consola:
   pyinstaller --onefile --noconsole --name QTO_HN qto_hn.py

3. El ejecutable queda en: dist\\QTO_HN.exe
4. Al ejecutarlo se abre su navegador en http://127.0.0.1:{PUERTO}
5. La base de datos (qto_hn_datos.db) se crea junto al .exe.
   Respalde su obra copiando ese archivo.
6. Si el antivirus marca el --onefile (falso positivo común de PyInstaller),
   use: pyinstaller --onedir --name QTO_HN qto_hn.py
7. No requiere administrador ni abre puertos hacia Internet:
   el servidor escucha SOLO en 127.0.0.1.</pre></fieldset>""")
    h.append("""<fieldset><legend>FLUJO DE TRABAJO</legend><pre>
PROYECTO → agregue elementos (muros, zapatas, losas...) con sus dimensiones.
CATÁLOGO → verifique/fije precios reales de su ferretería.
RED      → actualice USD/HNL y sondee tiendas en línea; adopte hallazgos.
COTIZACIONES → pegue la cotización de WhatsApp/correo y aplique precios.
AJUSTES  → desperdicios, rendimientos, AIU, ISV, inflación.
REPORTE  → imprima o guarde PDF (Ctrl+P). Exporte CSV para Excel.</pre></fieldset>""")
    h.append(barra("FÓRMULAS DEL MOTOR (TRANSPARENCIA TOTAL)"))
    h.append("""<table width="100%">
<tr><th>ENSAMBLAJE</th><th>FÓRMULA</th></tr>
<tr><td>Bloque 40×20 cm</td><td>12.5 u/m² × (1+desperdicio). Mortero pega ≈ 0.02 m³/m² para espesor 15 cm, proporcional al espesor.</td></tr>
<tr><td>Castillos</td><td>n = ⌈largo/separación⌉+1 · V = n·b·h·alto · acero = n·barras·(alto+0.60 m de anclaje) · estribos @sep con gancho 0.15 m</td></tr>
<tr><td>Solera</td><td>V = largo·espesor·0.20 · 4 barras + 10% traslapes · estribos alambrón @0.25 m</td></tr>
<tr><td>Zapata</td><td>Parrilla: n=⌈lado/sep⌉+1 barras por dirección, longitud = lado−0.10 (recubrimiento). Excavación = A·B·(h+0.05)</td></tr>
<tr><td>Concreto por m³</td><td>1:2:3→9 bolsas+0.52 arena+0.66 grava · 1:2:4→8+0.55+0.68 · 1:3:5→6.5+0.60+0.75 · 1:3:6→5+0.65+0.80 (bolsa 42.5 kg)</td></tr>
<tr><td>Mortero por m³</td><td>1:4→8.5 bolsas+1.10 arena · 1:5→7+1.15 · 1:6→6+1.20</td></tr>
<tr><td>Repello</td><td>V = área·espesor·1.25 (pérdidas) · afinado: 2 kg cemento/m²</td></tr>
<tr><td>Acero</td><td>kg/m: 3/8"=0.560 · 1/2"=0.994 · 5/8"=1.552 · 3/4"=2.235 · 1"=3.973. Compra = ⌈metros/6⌉ varillas. Amarre = 2.5% del peso.</td></tr>
<tr><td>Losa</td><td>V = A·e · malla ×1.10 (traslape) o parrilla ⌈L/sep⌉+1 en ambas direcciones · formaleta = A + perímetro·e</td></tr>
<tr><td>Cubierta</td><td>Área inclinada = planta·√(1+pend²) · lámina útil 2.55 m² (0.80×3.66 menos solapes) · 6 tornillos/m² · costanera 2×3: 1.64 pt/m lineal</td></tr>
<tr><td>Piso</td><td>Cerámica ×(1+desp.), redondeo a cajas · pega 4.5 m²/bolsa 20 kg · lechada 0.5 kg/m² · contrapiso 5 cm 1:3:6</td></tr>
<tr><td>Pintura</td><td>gal = área·manos/35 · sellador área/40 · thinner 15% (aceite)</td></tr>
<tr><td>Excavación</td><td>Suelto 1.6 m³/jornal · duro 1.0 m³/jornal · botada: esponjamiento 1.25, volquete 6 m³</td></tr>
<tr><td>Formaleta</td><td>Madera 4–5 pt/m² de contacto + clavos 0.10–0.12 kg/m²</td></tr>
<tr><td>Equipo auto</td><td>Mezcladora ⌈(concreto+mortero)/5⌉ días · vibrador si &gt;3 m³ · andamio ⌈muro/40⌉ cuerpos·día</td></tr>
</table>""")
    h.append(barra("UNIDADES HONDUREÑAS"))
    h.append(f"""<table><tr><th>UNIDAD</th><th>EQUIVALENCIA</th></tr>
<tr><td>1 vara</td><td>{VARA} m (1 m = {1/VARA:.4f} varas)</td></tr>
<tr><td>1 quintal (qq)</td><td>100 lb = {KG_QQ} kg — el acero se cotiza por qq</td></tr>
<tr><td>1 bolsa de cemento</td><td>{BOLSA} kg</td></tr>
<tr><td>1 galón</td><td>{GAL} L</td></tr>
<tr><td>1 pie tablar (pt)</td><td>144 in³ = {PT*1000:.3f} L de volumen — madera</td></tr>
<tr><td>ISV</td><td>Impuesto Sobre Ventas: 15% general</td></tr></table>""")
    h.append(barra("FUENTES DE RED Y LÍMITES"))
    h.append("""<div class="small">· Tipo de cambio: portal BCH (mejor esfuerzo) + open.er-api.com + currency-api (jsDelivr) + FloatRates. Si todas fallan, use FX manual.<br>
· Ferreterías: se prueban API pública de WooCommerce, JSON-LD y HTML en los dominios que usted configure. Muchos comercios hondureños no publican precios en línea: para esos casos use COTIZACIONES (pegar texto) — es la vía más confiable.<br>
· Los precios de referencia internos se envejecen con la inflación anual configurada hasta que usted los reemplace con precios cotizados. Nada se presenta como precio verificado sin serlo: cada línea muestra su FUENTE y FECHA.<br>
· Sin telemetría. Sin cuentas. Todo se guarda en su máquina.</div>""")
    h.append(barra("PROBLEMAS COMUNES"))
    h.append("""<div class="small">· Puerto ocupado: el sistema prueba 8420–8439 automáticamente; si ya hay una instancia, abre la existente.<br>
· Firewall de Windows: permita Python/QTO_HN en redes privadas (solo escucha local).<br>
· Sin Internet: todo el motor funciona offline; la RED muestra SIN CONEXIÓN y usa el último FX conocido.<br>
· Respaldo/migración: copie qto_hn_datos.db a otra máquina junto al .exe.</div>""")
    return page("AYUDA","".join(h),activo="/ayuda")

# ---------------------------------------------------------------------------
#  EXPORTACIONES
# ---------------------------------------------------------------------------
def csv_response(nombre, filas):
    buf=io.StringIO(); w=csv.writer(buf,delimiter=";")
    for f in filas: w.writerow(f)
    data=buf.getvalue().encode("utf-8-sig")
    return ("file","text/csv; charset=utf-8",data,nombre)

def export_bom():
    p=proj_activo()
    if not p: return ("redirect","/")
    ag=aggregate(p)
    filas=[["CATEGORIA","INSUMO","UNIDAD","CANT.NETA","CANT.COMPRA","P.UNIT L","TOTAL L","FUENTE","FECHA","NOTA"]]
    for grupo,tag in ((ag["mat"],"MATERIAL"),(ag["mo"],"MANO DE OBRA"),(ag["eq"],"EQUIPO")):
        for x in grupo:
            filas.append([x["cat"],x["nombre"],x["u"],f'{x["neto"]:.3f}',f'{x["compra"]:.3f}',
                          f'{x["pu"]:.2f}',f'{x["total"]:.2f}',x["fuente"],x["fecha"],x["nota"]])
    filas.append([]); filas.append(["","TOTAL",f'{ag["total"]:.2f}'])
    return csv_response(f"QTOHN_BOM_{p['id']}_{hoy()}.csv",filas)

def export_presupuesto():
    p=proj_activo()
    if not p: return ("redirect","/")
    ag=aggregate(p); s=ag["s"]
    filas=[["PRESUPUESTO",p["nombre"]],["CIUDAD",p["ciudad"]],["FECHA",hoy()],
           ["FX L/USD",f'{ag["fx"]:.4f}'],[]]
    filas.append(["SECCION","DESCRIPCION","UND","CANT","P.U. L","TOTAL L"])
    for grupo,tag in ((ag["mat"],"MATERIALES"),(ag["mo"],"MANO DE OBRA"),(ag["eq"],"EQUIPO")):
        filas.append([tag])
        for x in grupo:
            filas.append(["",x["nombre"],x["u"],f'{x["compra"]:.2f}',f'{x["pu"]:.2f}',f'{x["total"]:.2f}'])
        sub=ag["sub_m"] if tag=="MATERIALES" else ag["sub_mo"] if tag=="MANO DE OBRA" else ag["sub_eq"]
        filas.append(["","SUBTOTAL "+tag,"","","",f"{sub:.2f}"]); filas.append([])
    filas+= [["","COSTO DIRECTO","","","",f'{ag["directo"]:.2f}'],
             ["",f'Administración {s["adm"]:g}%',"","","",f'{ag["A"]:.2f}'],
             ["",f'Imprevistos {s["imp"]:g}%',"","","",f'{ag["I"]:.2f}'],
             ["",f'Utilidad {s["uti"]:g}%',"","","",f'{ag["U"]:.2f}'],
             ["",f'ISV {s["isv"]:g}%'+("" if s["isv_on"] else " (off)"),"","","",f'{ag["isv"]:.2f}'],
             ["","TOTAL L","","","",f'{ag["total"]:.2f}'],
             ["","TOTAL USD","","","",f'{ag["total"]/ag["fx"]:.2f}'],
             ["","COSTO/m2 L","","","",f'{ag["m2"]:.2f}' if ag["area"]>0 else "—"]]
    return csv_response(f"QTOHN_PRESUPUESTO_{p['id']}_{hoy()}.csv",filas)

def export_json(qs):
    p=proj_get(qs.get("pid")) or proj_activo()
    if not p: return ("redirect","/proyectos")
    obj={"app":"QTO_HN","version":VERSION,"exportado":now_iso(),
         "proyecto":{"nombre":p["nombre"],"ciudad":p["ciudad"],"area":p["area"],"tipo":p["tipo"]},
         "elementos":p["elementos"]}
    data=json.dumps(obj,ensure_ascii=False,indent=1).encode("utf-8")
    return ("file","application/json",data,f"QTOHN_PROYECTO_{p['id']}.json")

# ---------------------------------------------------------------------------
#  SERVIDOR HTTP LOCAL
# ---------------------------------------------------------------------------
def F(form,k,d=""): return form.get(k,[d])[0]

class Handler(BaseHTTPRequestHandler):
    protocol_version="HTTP/1.1"
    def version_string(self): return f"QTO-HN/{VERSION}"
    def log_message(self,fmt,*a): pass

    def _send(self,code,ctype,body,extra=None):
        if isinstance(body,str): body=body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type",ctype)
        self.send_header("Content-Length",str(len(body)))
        self.send_header("Cache-Control","no-store")
        self.send_header("X-Content-Type-Options","nosniff")
        for k,v in (extra or {}).items(): self.send_header(k,v)
        self.end_headers()
        try: self.wfile.write(body)
        except Exception: pass

    def _ok_host(self):
        if self.client_address[0] not in ("127.0.0.1","::1"): return False
        host=self.headers.get("Host","")
        if not host: return True
        return host.split(":")[0] in ("127.0.0.1","localhost")

    def _redirect(self,loc):
        self.send_response(303); self.send_header("Location",loc)
        self.send_header("Content-Length","0"); self.end_headers()

    def do_GET(self):
        if not self._ok_host(): self._send(403,"text/plain","ACCESO DENEGADO"); return
        u=urllib.parse.urlparse(self.path); path=u.path
        qs={k:v[0] for k,v in urllib.parse.parse_qs(u.query).items()}
        try:
            if path=="/ping":
                self._send(200,"application/json",json.dumps({"app":"QTO_HN","v":VERSION})); return
            if path=="/favicon.ico": self._send(204,"text/plain",b""); return
            rutas={"/":pg_inicio,"/catalogo":pg_catalogo,"/red":pg_red,
                    "/cotizacion":pg_cotizacion,"/ajustes":pg_ajustes,
                    "/proyectos":pg_proyectos,"/reporte":pg_reporte,
                    "/ayuda":pg_ayuda,"/elemento_form":pg_elemento_form}
            if path in rutas:
                self._send(200,"text/html; charset=utf-8",rutas[path](qs)); return
            if path=="/export_bom.csv": r=export_bom()
            elif path=="/export_presupuesto.csv": r=export_presupuesto()
            elif path=="/export_proyecto.json": r=export_json(qs)
            else:
                self._send(404,"text/html; charset=utf-8",page("404",'<div class="err">ERROR 404 — RUTA NO EXISTE</div><a href="/">VOLVER</a>')); return
            if r[0]=="redirect": self._redirect(r[1]); return
            _,ctype,data,nombre=r
            self._send(200,ctype,data,{"Content-Disposition":f'attachment; filename="{nombre}"'})
        except Exception:
            tb=traceback.format_exc(); log(tb,"ERROR")
            self._send(500,"text/html; charset=utf-8",
                page("ERROR",'<div class="err">ERROR INTERNO 500</div><pre>'+esc(tb)+"</pre>"))

    def do_POST(self):
        if not self._ok_host(): self._send(403,"text/plain","ACCESO DENEGADO"); return
        try:
            ln=int(self.headers.get("Content-Length","0"))
            body=self.rfile.read(ln).decode("utf-8","replace") if ln else ""
            form=urllib.parse.parse_qs(body,keep_blank_values=True)
            path=urllib.parse.urlparse(self.path).path
            red="/"
            if path=="/elemento_guardar":
                r=guardar_elemento(form); red=r[1]
            elif path=="/elemento_borrar":
                p=proj_activo()
                if p:
                    p["elementos"]=[e for e in p["elementos"] if e["id"]!=F(form,"eid")]
                    proj_save(p); red="/?msg=Elemento+eliminado"
            elif path=="/elemento_duplicar":
                p=proj_activo()
                if p:
                    el=next((e for e in p["elementos"] if e["id"]==F(form,"eid")),None)
                    if el:
                        c=json.loads(json.dumps(el)); c["id"]=uuid.uuid4().hex[:8]
                        c["nombre"]+=" (copia)"; p["elementos"].append(c); proj_save(p)
                red="/?msg=Elemento+duplicado"
            elif path=="/precio_override":
                k=F(form,"key"); pr=N(F(form,"precio"),0)
                if k and pr>0:
                    db_exec("""INSERT INTO override(key,precio,fuente,url,nota,ts) VALUES(?,?,?,?,?,?)
                               ON CONFLICT(key) DO UPDATE SET precio=?,fuente=?,ts=?""",
                            (k,pr,F(form,"fuente","COTIZACIÓN MANUAL"),"",F(form,"nota",""),now_iso(),
                             pr,F(form,"fuente","COTIZACIÓN MANUAL"),now_iso()))
                    log(f"Precio fijado: {k} = L {pr:.2f}")
                red="/catalogo"
            elif path=="/precio_reset":
                db_exec("DELETE FROM override WHERE key=?", (F(form,"key"),)); red="/catalogo"
            elif path=="/snapshot_precios":
                for k in items_all():
                    ep=eff_price(k)
                    if ep["clase"]!="COTIZADO":
                        db_exec("""INSERT INTO override(key,precio,fuente,url,nota,ts) VALUES(?,?,?,?,?,?)
                                   ON CONFLICT(key) DO UPDATE SET precio=?,fuente=?,ts=?""",
                                (k,ep["precio"],"CONGELADO (REF+INF)","","",now_iso(),
                                 ep["precio"],"CONGELADO (REF+INF)",now_iso()))
                log("Todos los precios vigentes congelados como cotizados"); red="/catalogo"
            elif path=="/catalogo_add":
                nom=F(form,"nombre").strip()
                if nom:
                    key="usr_"+re.sub(r"[^a-z0-9]+","_",strip_acc(nom.lower()))[:24]+"_"+uuid.uuid4().hex[:4]
                    db_exec("INSERT INTO custom_items(key,nombre,cat,unidad,precio,ts) VALUES(?,?,?,?,?,?)",
                            (key,nom,F(form,"cat","VARIOS"),F(form,"unidad","unidad"),N(F(form,"precio"),1),now_iso()))
                red="/catalogo"
            elif path=="/catalogo_del":
                k=F(form,"key")
                db_exec("DELETE FROM custom_items WHERE key=?",(k,))
                db_exec("DELETE FROM override WHERE key=?",(k,)); red="/catalogo"
            elif path=="/red/fx":
                jid=job_new("TIPO DE CAMBIO USD/HNL")
                threading.Thread(target=run_fx,args=(jid,),daemon=True).start(); red="/red"
            elif path=="/red/buscar":
                jid=job_new("BÚSQUEDA DE PRECIOS")
                threading.Thread(target=run_buscar,args=(jid,),daemon=True).start(); red="/red"
            elif path=="/red/adoptar":
                fid=F(form,"id"); k=F(form,"key"); pr=N(F(form,"precio"),0)
                f=db_q("SELECT * FROM findings WHERE id=?",(fid,))
                if f and k and pr>0:
                    db_exec("""INSERT INTO override(key,precio,fuente,url,nota,ts) VALUES(?,?,?,?,?,?)
                               ON CONFLICT(key) DO UPDATE SET precio=?,fuente=?,url=?,ts=?""",
                            (k,pr,f[0]["dominio"],f[0]["url"],f[0]["titulo"][:120],now_iso(),
                             pr,f[0]["dominio"],f[0]["url"],now_iso()))
                    db_exec("UPDATE findings SET estado='adoptado' WHERE id=?",(fid,))
                    log(f"Hallazgo adoptado: {k} = L {pr:.2f} ({f[0]['dominio']})")
                red="/red"
            elif path=="/red/descartar":
                db_exec("UPDATE findings SET estado='descartado' WHERE id=?",(F(form,"id"),)); red="/red"
            elif path=="/red/limpiar":
                db_exec("UPDATE findings SET estado='descartado' WHERE estado='pendiente'"); red="/red"
            elif path=="/cotizacion":
                sug,no=parse_cotizacion(F(form,"texto",""))
                self._send(200,"text/html; charset=utf-8",pg_cotizacion({},sug,no)); return
            elif path=="/cotizacion_aplicar":
                n=int(N(F(form,"n"),0)); aplicados=0
                for i in range(n):
                    if F(form,f"usar_{i}","") not in ("on","1"): continue
                    k=F(form,f"key_{i}"); pr=N(F(form,f"precio_{i}"),0)
                    if k and pr>0:
                        db_exec("""INSERT INTO override(key,precio,fuente,url,nota,ts) VALUES(?,?,?,?,?,?)
                                   ON CONFLICT(key) DO UPDATE SET precio=?,fuente=?,ts=?""",
                                (k,pr,"COTIZACIÓN PEGADA","","",now_iso(),pr,"COTIZACIÓN PEGADA",now_iso()))
                        aplicados+=1
                log(f"Cotización aplicada: {aplicados} precios"); red=f"/catalogo"
            elif path=="/ajustes":
                s=settings_get()
                s["ciudad"]=F(form,"ciudad",s["ciudad"]); s["moneda"]=F(form,"moneda","HNL")
                for k in ("infl","adm","imp","uti","isv","fx_manual"): s[k]=N(F(form,k),s[k])
                s["isv_on"]="isv_on" in form; s["equipo_auto"]="equipo_auto" in form
                s["amarre_auto"]="amarre_auto" in form
                for k in s["ws"]: s["ws"][k]=N(F(form,"ws_"+k),s["ws"][k])
                s["dominios"]=F(form,"dominios",s["dominios"]); s["keywords"]=F(form,"keywords",s["keywords"])
                rend={}
                for kk in REND:
                    rend[kk]={}
                    for m in REND[kk]:
                        v=N(F(form,f"rend__{kk}__{m}"),REND[kk][m])
                        rend[kk][m]=max(v,0.0)
                s["rend"]=rend; settings_set(s); log("Ajustes guardados")
                red="/ajustes"
            elif path=="/ajustes_reset":
                settings_set(json.loads(json.dumps(DEF_SET))); red="/ajustes"
            elif path=="/proyecto_nuevo":
                db_exec("INSERT INTO projects(nombre,ciudad,area,tipo,data,creado,modif) VALUES(?,?,?,?,?,?,?)",
                        (F(form,"nombre","OBRA")[:120],F(form,"ciudad","Tegucigalpa"),
                         N(F(form,"area"),0),F(form,"tipo","Vivienda"),"[]",now_iso(),now_iso()))
                r=db_q("SELECT id FROM projects ORDER BY id DESC LIMIT 1")
                meta_set("activo",r[0]["id"]); red="/"
            elif path=="/proyecto_abrir":
                meta_set("activo",F(form,"id")); red="/"
            elif path=="/proyecto_editar":
                pid=F(form,"id")
                db_exec("UPDATE projects SET nombre=?,area=?,ciudad=?,modif=? WHERE id=?",
                        (F(form,"nombre","OBRA")[:120],N(F(form,"area"),0),
                         F(form,"ciudad","Tegucigalpa"),now_iso(),pid))
                red="/proyectos"
            elif path=="/proyecto_duplicar":
                r=db_q("SELECT * FROM projects WHERE id=?",(F(form,"id"),))
                if r:
                    x=r[0]
                    db_exec("INSERT INTO projects(nombre,ciudad,area,tipo,data,creado,modif) VALUES(?,?,?,?,?,?,?)",
                            (x["nombre"]+" (copia)",x["ciudad"],x["area"],x["tipo"],x["data"],now_iso(),now_iso()))
                red="/proyectos"
            elif path=="/proyecto_borrar":
                pid=F(form,"id"); db_exec("DELETE FROM projects WHERE id=?",(pid,))
                if meta_get("activo")==pid: meta_set("activo","")
                red="/proyectos"
            elif path=="/proyecto_import":
                try:
                    j=json.loads(F(form,"json","{}"))
                    elems=j.get("elementos",j if isinstance(j,list) else [])
                    pr=j.get("proyecto",{})
                    validos=[]
                    for e in elems:
                        if isinstance(e,dict) and e.get("tipo") in TIPOS:
                            e["id"]=uuid.uuid4().hex[:8]
                            e["params"]=norm_params(e["tipo"],e.get("params",{}))
                            e["nombre"]=str(e.get("nombre","Elemento"))[:120]
                            e["mult"]=max(N(e.get("mult",1),1),0)
                            validos.append(e)
                    db_exec("INSERT INTO projects(nombre,ciudad,area,tipo,data,creado,modif) VALUES(?,?,?,?,?,?,?)",
                            (pr.get("nombre","IMPORTADO")[:120],pr.get("ciudad","Tegucigalpa"),
                             N(pr.get("area"),0),pr.get("tipo","Vivienda"),
                             json.dumps(validos,ensure_ascii=False),now_iso(),now_iso()))
                    r=db_q("SELECT id FROM projects ORDER BY id DESC LIMIT 1")
                    meta_set("activo",r[0]["id"])
                    log(f"Proyecto importado: {len(validos)} elementos"); red="/"
                except Exception as e:
                    log(f"Importación falló: {e}","ERROR"); red="/proyectos"
            elif path=="/apagar":
                self._send(200,"text/html; charset=utf-8",
                    page("APAGADO","<h1>■ SERVIDOR DETENIDO</h1><div class='alerta'>Sus datos quedaron guardados en disco. Puede cerrar esta ventana y la consola.</div>"))
                threading.Thread(target=lambda:(time.sleep(0.4),SRV.shutdown()),daemon=True).start()
                return
            self._redirect(red)
        except Exception:
            tb=traceback.format_exc(); log(tb,"ERROR")
            self._send(500,"text/html; charset=utf-8",
                page("ERROR",'<div class="err">ERROR INTERNO 500</div><pre>'+esc(tb)+"</pre>"))

# ---------------------------------------------------------------------------
#  ARRANQUE
# ---------------------------------------------------------------------------
class Server(ThreadingHTTPServer):
    allow_reuse_address=True
    daemon_threads=True

def instancia_existente():
    for puerto in range(8420,8440):
        try:
            txt,_,_=net_get(f"http://127.0.0.1:{puerto}/ping",timeout=1)
            if json.loads(txt).get("app")=="QTO_HN":
                return puerto
        except Exception: continue
    return None

def main():
    global PUERTO, SRV
    cprint("="*66)
    cprint(f"  {APP} v{VERSION} — CUANTIFICACIÓN DE OBRA · HONDURAS")
    cprint("="*66)
    init_db(); seed_demo()
    ex=instancia_existente()
    if ex:
        url=f"http://127.0.0.1:{ex}/"
        cprint(f"Instancia existente detectada en {url} — abriendo navegador.")
        webbrowser.open(url); return
    for puerto in range(8420,8440):
        try:
            SRV=Server(("127.0.0.1",puerto),Handler); PUERTO=puerto; break
        except OSError: continue
    if SRV is None:
        cprint("ERROR: ningún puerto libre en 8420–8439."); time.sleep(6); return
    url=f"http://127.0.0.1:{PUERTO}/"
    log(f"Servidor iniciado en {url}")
    log(f"Datos: {DB_PATH}")
    cprint(f"\n  ► ABRA: {url}")
    cprint("  ► Cierre con Ctrl+C o el botón APAGAR en la interfaz.\n")
    threading.Timer(0.6,lambda:webbrowser.open(url)).start()
    try:
        SRV.serve_forever()
    except KeyboardInterrupt:
        cprint("\nInterrumpido por el operador.")
    finally:
        try: SRV.server_close()
        except Exception: pass
        with DBLOCK: DB.commit(); DB.close()
        cprint("Datos guardados. Adiós.")

if __name__=="__main__":
    main()
