# -*- coding: utf-8 -*-
"""
QTO HONDURAS — Cuantificación de obra, APU y presupuesto (HNL/USD)
==================================================================
Aplicación local de un solo archivo. Sin dependencias externas.
Se abre en SU PROPIA VENTANA (sin pestañas ni barra de direcciones)
usando Edge/Chrome en modo aplicación, presente en Windows 10/11.
Opcional: ventana nativa real si instala pywebview (ver abajo).
Pensada para empaquetar como .EXE con PyInstaller.

COMPILAR A .EXE (Windows):
    pip install pyinstaller
    pyinstaller --onefile --name QTO-Honduras qto_honduras.py
    (opcional sin consola:  --noconsole   |  icono: --icon app.ico)

VENTANA:
    Por defecto abre una ventana propia e independiente (modo app).
    --tab        fuerza abrir en una pestaña del navegador.
    --native     prefiere ventana nativa (requiere: pip install pywebview).
                 Al empaquetar con pywebview añada:
                 --hidden-import webview.platforms.edgechromium
    --no-window  solo servidor (sin abrir ventana ni navegador).

EJECUTAR:
    python qto_honduras.py            (o doble clic al .exe)
    Flags: --port 8765  --data-dir RUTA  --tab  --native  --no-window

DATOS (portable): carpeta "QTO_datos" junto al .exe / script.
Si no es escribible, usa %APPDATA%\\QTO_Honduras.
Proyectos, precios, historial, ajustes y respaldos viven ahí.

RED: sondeo de precios en fuentes públicas (buscadores + páginas
de proveedores), tipo de cambio USD/HNL en línea (2 APIs), e
inflación Honduras (Banco Mundial, API pública). Todo con caché,
tiempos límite y evidencia visible; nada se aplica sin confirmar
(salvo que active la aplicación automática en Ajustes).

Los precios base son referenciales (dic-2026) y editables.
Verifique siempre con cotización formal del proveedor.
"""

import os, sys, io, re, csv, json, math, time, uuid, gzip, zlib, ssl, socket
import logging, argparse, threading, webbrowser, traceback, subprocess, shutil
import urllib.request, urllib.parse, urllib.error
from datetime import datetime, date
from html.parser import HTMLParser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

try:
    import winreg
except Exception:
    winreg = None

APP_ID      = "QTO-HN"
APP_NAME    = "QTO Honduras"
VERSION     = "1.1.0"
BASE_DATE   = date(2026, 12, 1)          # fecha de referencia del catálogo base
UA          = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) QTO-Honduras/1.0"
SSL_CTX     = ssl.create_default_context()
NOW_ISO     = lambda: datetime.now().strftime("%Y-%m-%d %H:%M")
TODAY       = lambda: date.today().isoformat()
uid         = lambda: uuid.uuid4().hex[:10]
NATIVE_WIN  = []

# ----------------------------------------------------------------------
# Rutas de datos (compatible .exe / portable)
# ----------------------------------------------------------------------
def base_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

def resolve_data_dir(cli=None):
    if cli:
        d = os.path.abspath(cli)
    else:
        d = os.path.join(base_dir(), "QTO_datos")
    try:
        os.makedirs(d, exist_ok=True)
        t = os.path.join(d, ".w")
        with open(t, "w", encoding="utf-8") as f: f.write("ok")
        os.remove(t)
    except Exception:
        root = os.environ.get("APPDATA") or os.path.expanduser("~")
        d = os.path.join(root, "QTO_Honduras")
        os.makedirs(d, exist_ok=True)
    os.makedirs(os.path.join(d, "projects"), exist_ok=True)
    return d

DATA_DIR = None
LOG = None

def cprint(*a):
    try:
        if sys.stdout: print(*a)
    except Exception: pass
    try:
        if LOG: LOG.info(" ".join(str(x) for x in a))
    except Exception: pass

def load_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as f: return json.load(f)
    except Exception: return default

def save_json(path, obj):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)

def spawn(fn, *a):
    """Hilo daemon: nunca bloquea la salida del .exe."""
    t = threading.Thread(target=fn, args=a, daemon=True)
    t.start()
    return t

# ----------------------------------------------------------------------
# Ajustes por defecto
# ----------------------------------------------------------------------
DEFAULT_SETTINGS = {
    "ciudad": "Tegucigalpa",
    "moneda": "HNL",
    "fx":   {"valor": 26.30, "fecha": "2026-12-01", "fuente": "Referencial editable"},
    "infl": {"valor": 4.5, "anio": 2025, "fuente": "Referencial editable"},
    "ajustar_inflacion": True,
    "aiu": {"a": 12.0, "i": 3.0, "u": 5.0},
    "isv_modo": "incluido",          # incluido | agregar | ninguno
    "isv_tasa": 15.0,
    "prestaciones": 1.50,            # factor cargas sociales sobre MO
    "herramientas": 5.0,             # % de MO
    "desp_default": 5.0,             # desperdicio % por defecto en ítems con APU
    "auto_aplicar": False,
    "dominios": ["larach.com", "honduras.argos.co"],
    "last_project": None,
}

# ----------------------------------------------------------------------
# Unidades y conversiones (Honduras)
# ----------------------------------------------------------------------
VARA = 0.8359          # 1 vara ≈ 0.8359 m  (1 m ≈ 1.196 varas)
LB   = 0.45359237
QQ   = 100 * LB        # quintal = 100 lb = 45.359 kg
PIE  = 0.3048
GAL  = 3.785411784
UNITS = {  # factor a unidad SI de su categoría
 "m":("long",1.0), "vara":("long",VARA), "pie":("long",PIE), "ft":("long",PIE),
 "pulg":("long",0.0254), "cm":("long",0.01), "km":("long",1000.0),
 "m2":("area",1.0), "m²":("area",1.0), "vara2":("area",VARA*VARA), "v²":("area",VARA*VARA),
 "pie2":("area",PIE*PIE), "ft²":("area",PIE*PIE),
 "m3":("vol",1.0), "m³":("vol",1.0), "pie3":("vol",PIE**3),
 "kg":("masa",1.0), "lb":("masa",LB), "qq":("masa",QQ), "ton":("masa",1000.0),
 "L":("cap",1.0), "gal":("cap",GAL),
}
BAR_KG_M = {"3/8":0.560, "1/2":0.994, "5/8":1.552, "3/4":2.235, "1":3.973}
BAR_ID   = {"3/8":"var38_6m","1/2":"var12_6m","5/8":"var58_6m","3/4":"var34_6m","1":"var1_6m"}

# ----------------------------------------------------------------------
# Catálogo de insumos — precios base HNL (dic-2026, referenciales)
# ----------------------------------------------------------------------
def I(id,n,cat,u,p,compra=None,step=1,aliases=""):
    return {"id":id,"nombre":n,"cat":cat,"unidad":u,"base":float(p),
            "compra":compra or u,"step":step,"aliases":aliases,"url":""}

CATALOG = [
 # Cementos, agregados y varios a granel
 I("cem_gris_425","Cemento gris 42.5 kg","Cementos y agregados","saco",228,"saco 42.5 kg",1,"cemento gris bolsa saco 42.5 argos bijao cenosa"),
 I("cal","Cal hidratada 25 kg","Cementos y agregados","saco",92,"saco 25 kg",1,"cal hidratada"),
 I("arena","Arena de río","Cementos y agregados","m³",500,"m³ (cuartos de m³)",0.25,"arena fina arena amarilla arena rio metro cubico"),
 I("grava_34","Grava 3/4\"","Cementos y agregados","m³",620,"m³ (cuartos de m³)",0.25,"grava tres cuartos piedrin 3/4"),
 I("piedrin_12","Piedrín 1/2\"","Cementos y agregados","m³",600,"m³ (cuartos de m³)",0.25,"piedrin media pulgada"),
 I("rafaga","Ráfaga (mezcla arena-grava)","Cementos y agregados","m³",450,"m³",0.25,"rafaga material selecto base"),
 I("agua","Agua (cisterna)","Cementos y agregados","m³",60,"m³",0.5,"agua cisterna pipa"),
 I("viaje_acarreo","Acarreo de material (viaje 6 m³)","Equipo y transporte","viaje",1500,"viaje 6 m³",1,"flete acarreo volteo camion"),
 # Acero y ferretería
 I("acero_kg","Acero de refuerzo (por kg)","Acero","kg",47.5,"quintal (45.36 kg)",QQ,"hierro acero refuerzo quintal grado 40"),
 I("var38_6m","Varilla 3/8\" x 6 m (G40)","Acero","pieza",158,"pieza 6 m",1,"varilla tres octavos hierro 3/8"),
 I("var12_6m","Varilla 1/2\" x 6 m (G40)","Acero","pieza",282,"pieza 6 m",1,"varilla media pulgada hierro 1/2"),
 I("var58_6m","Varilla 5/8\" x 6 m (G40)","Acero","pieza",438,"pieza 6 m",1,"varilla cinco octavos hierro 5/8"),
 I("var34_6m","Varilla 3/4\" x 6 m (G40)","Acero","pieza",632,"pieza 6 m",1,"varilla tres cuartos hierro 3/4"),
 I("var1_6m","Varilla 1\" x 6 m (G40)","Acero","pieza",1120,"pieza 6 m",1,"varilla una pulgada hierro 1"),
 I("malla_electro","Malla electrosoldada 6x6","Acero","m²",88,"m²",0.5,"malla electrosoldada malla ciclopan"),
 I("alambre_amarre","Alambre de amarre (recocido)","Acero","lb",38,"lb",1,"alambre recocido amarre"),
 I("alambre_puas","Alambre de púas","Acero","m",18,"m (rollo 400 m)",1,"alambre puas barbed"),
 I("malla_ciclon","Malla ciclónica","Acero","m²",175,"m²",0.5,"malla ciclon perimetral"),
 I("clavos_25","Clavos 2 1/2\"","Ferretería","lb",32,"lb",1,"clavos dos y media"),
 I("clavos_3","Clavos 3\"","Ferretería","lb",30,"lb",1,"clavos tres pulgadas"),
 I("tornillo_lamina","Tornillo autoperforante p/ lámina c/ arandela","Ferretería","u",4,"u",1,"tornillo lamina techo arandela"),
 I("tornillo_dw","Tornillo drywall 1\"","Ferretería","u",1.2,"u (bolsa 100)",1,"tornillo plycem drywall tablaroca"),
 I("disco_corte","Disco de corte 7\"","Ferretería","u",45,"u",1,"disco corte amoladora"),
 I("segueta","Hoja de segueta","Ferretería","u",18,"u",1,"segueta sierra manual"),
 I("cinta_aislar","Cinta aislante","Ferretería","u",28,"u",1,"cinta electrica aislante"),
 I("sellador","Sellador de silicón (tubo)","Ferretería","u",95,"tubo",1,"silicon sellador"),
 I("plastico_negro","Polietileno negro (barrera de vapor)","Ferretería","m²",12,"m²",1,"plastico negro polietileno visqueen"),
 # Madera y tableros
 I("madera_pino","Madera de pino (pie tablar)","Madera","pt",24,"pie tablar",1,"pino costanera regla tabla madera pie tablar pt"),
 I("plycem_6mm","Placa fibrocemento Plycem 6 mm (1.22x2.44)","Madera","hoja",560,"hoja 1.22x2.44 m",1,"plycem fibrocemento cielo tabla yeso"),
 # Bloques y prefabricados
 I("bloque15","Bloque de concreto 15x20x40 (6\")","Bloques y prefabricados","u",26,"u",1,"bloque seis pulgadas 15 muro"),
 I("bloque10","Bloque de concreto 10x20x40 (4\")","Bloques y prefabricados","u",21,"u",1,"bloque cuatro pulgadas 10 tabique"),
 I("vigueta","Vigueta pretensada","Bloques y prefabricados","m",98,"m",0.5,"vigueta losa pretensada"),
 I("bovedilla","Bovedilla de concreto","Bloques y prefabricados","u",36,"u",1,"bovedilla bloque losa"),
 I("adoquin","Adoquín de concreto 6 cm","Bloques y prefabricados","m²",285,"m²",0.5,"adoquin empedrado"),
 I("poste_concreto","Poste de concreto 2.4 m","Bloques y prefabricados","u",285,"u",1,"poste cerca concreto"),
 # Cubiertas
 I("lamina_g26_8","Lámina galvanizada cal.26 — 8 pies","Cubiertas","pieza",235,"pieza 0.85x2.44 m",1,"lamina zinc galvanizada calibre 26 ocho pies"),
 I("lamina_g26_12","Lámina galvanizada cal.26 — 12 pies","Cubiertas","pieza",352,"pieza 0.85x3.66 m",1,"lamina zinc galvanizada calibre 26 doce pies"),
 I("lamina_az26_12","Lámina aluzinc cal.26 — 12 pies","Cubiertas","pieza",410,"pieza 0.85x3.66 m",1,"aluzinc lamina techo"),
 I("lamina_pvc","Lámina translúcida PVC — 8 pies","Cubiertas","pieza",320,"pieza",1,"lamina plastica transparente tragaluces"),
 I("cumalate","Cumalate galvanizado 3 m","Cubiertas","pieza",280,"pieza 3 m",1,"cumalate caballete"),
 I("impermeab","Impermeabilizante acrílico","Cubiertas","gal",450,"galón",1,"impermeabilizante sellador techo"),
 # Acabados
 I("ceramica_piso","Cerámica de piso (caja 1.5 m²)","Acabados","caja",295,"caja 1.5 m²",1,"ceramica piso baldosa"),
 I("ceramica_pared","Cerámica de pared (caja 1.4 m²)","Acabados","caja",310,"caja 1.4 m²",1,"ceramica pared bano azulejo"),
 I("porcelanato","Porcelanato (caja 1.44 m²)","Acabados","caja",520,"caja 1.44 m²",1,"porcelanato piso"),
 I("pega_ceramica","Pegamento p/ cerámica 20 kg","Acabados","saco",150,"saco 20 kg",1,"pega ceramica pegamento piso bond"),
 I("grout","Boquilla / grout 1 kg","Acabados","kg",45,"bolsa 1 kg",1,"grout boquilla porrillo junta"),
 I("pintura_latex","Pintura látex interior","Acabados","gal",465,"galón",1,"pintura latex interior galon"),
 I("pintura_ext","Pintura acrílica exterior","Acabados","gal",560,"galón",1,"pintura exterior acrilica fachada"),
 I("pintura_aceite","Pintura de aceite (esmalte)","Acabados","gal",520,"galón",1,"esmalte pintura aceite"),
 I("anticorrosivo","Anticorrosivo","Acabados","gal",430,"galón",1,"anticorrosivo primario metal"),
 I("thinner","Thinner","Acabados","gal",170,"galón",1,"diluyente thinner"),
 I("lija","Hoja de lija","Acabados","u",12,"u",1,"lija papel"),
 I("rodillo","Rodillo 9\"","Acabados","u",85,"u",1,"rodillo pintura"),
 I("brocha","Brocha 3\"","Acabados","u",65,"u",1,"brocha"),
 I("puerta_madera","Puerta tambor de madera c/ marco","Acabados","u",2350,"u",1,"puerta madera tambor marco"),
 I("cerradura","Cerradura de perilla","Acabados","u",385,"u",1,"cerradura chapa perilla"),
 I("bisagra","Bisagra 3\"","Acabados","u",45,"u",1,"bisagra"),
 I("ventana_alum","Ventana aluminio c/ vidrio (por m²)","Acabados","m²",1650,"m²",0.1,"ventana aluminio vidrio"),
 I("vidrio_6mm","Vidrio claro 6 mm","Acabados","m²",520,"m²",0.1,"vidrio"),
 # Eléctrico
 I("cable_thw12","Cable THW #12","Eléctrico","m",14,"m (rollo 100 m)",1,"cable 12 thw electrico"),
 I("cable_thw10","Cable THW #10","Eléctrico","m",22,"m (rollo 100 m)",1,"cable 10 thw"),
 I("cable_thw8","Cable THW #8","Eléctrico","m",34,"m",1,"cable 8 thw"),
 I("conduit_pvc12","Conduit PVC 1/2\" (tubo 3 m)","Eléctrico","tubo",28,"tubo 3 m",1,"conduit tubería electrica media"),
 I("conduit_pvc34","Conduit PVC 3/4\" (tubo 3 m)","Eléctrico","tubo",38,"tubo 3 m",1,"conduit tres cuartos"),
 I("caja_rect","Caja rectangular PVC","Eléctrico","u",12,"u",1,"caja electrica rectangular"),
 I("caja_oct","Caja octogonal PVC","Eléctrico","u",15,"u",1,"caja octogonal"),
 I("tomacorriente","Tomacorriente doble","Eléctrico","u",68,"u",1,"tomacorriente enchufe outlet"),
 I("interruptor","Interruptor sencillo","Eléctrico","u",55,"u",1,"interruptor switch apagador"),
 I("breaker_1x20","Breaker 1x20 A","Eléctrico","u",145,"u",1,"breaker flipon unipolar"),
 I("centro_carga","Centro de carga 4 circuitos","Eléctrico","u",520,"u",1,"centro carga caja breakers"),
 I("foco_led","Foco LED 9 W","Eléctrico","u",65,"u",1,"foco led bombillo"),
 I("electrodo","Electrodo de tierra 5/8\" x 1.8 m","Eléctrico","u",240,"u",1,"varilla copperweld tierra"),
 # Hidrosanitario
 I("pvc_pres12","Tubo PVC presión 1/2\" x 6 m","Hidrosanitario","tubo",92,"tubo 6 m",1,"tubo presion media pvc agua"),
 I("pvc_pres34","Tubo PVC presión 3/4\" x 6 m","Hidrosanitario","tubo",135,"tubo 6 m",1,"tubo presion tres cuartos"),
 I("pvc_san2","Tubo PVC sanitaria 2\" x 6 m","Hidrosanitario","tubo",135,"tubo 6 m",1,"tubo sanitario dos pulgadas desague"),
 I("pvc_san4","Tubo PVC sanitaria 4\" x 6 m","Hidrosanitario","tubo",295,"tubo 6 m",1,"tubo sanitario cuatro pulgadas"),
 I("codo_pvc12","Codo PVC 1/2\"","Hidrosanitario","u",8,"u",1,"codo media"),
 I("codo_pvc2","Codo PVC 2\"","Hidrosanitario","u",18,"u",1,"codo dos pulgadas"),
 I("tee_pvc12","Tee PVC 1/2\"","Hidrosanitario","u",12,"u",1,"tee media"),
 I("pega_pvc","Pegamento PVC 1/4 gal","Hidrosanitario","u",185,"bote 1/4 gal",1,"pega pvc cemento solvente"),
 I("llave_paso","Llave de paso 1/2\"","Hidrosanitario","u",95,"u",1,"llave paso valvula"),
 I("llave_lav","Llave p/ lavamanos","Hidrosanitario","u",450,"u",1,"grifo lavamanos"),
 I("mezcl_ducha","Mezcladora de ducha","Hidrosanitario","u",850,"u",1,"mezcladora ducha regadera"),
 I("inodoro","Inodoro c/ asiento","Hidrosanitario","u",1450,"u",1,"inodoro sanitario taza"),
 I("lavamanos","Lavamanos c/ pedestal","Hidrosanitario","u",1250,"u",1,"lavamanos"),
 I("lavatrastos","Lavatrastos de acero","Hidrosanitario","u",1850,"u",1,"fregadero lavatrastos cocina"),
 I("registro","Caja de registro 30x30","Hidrosanitario","u",185,"u",1,"caja registro"),
 I("trampa_p","Trampa P","Hidrosanitario","u",85,"u",1,"trampa p sifon"),
 I("tanque_1100","Tanque de agua 1100 L","Hidrosanitario","u",1650,"u",1,"tinaco tanque plastico"),
 I("bomba_05","Bomba de agua 1/2 HP","Hidrosanitario","u",2350,"u",1,"bomba periferica"),
 # Mano de obra (jornal/día) — editable en Ajustes o Precios
 I("mo_ayudante","Ayudante de construcción","Mano de obra","jornal",330,"jornal",0.5,"peon ayudante"),
 I("mo_albanil","Albañil","Mano de obra","jornal",460,"jornal",0.5,"albanil oficial"),
 I("mo_maestro","Maestro de obra","Mano de obra","jornal",620,"jornal",0.5,"maestro jefe cuadrilla"),
 I("mo_fierrero","Fierrero","Mano de obra","jornal",500,"jornal",0.5,"fierrero armador"),
 I("mo_carpintero","Carpintero","Mano de obra","jornal",500,"jornal",0.5,"carpintero"),
 I("mo_electricista","Electricista","Mano de obra","jornal",540,"jornal",0.5,"electricista"),
 I("mo_plomero","Plomero","Mano de obra","jornal",520,"jornal",0.5,"plomero fontanero"),
 I("mo_pintor","Pintor","Mano de obra","jornal",430,"jornal",0.5,"pintor"),
 # Equipo (alquiler)
 I("eq_mezcladora","Mezcladora de concreto (alquiler)","Equipo y transporte","día",450,"día",0.5,"mezcladora trompo"),
 I("eq_vibrador","Vibrador de concreto (alquiler)","Equipo y transporte","día",400,"día",0.5,"vibrador"),
 I("eq_compactadora","Compactadora tipo sapo (alquiler)","Equipo y transporte","día",650,"día",0.5,"compactadora bailarina sapo"),
 I("eq_andamio","Andamio (cuerpo, alquiler)","Equipo y transporte","día",120,"día",0.5,"andamio"),
 I("eq_retro","Retroexcavadora","Equipo y transporte","hora",1500,"hora",1,"retroexcavadora maquina"),
]
CAT_BY_ID = {c["id"]: c for c in CATALOG}

# ----------------------------------------------------------------------
# Recetas APU (cantidades por unidad de ítem; rendimientos por cuadrilla/día)
# ----------------------------------------------------------------------
def R(id,desc,u,mats,crew,rend,eq=None):
    return {"id":id,"desc":desc,"unidad":u,"mats":mats,"crew":crew,"rend":rend,"eq":eq or []}

RECIPES = {
 "limpieza":      R("limpieza","Limpieza y chapeo de terreno","m²",[],[["mo_ayudante",1]],80),
 "trazo":         R("trazo","Trazo y nivelación","m²",[],[["mo_albanil",1],["mo_ayudante",1]],60),
 "exc_manual":    R("exc_manual","Excavación manual","m³",[],[["mo_ayudante",1]],3.5),
 "exc_maquina":   R("exc_maquina","Excavación con retroexcavadora","m³",[],[["mo_ayudante",1]],25,[["eq_retro",0.06]]),
 "relleno":       R("relleno","Relleno compactado","m³",[["rafaga",1.1]],[["mo_ayudante",1]],6,[["eq_compactadora",0.12]]),
 "concreto210":   R("concreto210","Concreto f'c=210 kg/cm² (mezclado en obra)","m³",
                    [["cem_gris_425",8.2],["arena",0.55],["grava_34",0.70],["agua",0.18]],
                    [["mo_albanil",1],["mo_ayudante",4]],7,[["eq_mezcladora",0.15],["eq_vibrador",0.10]]),
 "concreto280":   R("concreto280","Concreto f'c=280 kg/cm² (mezclado en obra)","m³",
                    [["cem_gris_425",9.5],["arena",0.52],["grava_34",0.72],["agua",0.18]],
                    [["mo_albanil",1],["mo_ayudante",4]],7,[["eq_mezcladora",0.15],["eq_vibrador",0.10]]),
 "acero_hab":     R("acero_hab","Acero de refuerzo habilitado y colocado","kg",
                    [["acero_kg",1.03],["alambre_amarre",0.025]],[["mo_fierrero",1],["mo_ayudante",1]],180),
 "acero_mo":      R("acero_mo","Habilitado y colocación de acero (solo MO)","kg",[],[["mo_fierrero",1],["mo_ayudante",1]],180),
 "formaleta":     R("formaleta","Formaleta de madera (incl. amortización)","m²",
                    [["madera_pino",2.2],["clavos_25",0.18]],[["mo_carpintero",1],["mo_ayudante",1]],9),
 "mamp15":        R("mamp15","Muro de bloque 15 cm (incl. mortero)","m²",
                    [["bloque15",12.5],["cem_gris_425",0.155],["arena",0.024],["agua",0.008]],
                    [["mo_albanil",1],["mo_ayudante",1]],11),
 "mamp10":        R("mamp10","Muro de bloque 10 cm (incl. mortero)","m²",
                    [["bloque10",12.5],["cem_gris_425",0.14],["arena",0.022],["agua",0.008]],
                    [["mo_albanil",1],["mo_ayudante",1]],12),
 "repello":       R("repello","Repello y afinado de mortero (e=1.5 cm)","m²",
                    [["cem_gris_425",0.11],["arena",0.018],["agua",0.006]],[["mo_albanil",1],["mo_ayudante",1]],12),
 "pintura_full":  R("pintura_full","Pintura látex (2 manos)","m²",
                    [["pintura_latex",0.05],["lija",0.08]],[["mo_pintor",1]],30),
 "pintura_mo":    R("pintura_mo","Aplicación de pintura (solo MO, por mano)","m²",[],[["mo_pintor",1]],30),
 "ceramica_full": R("ceramica_full","Piso de cerámica (incl. pega y boquilla)","m²",
                    [["ceramica_piso",0.667],["pega_ceramica",0.25],["grout",0.30]],
                    [["mo_albanil",1],["mo_ayudante",1]],9),
 "ceramica_mo":   R("ceramica_mo","Colocación de cerámica (solo MO)","m²",[],[["mo_albanil",1],["mo_ayudante",1]],9),
 "piso_concreto": R("piso_concreto","Firme de concreto e=10 cm c/ barrera de vapor","m²",
                    [["cem_gris_425",0.82],["arena",0.055],["grava_34",0.070],["agua",0.018],["plastico_negro",1.05]],
                    [["mo_albanil",1],["mo_ayudante",3]],25,[["eq_mezcladora",0.04]]),
 "piso_mo":       R("piso_mo","Fundición de firme de concreto (solo MO)","m²",[],[["mo_albanil",1],["mo_ayudante",3]],25),
 "losa_vigueta":  R("losa_vigueta","Losa de vigueta y bovedilla (comp. 5 cm + malla)","m²",
                    [["vigueta",1.5],["bovedilla",9.0],["cem_gris_425",0.42],["arena",0.028],
                     ["grava_34",0.035],["malla_electro",1.05],["agua",0.01]],
                    [["mo_albanil",1],["mo_ayudante",2]],12,[["eq_mezcladora",0.08]]),
 "apuntalam":     R("apuntalam","Apuntalamiento de losa (amortizado)","m²",
                    [["madera_pino",0.8]],[["mo_carpintero",1],["mo_ayudante",1]],20,[["eq_andamio",0.05]]),
 "cubierta_mo":   R("cubierta_mo","Instalación de cubierta de lámina (solo MO)","m²",[],[["mo_carpintero",1],["mo_ayudante",1]],18),
 "estruct_mad":   R("estruct_mad","Estructura de madera para techo (tijerales/costaneras)","m²",
                    [["madera_pino",3.0],["clavos_3",0.25]],[["mo_carpintero",1],["mo_ayudante",1]],8),
 "costanera":     R("costanera","Costaneras de pino 2x4 @ 0.60 m","m²",
                    [["madera_pino",1.6]],[["mo_carpintero",1],["mo_ayudante",1]],22),
 "cielo_plycem":  R("cielo_plycem","Cielo raso de Plycem 6 mm c/ estructura","m²",
                    [["plycem_6mm",0.36],["tornillo_dw",12],["madera_pino",1.2]],
                    [["mo_carpintero",1],["mo_ayudante",1]],10),
 "elect_sal":     R("elect_sal","Salida eléctrica (tomacorriente) completa","punto",
                    [["cable_thw12",6],["conduit_pvc12",0.7],["caja_rect",1],["tomacorriente",1],["cinta_aislar",0.05]],
                    [["mo_electricista",1],["mo_ayudante",1]],12),
 "sanit_punto":   R("sanit_punto","Punto sanitario (descarga 2\")","punto",
                    [["pvc_san2",0.5],["codo_pvc2",2],["pega_pvc",0.03]],[["mo_plomero",1],["mo_ayudante",1]],6),
 "agua_punto":    R("agua_punto","Punto de agua potable 1/2\"","punto",
                    [["pvc_pres12",0.6],["codo_pvc12",2],["tee_pvc12",1],["pega_pvc",0.02]],
                    [["mo_plomero",1],["mo_ayudante",1]],8),
 "puerta_inst":   R("puerta_inst","Puerta instalada (incl. herrajes)","u",
                    [["puerta_madera",1],["bisagra",3],["cerradura",1],["clavos_25",0.3]],
                    [["mo_carpintero",1],["mo_ayudante",1]],3),
 "ventana_inst":  R("ventana_inst","Ventana de aluminio instalada","m²",
                    [["ventana_alum",1],["sellador",0.25]],[["mo_albanil",1],["mo_ayudante",1]],4),
 "zanja":         R("zanja","Zanja para tubería (0.4x0.6 m)","m",[],[["mo_ayudante",1]],8),
 "malla_ciclon":  R("malla_ciclon","Cerca de malla ciclónica instalada","m²",
                    [["malla_ciclon",1.05]],[["mo_albanil",1],["mo_ayudante",1]],20),
}

# ----------------------------------------------------------------------
# Estado persistente
# ----------------------------------------------------------------------
SETTINGS = {}
OVERRIDES = {}     # id -> {precio, fecha, fuente, url, evidencia}
HISTORY = []       # [{insumo, precio, fecha, fuente}]
JOBS = {}
LAST_BACKUP = None
NET_LOCK = threading.Lock()
HOST_LAST = {}

def paths():
    return {
     "settings": os.path.join(DATA_DIR,"settings.json"),
     "overrides": os.path.join(DATA_DIR,"price_overrides.json"),
     "history": os.path.join(DATA_DIR,"price_history.json"),
     "projects": os.path.join(DATA_DIR,"projects"),
    }

def load_state():
    global SETTINGS, OVERRIDES, HISTORY
    p = paths()
    SETTINGS = dict(DEFAULT_SETTINGS)
    SETTINGS.update(load_json(p["settings"], {}))
    OVERRIDES = load_json(p["overrides"], {})
    HISTORY = load_json(p["history"], [])

def persist_settings(): save_json(paths()["settings"], SETTINGS)
def persist_prices():
    save_json(paths()["overrides"], OVERRIDES)
    save_json(paths()["history"], HISTORY[-500:])

# ----------------------------------------------------------------------
# Precios efectivos (override > base ajustado por inflación)
# ----------------------------------------------------------------------
def infl_factor():
    if not SETTINGS.get("ajustar_inflacion"): return 1.0
    try:
        years = max(0.0,(date.today()-BASE_DATE).days/365.25)
        return (1.0+float(SETTINGS["infl"]["valor"])/100.0)**years
    except Exception: return 1.0

def effective_prices():
    f = infl_factor(); out = {}
    for c in CATALOG:
        ov = OVERRIDES.get(c["id"])
        if ov and ov.get("precio") is not None:
            out[c["id"]] = {"p":float(ov["precio"]),"fuente":ov.get("fuente","Manual"),
                            "fecha":ov.get("fecha",""),"url":ov.get("url",""),"aj":False}
        else:
            out[c["id"]] = {"p":round(c["base"]*f,2),
                            "fuente":"Base referencial (dic-2026)","fecha":BASE_DATE.isoformat(),
                            "url":"","aj":abs(f-1)>1e-6}
    return out

def catalog_view():
    pr = effective_prices(); rows=[]
    for c in CATALOG:
        e = pr[c["id"]]
        rows.append({**c, "efec":e["p"], "fuente":e["fuente"], "fecha":e["fecha"],
                     "url":OVERRIDES.get(c["id"],{}).get("url", c["url"]), "aj":e["aj"]})
    return rows

# ----------------------------------------------------------------------
# Capa de red
# ----------------------------------------------------------------------
def throttle(url):
    host = urllib.parse.urlparse(url).netloc
    with NET_LOCK:
        last = HOST_LAST.get(host,0)
        wait = 1.2-(time.time()-last)
        if wait>0: time.sleep(wait)
        HOST_LAST[host]=time.time()

def http_get(url, timeout=9, max_bytes=600000):
    throttle(url)
    req = urllib.request.Request(url, headers={
        "User-Agent":UA, "Accept-Language":"es-HN,es;q=0.9,en;q=0.5",
        "Accept":"text/html,application/xhtml+xml,application/json;q=0.9,*/*;q=0.5",
        "Accept-Encoding":"gzip"})
    with urllib.request.urlopen(req, timeout=timeout, context=SSL_CTX) as r:
        raw = r.read(max_bytes)
        enc_hdr = (r.headers.get("Content-Encoding") or "").lower()
        if "gzip" in enc_hdr:
            try: raw = zlib.decompressobj(16+zlib.MAX_WBITS).decompress(raw)
            except Exception:
                try: raw = gzip.decompress(raw)
                except Exception: pass
        ctype = r.headers.get("Content-Type","")
        m = re.search(r"charset=([\w-]+)", ctype)
        enc = m.group(1) if m else "utf-8"
        try: text = raw.decode(enc, errors="replace")
        except Exception: text = raw.decode("utf-8", errors="replace")
        return text, r.geturl(), ctype

class TextGrab(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.buf=[]; self.skip=0; self.links=[]; self._href=None; self._txt=[]
    def handle_starttag(self,t,a):
        if t in ("script","style","noscript"): self.skip+=1
        if t=="a":
            d=dict(a); self._href=d.get("href"); self._txt=[]
        if t in ("br","p","div","tr","li","td"): self.buf.append(" ")
    def handle_endtag(self,t):
        if t in ("script","style","noscript") and self.skip>0: self.skip-=1
        if t=="a" and self._href:
            self.links.append((self._href," ".join("".join(self._txt).split())))
            self._href=None
    def handle_data(self,d):
        if self.skip==0:
            self.buf.append(d)
            if self._href is not None: self._txt.append(d)
    def text(self): return re.sub(r"\s+"," "," ".join(self.buf))

def grab(url):
    html,final,ctype = http_get(url)
    if "json" in ctype: return html, final, []
    g=TextGrab()
    try: g.feed(html)
    except Exception: pass
    return g.text(), final, g.links

def norm(s):
    s=str(s).lower()
    for a,b in [("á","a"),("é","e"),("í","i"),("ó","o"),("ú","u"),("ñ","n"),("ü","u")]:
        s=s.replace(a,b)
    return s

def parse_num(tok):
    t=str(tok).strip().rstrip(".").replace(" ","")
    if not t: return None
    if "," in t and "." in t:
        if t.rfind(",")>t.rfind("."): t=t.replace(".","").replace(",",".")
        else: t=t.replace(",","")
    elif "," in t:
        parts=t.split(",")
        t = t.replace(",",".") if len(parts[-1])==2 and len(parts)==2 else t.replace(",","")
    elif "." in t:
        parts=t.split(".")
        if len(parts)>2 or (len(parts)==2 and len(parts[-1])==3 and len(parts[0])<=3):
            t=t.replace(".","")
    try:
        v=float(t)
        return v if 0<v<10_000_000 else None
    except Exception: return None

PRICE_RES = [
 (r'(?<![A-Za-z])(?:Lps\.?|L\.|HNL|L)\s*([0-9][0-9.,]{0,12})',"HNL"),
 (r'([0-9][0-9.,]{0,12})\s*(?:lempiras|lps\.?)\b',"HNL"),
 (r'(?:US\$|\$)\s*([0-9][0-9.,]{0,12})',"USD"),
 (r'"price"\s*:\s*"?([0-9]+(?:\.[0-9]+)?)"?',"JSON"),
 (r'property="product:price:amount"\s+content="([0-9.]+)"',"JSON"),
]

def extract_candidates(text, url, keywords, base):
    text = text[:250000]
    fx = float(SETTINGS["fx"]["valor"]) or 26.3
    kws = [norm(k) for k in keywords if len(k)>2]
    unit_words = ["saco","bolsa","42.5","quintal","qq","varilla","galon","lamina","bloque",
                  "metro","m2","m²","pieza","tubo","caja","hoja","jornal"]
    seen={}; out=[]
    for pat,cur in PRICE_RES:
        for m in re.finditer(pat, text, re.I):
            v = parse_num(m.group(1))
            if v is None: continue
            lo=max(0,m.start()-110); hi=min(len(text),m.end()+110)
            ctx = text[lo:hi].strip()
            nctx = norm(ctx)
            moneda = "HNL"
            if cur=="USD":
                moneda="USD"; v=round(v*fx,2)
            elif cur=="JSON":
                win = text[max(0,m.start()-160):m.end()+160]
                if re.search(r'"priceCurrency"\s*:\s*"USD"', win) or '"USD"' in win:
                    moneda="USD"; v=round(v*fx,2)
            score = sum(2 for k in kws if k in nctx)
            score += sum(1 for u in unit_words if u in nctx)
            if cur in ("HNL","JSON"): score+=1
            rango = (base is None) or (0.2*base <= v <= 5.0*base)
            if not rango: score-=3
            key = round(v,2)
            if key in seen and seen[key]["score"]>=score: continue
            cand={"precio":round(v,2),"moneda":moneda,"contexto":ctx[:220],
                  "url":url,"score":score,"rango":rango}
            seen[key]=cand
    out=sorted(seen.values(), key=lambda c:-c["score"])
    return out[:4]

SKIP_HOSTS = ("duckduckgo.","bing.","google.","mojeek.","youtube.","facebook.","instagram.",
              "tiktok.","twitter.","x.com","pinterest.","wikipedia.","mercadolibre.com.mx",
              "amazon.","ebay.","aliexpress.","microsoft.","apple.","yahoo.")

def rank_urls(links, kws, priority):
    scored={}
    for href,txt in links:
        if not href: continue
        if href.startswith("/l/?") or "uddg=" in href:
            q=urllib.parse.parse_qs(urllib.parse.urlparse(href).query)
            if "uddg" in q: href=q["uddg"][0]
        if not href.startswith("http"): continue
        host=urllib.parse.urlparse(href).netloc.lower()
        if any(s in host for s in SKIP_HOSTS): continue
        if href.lower().endswith(".pdf"): continue
        s=0
        if host.endswith(".hn"): s+=3
        if any(d in host for d in priority): s+=5
        nt=norm(txt)
        s+=sum(1 for k in kws if k in nt)
        if "precio" in nt or "price" in nt: s+=1
        if href not in scored or scored[href][0]<s: scored[href]=(s,txt)
    return [h for h,_ in sorted(scored.items(), key=lambda kv:-kv[1][0])][:6]

def search_urls(q, kws):
    priority=[norm(d) for d in SETTINGS.get("dominios",[])]
    engines=[
      "https://lite.duckduckgo.com/lite/?q="+urllib.parse.quote(q),
      "https://html.duckduckgo.com/html/?q="+urllib.parse.quote(q),
      "https://www.bing.com/search?q="+urllib.parse.quote(q)+"&setlang=es",
      "https://www.mojeek.com/search?q="+urllib.parse.quote(q),
    ]
    for e in engines:
        try:
            _,_,links = grab(e)
            urls = rank_urls(links, kws, priority)
            if len(urls)>=2: return urls, urllib.parse.urlparse(e).netloc
        except Exception:
            continue
    return [], None

def keywords_for(c):
    base = norm(c["nombre"]+" "+c["aliases"]).split()
    stop={"de","la","el","y","c/","x","por","(por","kg)","(incl.","solo"}
    return [w.strip('()".,') for w in base if w not in stop and len(w)>2][:10]

# ---- Trabajos de red -------------------------------------------------
def new_job(kind, total):
    j={"id":uid(),"kind":kind,"status":"corriendo","log":[],"results":{},
       "total":total,"done":0,"cancel":False,"started":NOW_ISO()}
    JOBS[j["id"]]=j
    for k in list(JOBS.keys())[:-25]:
        JOBS.pop(k, None)
    return j

def jlog(j,msg):
    j["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
    j["log"]=j["log"][-120:]

def job_prices(ids):
    j=new_job("precios",len(ids)); spawn(_run_prices,j,ids); return j

def _run_prices(j,ids):
    try:
        pr=effective_prices()
        for iid in ids:
            if j["cancel"]: jlog(j,"Cancelado."); break
            c=CAT_BY_ID.get(iid)
            if not c: continue
            jlog(j,f"Buscando: {c['nombre']} …")
            kws=keywords_for(c); base=pr[iid]["p"]
            cands=[]
            ovurl=OVERRIDES.get(iid,{}).get("url") or c.get("url")
            urls=[]
            if ovurl: urls.append(ovurl)
            q=f"{c['nombre']} precio Honduras lempiras {SETTINGS.get('ciudad','')}".strip()
            found,eng = search_urls(q,kws)
            if eng: jlog(j,f"  motor: {eng} → {len(found)} páginas")
            urls += [u for u in found if u not in urls]
            for u in urls[:6]:
                if j["cancel"]: break
                try:
                    txt,final,_=grab(u)
                    cc=extract_candidates(txt,final,kws,base)
                    cands+=cc
                    if cc: jlog(j,f"  {urllib.parse.urlparse(final).netloc}: {len(cc)} candidatos")
                except Exception as ex:
                    jlog(j,f"  fallo {urllib.parse.urlparse(u).netloc}: {type(ex).__name__}")
            uniq={}
            for cd in cands:
                k=(cd["precio"],cd["url"])
                if k not in uniq: uniq[k]=cd
            best=sorted(uniq.values(),key=lambda x:-x["score"])[:4]
            j["results"][iid]=best
            if SETTINGS.get("auto_aplicar") and best and best[0]["score"]>=6 and best[0]["rango"]:
                apply_price(iid,best[0]["precio"],"Red: "+urllib.parse.urlparse(best[0]["url"]).netloc,
                            best[0]["url"],best[0]["contexto"])
                jlog(j,f"  AUTO aplicado L {best[0]['precio']:,.2f}")
            j["done"]+=1
        j["status"]="listo"
    except Exception as ex:
        j["status"]="error"; jlog(j,"Error: "+repr(ex))

def job_fx():
    j=new_job("fx",1); spawn(_run_fx,j); return j

def _run_fx(j):
    try:
        val=None; src=None
        try:
            txt,_,_=http_get("https://open.er-api.com/v6/latest/USD",timeout=8)
            d=json.loads(txt)
            if d.get("result")=="success": val=float(d["rates"]["HNL"]); src="open.er-api.com"
        except Exception as ex: jlog(j,"er-api falló: "+type(ex).__name__)
        if val is None:
            try:
                txt,_,_=http_get("https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@latest/v1/currencies/usd.json",timeout=8)
                d=json.loads(txt); val=float(d["usd"]["hnl"]); src="currency-api (jsDelivr)"
            except Exception as ex: jlog(j,"currency-api falló: "+type(ex).__name__)
        if val:
            SETTINGS["fx"]={"valor":round(val,4),"fecha":TODAY(),"fuente":src}
            persist_settings()
            j["results"]={"fx":SETTINGS["fx"]}
            jlog(j,f"USD/HNL = {val:.4f} ({src})")
            j["status"]="listo"
        else:
            j["status"]="error"; jlog(j,"Sin fuente en línea; se mantiene el valor manual.")
        j["done"]=1
    except Exception as ex:
        j["status"]="error"; jlog(j,repr(ex))

def job_infl():
    j=new_job("infl",1); spawn(_run_infl,j); return j

def _run_infl(j):
    try:
        url=("https://api.worldbank.org/v2/country/HN/indicator/FP.CPI.TOTL.ZG"
             "?format=json&per_page=6")
        txt,_,_=http_get(url,timeout=10)
        d=json.loads(txt)
        rec=None
        for row in d[1]:
            if row.get("value") is not None: rec=row; break
        if rec:
            SETTINGS["infl"]={"valor":round(float(rec["value"]),2),
                              "anio":int(rec["date"]),
                              "fuente":"Banco Mundial (FP.CPI.TOTL.ZG)"}
            persist_settings()
            j["results"]={"infl":SETTINGS["infl"]}
            jlog(j,f"Inflación Honduras {rec['date']}: {rec['value']:.2f}%")
            j["status"]="listo"
        else:
            j["status"]="error"; jlog(j,"Respuesta sin datos.")
        j["done"]=1
    except Exception as ex:
        j["status"]="error"; jlog(j,"Banco Mundial no disponible: "+type(ex).__name__)

def apply_price(iid,precio,fuente,url="",evidencia=""):
    if iid not in CAT_BY_ID: raise ValueError("insumo desconocido")
    OVERRIDES[iid]={"precio":round(float(precio),2),"fecha":TODAY(),
                    "fuente":fuente,"url":url,"evidencia":str(evidencia)[:300]}
    HISTORY.append({"insumo":iid,"precio":round(float(precio),2),
                    "fecha":NOW_ISO(),"fuente":fuente})
    HISTORY[:] = HISTORY[-500:]
    persist_prices()

# ----------------------------------------------------------------------
# Ítems y cómputo del proyecto
# ----------------------------------------------------------------------
def mk_item(kind,key,cantidad,desc=None,desp=None,unidad=None,precio=None):
    if kind=="recipe":
        if key not in RECIPES: raise ValueError("receta desconocida: "+str(key))
        r=RECIPES[key]
        apu={"mats":[list(x) for x in r["mats"]],
             "crew":[list(x) for x in r["crew"]],
             "rend":r["rend"],
             "eq":[list(x) for x in r["eq"]]}
        d=desc or r["desc"]; u=unidad or r["unidad"]
        dd=SETTINGS["desp_default"] if desp is None else desp
    elif kind=="supply":
        if key not in CAT_BY_ID: raise ValueError("insumo desconocido: "+str(key))
        c=CAT_BY_ID[key]
        apu={"mats":[[key,1.0]],"crew":[],"rend":0,"eq":[]}
        d=desc or c["nombre"]; u=unidad or c["unidad"]; dd=0 if desp is None else desp
    else:  # custom
        apu={"mats":[],"crew":[],"rend":0,"eq":[]}
        d=desc or "Ítem"; u=unidad or "u"; dd=0 if desp is None else desp
    it={"id":uid(),"desc":d,"unidad":u,"cantidad":round(float(cantidad),3),
        "apu":apu,"desp":float(dd),"override":None,"nota":""}
    if precio is not None: it["override"]=round(float(precio),2)
    return it

def compute_project(p):
    pr=effective_prices()
    prest=float(SETTINGS["prestaciones"]); herp=float(SETTINGS["herramientas"])
    aiu=p.get("aiu") or SETTINGS["aiu"]
    aiu_pct=(float(aiu.get("a",0))+float(aiu.get("i",0))+float(aiu.get("u",0)))/100.0
    items={}; warns=[]; compras={}; chapters=[]
    agg={"mat":0,"mo":0,"eq":0,"her":0,"cd":0,"aiu":0,"sub":0}
    for ch in p.get("chapters",[]):
        ctot=0
        for it in ch.get("items",[]):
            apu=it.get("apu") or {"mats":[],"crew":[],"rend":0,"eq":[]}
            desp=1+float(it.get("desp",0))/100.0
            mat=0; mdet=[]
            for mid,c in apu.get("mats",[]):
                price=pr.get(mid,{}).get("p",0)
                if mid not in pr: warns.append(f"Insumo desconocido: {mid} en «{it['desc']}»")
                elif price<=0: warns.append(f"Sin precio: {CAT_BY_ID.get(mid,{}).get('nombre',mid)}")
                q=c*desp; imp=q*price; mat+=imp
                mdet.append([mid,c,q,price,imp])
                cat=CAT_BY_ID.get(mid,{}).get("cat","")
                if cat not in ("Mano de obra","Equipo y transporte"):
                    compras[mid]=compras.get(mid,0)+q*float(it.get("cantidad",0))
            mo=0; ldet=[]
            rend=float(apu.get("rend",0) or 0)
            if rend>0:
                for rid,n in apu.get("crew",[]):
                    rate=pr.get(rid,{}).get("p",0)
                    cost=rate*n/rend*prest; mo+=cost
                    ldet.append([rid,n,rate,cost])
            eq=0; edet=[]
            for eid,c in apu.get("eq",[]):
                price=pr.get(eid,{}).get("p",0); imp=c*price; eq+=imp
                edet.append([eid,c,price,imp])
            her=mo*herp/100.0
            cd=mat+mo+eq+her
            if it.get("override") is not None:
                cd=float(it["override"])
            aiu_v=cd*aiu_pct; pu=cd+aiu_v
            cant=float(it.get("cantidad",0)); tot=pu*cant
            if cant<=0: warns.append(f"Cantidad ≤ 0: «{it['desc']}»")
            items[it["id"]]={"mat":mat,"mo":mo,"eq":eq,"her":her,"cd":cd,
                             "aiu":aiu_v,"pu":pu,"tot":tot,
                             "mdet":mdet,"ldet":ldet,"edet":edet}
            ctot+=tot
            agg["mat"]+=mat*cant; agg["mo"]+=mo*cant; agg["eq"]+=eq*cant
            agg["her"]+=her*cant; agg["cd"]+=cd*cant; agg["aiu"]+=aiu_v*cant
        chapters.append({"id":ch["id"],"nombre":ch["nombre"],"total":ctot})
        agg["sub"]+=ctot
    sub=agg["sub"]; isv=0
    if p.get("isv_modo",SETTINGS["isv_modo"])=="agregar":
        isv=sub*float(SETTINGS["isv_tasa"])/100.0
    grand=sub+isv
    area=float(p.get("area",0) or 0)
    per_m2=grand/area if area>0 else None
    if area<=0: warns.append("Defina el área del proyecto (m²) para el indicador de costo/m².")
    crows=[]
    for mid,q in compras.items():
        c=CAT_BY_ID.get(mid)
        if not c: continue
        price=pr[mid]["p"]
        step=float(c.get("step",1) or 0)
        qc=math.ceil(q/step)*step if step>0 else round(q,2)
        crows.append({"id":mid,"nombre":c["nombre"],"unidad":c["unidad"],
                      "cant":round(q,3),"compra":c["compra"],"qc":round(qc,3),
                      "precio":price,"importe":round(qc*price,2)})
    crows.sort(key=lambda r:-r["importe"])
    pareto=[]; acc=0; tot_c=sum(r["importe"] for r in crows) or 1
    for r in crows:
        acc+=r["importe"]; pareto.append(r)
        if acc/tot_c>=0.8: break
    return {"items":items,"chapters":chapters,"agg":agg,"isv":isv,"grand":grand,
            "per_m2":per_m2,"compras":crows,"pareto":pareto,"warns":warns[:40],
            "prices":{k:v["p"] for k,v in pr.items()},
            "prest":prest,"herp":herp,"aiu_pct":aiu_pct*100,
            "fx":SETTINGS["fx"],"moneda":SETTINGS["moneda"]}

# ----------------------------------------------------------------------
# Calculadoras
# ----------------------------------------------------------------------
CALC_OPS=[
 {"op":"hormigon","nombre":"Concreto: volumen y materiales",
  "params":[{"k":"volumen","l":"Volumen (m³)","t":"num","d":1},
            {"k":"mezcla","l":"f'c (kg/cm²)","t":"sel","opts":["210","280"],"d":"210"}]},
 {"op":"muro","nombre":"Muro de bloque (bloques + mortero)",
  "params":[{"k":"largo","l":"Largo (m)","t":"num","d":6},
            {"k":"alto","l":"Alto (m)","t":"num","d":2.8},
            {"k":"esp","l":"Bloque (cm)","t":"sel","opts":["15","10"],"d":"15"},
            {"k":"repello","l":"Repello (caras)","t":"sel","opts":["0","1","2"],"d":"2"},
            {"k":"pintura","l":"Pintura (caras)","t":"sel","opts":["0","1","2"],"d":"2"}]},
 {"op":"acero","nombre":"Acero: varillas → kg / barras 6 m",
  "params":[{"k":"diam","l":"Diámetro","t":"sel","opts":["3/8","1/2","5/8","3/4","1"],"d":"1/2"},
            {"k":"n","l":"Cantidad de piezas","t":"num","d":10},
            {"k":"largo","l":"Largo por pieza (m)","t":"num","d":3}]},
 {"op":"losa","nombre":"Losa vigueta y bovedilla",
  "params":[{"k":"area","l":"Área (m²)","t":"num","d":48}]},
 {"op":"cubierta","nombre":"Cubierta de lámina",
  "params":[{"k":"area","l":"Área real de techo (m²)","t":"num","d":60},
            {"k":"pies","l":"Largo de lámina (pies)","t":"sel","opts":["8","12"],"d":"12"},
            {"k":"cumalate","l":"Cumalate (m, 0=no)","t":"num","d":0}]},
 {"op":"pintura","nombre":"Pintura: galones",
  "params":[{"k":"area","l":"Área (m²)","t":"num","d":100},
            {"k":"manos","l":"Manos","t":"num","d":2},
            {"k":"tipo","l":"Tipo","t":"sel","opts":["latex","exterior"],"d":"latex"}]},
 {"op":"ceramica","nombre":"Cerámica: cajas + pega",
  "params":[{"k":"area","l":"Área (m²)","t":"num","d":40},
            {"k":"m2caja","l":"m² por caja","t":"num","d":1.5},
            {"k":"desp","l":"Desperdicio %","t":"num","d":7}]},
 {"op":"excavacion","nombre":"Excavación y acarreo",
  "params":[{"k":"largo","l":"Largo (m)","t":"num","d":10},
            {"k":"ancho","l":"Ancho (m)","t":"num","d":0.8},
            {"k":"prof","l":"Profundidad (m)","t":"num","d":0.6},
            {"k":"esponj","l":"Esponjamiento","t":"num","d":1.25},
            {"k":"maquina","l":"Con máquina","t":"sel","opts":["no","si"],"d":"no"}]},
 {"op":"zapata","nombre":"Zapatas (concreto+acero+formaleta)",
  "params":[{"k":"n","l":"Cantidad","t":"num","d":8},
            {"k":"b","l":"Ancho (m)","t":"num","d":0.8},
            {"k":"l","l":"Largo (m)","t":"num","d":0.8},
            {"k":"h","l":"Altura (m)","t":"num","d":0.25}]},
 {"op":"columna","nombre":"Columnas",
  "params":[{"k":"n","l":"Cantidad","t":"num","d":8},
            {"k":"lado","l":"Lado (m)","t":"num","d":0.15},
            {"k":"alto","l":"Alto (m)","t":"num","d":3}]},
 {"op":"viga","nombre":"Vigas / soleras",
  "params":[{"k":"n","l":"Cantidad","t":"num","d":4},
            {"k":"b","l":"Ancho (m)","t":"num","d":0.15},
            {"k":"h","l":"Alto (m)","t":"num","d":0.20},
            {"k":"largo","l":"Largo (m)","t":"num","d":6}]},
 {"op":"electrico","nombre":"Salidas eléctricas",
  "params":[{"k":"n","l":"Puntos","t":"num","d":12}]},
 {"op":"sanitario","nombre":"Puntos hidrosanitarios",
  "params":[{"k":"desague","l":"Puntos de descarga","t":"num","d":5},
            {"k":"agua","l":"Puntos de agua","t":"num","d":6}]},
 {"op":"unidades","nombre":"Conversor de unidades (HN)",
  "params":[{"k":"valor","l":"Valor","t":"num","d":1},
            {"k":"de","l":"De","t":"sel","opts":list(UNITS.keys()),"d":"vara"},
            {"k":"a","l":"A","t":"sel","opts":list(UNITS.keys()),"d":"m"}]},
]

def _f(v,d=0.0):
    try: return float(v)
    except Exception: return d

def run_calc(op,pa):
    rows=[]; items=[]
    def row(l,v): rows.append([l,v])
    if op=="hormigon":
        v=_f(pa.get("volumen"),1); mix=pa.get("mezcla","210")
        r=RECIPES["concreto210" if mix=="210" else "concreto280"]
        row("Volumen",f"{v:.3f} m³")
        for mid,c in r["mats"]:
            row(CAT_BY_ID[mid]["nombre"],f"{c*v:.3f} {CAT_BY_ID[mid]['unidad']}")
        items.append(mk_item("recipe",r["id"],v))
    elif op=="muro":
        L=_f(pa.get("largo"),6); H=_f(pa.get("alto"),2.8)
        area=L*H; esp=pa.get("esp","15")
        rid="mamp15" if esp=="15" else "mamp10"
        row("Área de muro",f"{area:.2f} m²")
        row("Bloques (12.5/m² + desp.)",f"{math.ceil(area*12.5*1.05)} u")
        row("Mortero aprox.",f"{area*0.022:.3f} m³")
        items.append(mk_item("recipe",rid,area))
        k=int(_f(pa.get("repello"),2)); kp=int(_f(pa.get("pintura"),2))
        if k>0: items.append(mk_item("recipe","repello",area*k,desc=f"Repello de muro ({k} cara/s)"))
        if kp>0: items.append(mk_item("recipe","pintura_full",area*kp,desc=f"Pintura de muro ({kp} cara/s)"))
    elif op=="acero":
        d=pa.get("diam","1/2")
        if d not in BAR_KG_M: d="1/2"
        n=_f(pa.get("n"),10); L=_f(pa.get("largo"),3)
        kgm=BAR_KG_M[d]; kg=n*L*kgm; barras=math.ceil(n*L/6.0)
        row("Peso total",f"{kg:.1f} kg  ({kg/QQ:.2f} qq)")
        row("Barras de 6 m a comprar",f"{barras} piezas")
        row("Alambre de amarre",f"{kg*0.025:.1f} lb")
        items.append(mk_item("supply",BAR_ID[d],barras))
        items.append(mk_item("supply","alambre_amarre",math.ceil(kg*0.025)))
        items.append(mk_item("recipe","acero_mo",kg))
    elif op=="losa":
        a=_f(pa.get("area"),48)
        row("Vigueta",f"{a*1.5:.1f} m"); row("Bovedilla",f"{math.ceil(a*9)} u")
        row("Concreto de compresión",f"{a*0.05:.2f} m³")
        items.append(mk_item("recipe","losa_vigueta",a))
        items.append(mk_item("recipe","apuntalam",a))
    elif op=="cubierta":
        a=_f(pa.get("area"),60); pies=_f(pa.get("pies"),12)
        lid="lamina_g26_8" if pies==8 else "lamina_g26_12"
        util=0.78*(pies*0.3048-0.15)
        hojas=math.ceil(a/util*1.03)
        row("Láminas (solape incl.)",f"{hojas} piezas de {pies:.0f}'")
        row("Tornillos",f"{math.ceil(a*4)} u")
        items.append(mk_item("supply",lid,hojas))
        items.append(mk_item("supply","tornillo_lamina",math.ceil(a*4)))
        items.append(mk_item("recipe","costanera",a))
        items.append(mk_item("recipe","cubierta_mo",a))
        cm=_f(pa.get("cumalate"),0)
        if cm>0: items.append(mk_item("supply","cumalate",math.ceil(cm/3)))
    elif op=="pintura":
        a=_f(pa.get("area"),100); manos=_f(pa.get("manos"),2)
        gal=math.ceil(a*manos/40.0)
        pid="pintura_latex" if pa.get("tipo","latex")=="latex" else "pintura_ext"
        row("Galones (40 m²/gal/mano)",f"{gal} gal")
        items.append(mk_item("supply",pid,gal))
        items.append(mk_item("recipe","pintura_mo",a*manos,desc=f"Aplicación de pintura ({manos:.0f} manos)"))
    elif op=="ceramica":
        a=_f(pa.get("area"),40); mc=_f(pa.get("m2caja"),1.5); dp=_f(pa.get("desp"),7)/100
        cajas=math.ceil(a*(1+dp)/mc); sacos=math.ceil(a/4); gr=math.ceil(a*0.3)
        row("Cajas",f"{cajas}"); row("Pega 20 kg",f"{sacos} sacos"); row("Boquilla",f"{gr} kg")
        items.append(mk_item("supply","ceramica_piso",cajas))
        items.append(mk_item("supply","pega_ceramica",sacos))
        items.append(mk_item("supply","grout",gr))
        items.append(mk_item("recipe","ceramica_mo",a))
    elif op=="excavacion":
        v=_f(pa.get("largo"),10)*_f(pa.get("ancho"),0.8)*_f(pa.get("prof"),0.6)
        esp=_f(pa.get("esponj"),1.25); viajes=math.ceil(v*esp/6)
        row("Volumen",f"{v:.2f} m³"); row("Material suelto",f"{v*esp:.2f} m³")
        row("Viajes de acarreo (6 m³)",f"{viajes}")
        items.append(mk_item("recipe","exc_maquina" if pa.get("maquina")=="si" else "exc_manual",v))
        if viajes>0: items.append(mk_item("supply","viaje_acarreo",viajes))
    elif op=="zapata":
        n=_f(pa.get("n"),8); b=_f(pa.get("b"),0.8); l=_f(pa.get("l"),0.8); h=_f(pa.get("h"),0.25)
        v=n*b*l*h; kg=v*60; fm=n*2*(b+l)*h
        row("Concreto",f"{v:.2f} m³"); row("Acero (60 kg/m³)",f"{kg:.0f} kg"); row("Formaleta",f"{fm:.1f} m²")
        items+=[mk_item("recipe","concreto210",v,desc="Concreto en zapatas"),
                mk_item("recipe","acero_hab",kg,desc="Acero en zapatas"),
                mk_item("recipe","formaleta",fm,desc="Formaleta de zapatas"),
                mk_item("recipe","exc_manual",v*1.3,desc="Excavación para zapatas")]
    elif op=="columna":
        n=_f(pa.get("n"),8); lado=_f(pa.get("lado"),0.15); alto=_f(pa.get("alto"),3)
        v=n*lado*lado*alto; kg=v*160; fm=n*4*lado*alto
        row("Concreto",f"{v:.2f} m³"); row("Acero (160 kg/m³)",f"{kg:.0f} kg"); row("Formaleta",f"{fm:.1f} m²")
        items+=[mk_item("recipe","concreto210",v,desc="Concreto en columnas"),
                mk_item("recipe","acero_hab",kg,desc="Acero en columnas"),
                mk_item("recipe","formaleta",fm,desc="Formaleta de columnas")]
    elif op=="viga":
        n=_f(pa.get("n"),4); b=_f(pa.get("b"),0.15); h=_f(pa.get("h"),0.2); L=_f(pa.get("largo"),6)
        v=n*b*h*L; kg=v*140; fm=n*(2*h+b)*L
        row("Concreto",f"{v:.2f} m³"); row("Acero (140 kg/m³)",f"{kg:.0f} kg"); row("Formaleta",f"{fm:.1f} m²")
        items+=[mk_item("recipe","concreto210",v,desc="Concreto en vigas/soleras"),
                mk_item("recipe","acero_hab",kg,desc="Acero en vigas/soleras"),
                mk_item("recipe","formaleta",fm,desc="Formaleta de vigas/soleras")]
    elif op=="electrico":
        n=_f(pa.get("n"),12)
        row("Salidas completas",f"{n:.0f} puntos")
        items.append(mk_item("recipe","elect_sal",n))
    elif op=="sanitario":
        nd=_f(pa.get("desague"),5); na=_f(pa.get("agua"),6)
        items.append(mk_item("recipe","sanit_punto",nd))
        items.append(mk_item("recipe","agua_punto",na))
        row("Descargas",f"{nd:.0f}"); row("Agua potable",f"{na:.0f}")
    elif op=="unidades":
        v=_f(pa.get("valor"),1); de=pa.get("de","vara"); a=pa.get("a","m")
        if de not in UNITS or a not in UNITS:
            row("Error","Unidad no reconocida.")
        else:
            cd,fd=UNITS[de]; ca,fa=UNITS[a]
            if cd!=ca: row("Error","Categorías distintas (longitud/área/volumen/masa/capacidad).")
            else: row("Resultado",f"{v} {de} = {v*fd/fa:.6f} {a}")
    return {"rows":rows,"items":items}

# ----------------------------------------------------------------------
# Generadores de proyectos
# ----------------------------------------------------------------------
GEN_OPS=[
 {"op":"vivienda","nombre":"Vivienda completa (estimación paramétrica)",
  "params":[{"k":"ancho","l":"Ancho (m)","t":"num","d":6},
            {"k":"largo","l":"Largo (m)","t":"num","d":8},
            {"k":"alto","l":"Altura de muros (m)","t":"num","d":2.8},
            {"k":"bloque","l":"Bloque exterior (cm)","t":"sel","opts":["15","10"],"d":"15"},
            {"k":"techo","l":"Techo","t":"sel","opts":["lamina","vigueta"],"d":"lamina"},
            {"k":"hab","l":"Habitaciones","t":"num","d":2},
            {"k":"banos","l":"Baños","t":"num","d":1},
            {"k":"puertas","l":"Puertas interiores","t":"num","d":3},
            {"k":"ceramica","l":"Piso cerámico","t":"sel","opts":["si","no"],"d":"si"}]},
 {"op":"perimetral","nombre":"Muro perimetral de bloque",
  "params":[{"k":"largo","l":"Longitud (m)","t":"num","d":30},
            {"k":"alto","l":"Altura (m)","t":"num","d":2.4},
            {"k":"sep","l":"Columnas cada (m)","t":"num","d":3},
            {"k":"repello","l":"Repello (caras)","t":"sel","opts":["0","1","2"],"d":"0"},
            {"k":"puas","l":"3 hilos de alambre de púas","t":"sel","opts":["no","si"],"d":"no"}]},
 {"op":"losa","nombre":"Losa de vigueta y bovedilla",
  "params":[{"k":"area","l":"Área (m²)","t":"num","d":50},
            {"k":"cielo","l":"Cielo raso Plycem","t":"sel","opts":["no","si"],"d":"no"}]},
 {"op":"piso","nombre":"Piso / firme de concreto",
  "params":[{"k":"area","l":"Área (m²)","t":"num","d":50},
            {"k":"esp","l":"Espesor (m)","t":"num","d":0.10},
            {"k":"malla","l":"Malla electrosoldada","t":"sel","opts":["no","si"],"d":"si"},
            {"k":"ceramica","l":"Cerámica encima","t":"sel","opts":["no","si"],"d":"no"}]},
 {"op":"techo","nombre":"Cubierta de lámina c/ estructura de madera",
  "params":[{"k":"area","l":"Área de techo (m²)","t":"num","d":60},
            {"k":"pies","l":"Lámina (pies)","t":"sel","opts":["8","12"],"d":"12"},
            {"k":"cumalate","l":"Cumalate (m)","t":"num","d":8}]},
 {"op":"bano","nombre":"Remodelación de baño",
  "params":[{"k":"piso","l":"Área de piso (m²)","t":"num","d":4},
            {"k":"pared","l":"Área de pared a enchapar (m²)","t":"num","d":12},
            {"k":"puntos","l":"Puntos hidrosanitarios","t":"num","d":4}]},
]

def _ch(nombre,items): return {"id":uid(),"nombre":nombre,"items":items}

def run_gen(op,pa):
    chs=[]
    if op=="vivienda":
        A=_f(pa.get("ancho"),6); L=_f(pa.get("largo"),8); H=_f(pa.get("alto"),2.8)
        area=A*L; per=2*(A+L); hab=_f(pa.get("hab"),2); banos=_f(pa.get("banos"),1)
        npu=_f(pa.get("puertas"),3); bl=pa.get("bloque","15"); techo=pa.get("techo","lamina")
        nz=math.ceil(per/3)+2
        vz=nz*0.8*0.8*0.25
        vc=per*0.20*0.25
        ncol=nz; vcol=ncol*0.15*0.15*H
        vs=per*0.15*0.20
        vanos=(npu+1)*0.8*2.1 + area*0.12
        aext=max(0.0,per*H-vanos*0.7)
        aint=max(0.0,(A+L)*0.9*H-vanos*0.3)
        amu=aext+aint
        chs.append(_ch("1. Preliminares",[
            mk_item("recipe","limpieza",area*1.2),
            mk_item("recipe","trazo",area)]))
        exc=vz*1.3+per*0.3*0.4
        chs.append(_ch("2. Movimiento de tierras",[
            mk_item("recipe","exc_manual",exc),
            mk_item("recipe","relleno",area*0.10),
            mk_item("supply","viaje_acarreo",math.ceil(exc*1.25/6))]))
        chs.append(_ch("3. Cimentación",[
            mk_item("recipe","concreto210",vz,desc="Concreto en zapatas"),
            mk_item("recipe","acero_hab",vz*60,desc="Acero en zapatas"),
            mk_item("recipe","formaleta",nz*4*0.8*0.25,desc="Formaleta de zapatas"),
            mk_item("recipe","concreto210",vc,desc="Cimiento corrido"),
            mk_item("recipe","acero_hab",vc*40,desc="Acero en cimiento corrido")]))
        chs.append(_ch("4. Estructura",[
            mk_item("recipe","concreto210",vcol,desc="Columnas de amarre 15x15"),
            mk_item("recipe","acero_hab",vcol*160,desc="Acero en columnas"),
            mk_item("recipe","formaleta",ncol*4*0.15*H,desc="Formaleta de columnas"),
            mk_item("recipe","concreto210",vs,desc="Viga solera 15x20"),
            mk_item("recipe","acero_hab",vs*140,desc="Acero en solera"),
            mk_item("recipe","formaleta",per*(2*0.20+0.15),desc="Formaleta de solera")]))
        chs.append(_ch("5. Mampostería",[
            mk_item("recipe","mamp15" if bl=="15" else "mamp10",aext,desc="Muros exteriores"),
            mk_item("recipe","mamp10",aint,desc="Muros interiores (bloque 10)")]))
        if techo=="vigueta":
            chs.append(_ch("6. Losa",[
                mk_item("recipe","losa_vigueta",area*1.05),
                mk_item("recipe","apuntalam",area*1.05)]))
        else:
            at=area*1.25
            r=run_calc("cubierta",{"area":at,"pies":"12","cumalate":A/3})
            chs.append(_ch("6. Cubierta",[mk_item("recipe","estruct_mad",at)]+r["items"]))
        ac=[]
        ac.append(mk_item("recipe","repello",amu*2,desc="Repello interior y exterior"))
        ac.append(mk_item("recipe","pintura_full",amu*2))
        if pa.get("ceramica","si")=="si":
            ac.append(mk_item("recipe","ceramica_full",area))
        else:
            ac.append(mk_item("recipe","piso_concreto",area))
        ac.append(mk_item("recipe","puerta_inst",npu+1))
        ac.append(mk_item("recipe","ventana_inst",round(area*0.12,1)))
        chs.append(_ch("7. Acabados",ac))
        sal=12+hab*4+banos*3
        chs.append(_ch("8. Instalaciones eléctricas",[
            mk_item("recipe","elect_sal",sal),
            mk_item("supply","interruptor",math.ceil(hab+banos+3)),
            mk_item("supply","centro_carga",1),
            mk_item("supply","breaker_1x20",4),
            mk_item("supply","foco_led",math.ceil(hab+banos+4)),
            mk_item("supply","electrodo",1)]))
        hd=[mk_item("recipe","zanja",12),
            mk_item("recipe","sanit_punto",banos*4+3),
            mk_item("recipe","agua_punto",banos*3+3),
            mk_item("supply","pvc_san4",2),
            mk_item("supply","registro",2),
            mk_item("supply","inodoro",banos),
            mk_item("supply","lavamanos",banos),
            mk_item("supply","llave_lav",banos),
            mk_item("supply","mezcl_ducha",banos),
            mk_item("supply","lavatrastos",1),
            mk_item("supply","tanque_1100",1),
            mk_item("supply","llave_paso",banos+2)]
        chs.append(_ch("9. Hidrosanitario",hd))
        resumen=f"Vivienda {area:.0f} m² — {len(sum([c['items'] for c in chs],[]))} ítems"
    elif op=="perimetral":
        Lg=_f(pa.get("largo"),30); H=_f(pa.get("alto"),2.4); sep=max(0.5,_f(pa.get("sep"),3))
        n=math.ceil(Lg/sep)+1; amu=Lg*H
        vc=Lg*0.20*0.30; vcol=n*0.15*0.15*H; vs=Lg*0.15*0.15
        it=[mk_item("recipe","exc_manual",Lg*0.3*0.4,desc="Zanja para cimiento"),
            mk_item("recipe","concreto210",vc,desc="Cimiento corrido 20x30"),
            mk_item("recipe","acero_hab",vc*40,desc="Acero en cimiento"),
            mk_item("recipe","concreto210",vcol,desc=f"Columnas 15x15 ({n:.0f} u)"),
            mk_item("recipe","acero_hab",vcol*160,desc="Acero en columnas"),
            mk_item("recipe","formaleta",n*4*0.15*H,desc="Formaleta de columnas"),
            mk_item("recipe","concreto210",vs,desc="Solera superior"),
            mk_item("recipe","acero_hab",vs*120,desc="Acero en solera"),
            mk_item("recipe","mamp15",amu)]
        k=int(_f(pa.get("repello"),0))
        if k>0: it.append(mk_item("recipe","repello",amu*k))
        if pa.get("puas")=="si":
            it.append(mk_item("supply","alambre_puas",math.ceil(Lg*3)))
        chs=[_ch("Muro perimetral",it)]
        resumen=f"Muro {Lg:.0f} m × {H:.1f} m"
    elif op=="losa":
        a=_f(pa.get("area"),50)
        it=[mk_item("recipe","losa_vigueta",a),mk_item("recipe","apuntalam",a)]
        if pa.get("cielo")=="si": it.append(mk_item("recipe","cielo_plycem",a))
        chs=[_ch("Losa",it)]; resumen=f"Losa {a:.0f} m²"
    elif op=="piso":
        a=_f(pa.get("area"),50); e=_f(pa.get("esp"),0.10); f=e/0.10
        it=[mk_item("supply","cem_gris_425",math.ceil(a*0.82*f)),
            mk_item("supply","arena",round(a*0.055*f,2)),
            mk_item("supply","grava_34",round(a*0.070*f,2)),
            mk_item("supply","plastico_negro",math.ceil(a*1.05)),
            mk_item("recipe","piso_mo",a)]
        if pa.get("malla")=="si": it.append(mk_item("supply","malla_electro",round(a*1.05,1)))
        if pa.get("ceramica")=="si": it.append(mk_item("recipe","ceramica_full",a))
        chs=[_ch("Piso",it)]; resumen=f"Piso {a:.0f} m², e={e*100:.0f} cm"
    elif op=="techo":
        a=_f(pa.get("area"),60)
        r=run_calc("cubierta",{"area":a,"pies":pa.get("pies","12"),"cumalate":_f(pa.get("cumalate"),8)})
        chs=[_ch("Cubierta",[mk_item("recipe","estruct_mad",a)]+r["items"])]
        resumen=f"Techo {a:.0f} m²"
    elif op=="bano":
        ap=_f(pa.get("piso"),4); aw=_f(pa.get("pared"),12); n=_f(pa.get("puntos"),4)
        chs=[_ch("Baño",[
            mk_item("recipe","ceramica_full",ap,desc="Cerámica de piso"),
            mk_item("recipe","ceramica_full",aw,desc="Cerámica de pared"),
            mk_item("recipe","sanit_punto",math.ceil(n/2)),
            mk_item("recipe","agua_punto",math.ceil(n/2)),
            mk_item("supply","inodoro",1),mk_item("supply","lavamanos",1),
            mk_item("supply","llave_lav",1),mk_item("supply","mezcl_ducha",1),
            mk_item("recipe","puerta_inst",1)])]
        resumen=f"Baño {ap:.0f} m²"
    else:
        return {"chapters":[],"resumen":"Operación desconocida"}
    return {"chapters":chs,"resumen":resumen}

# ----------------------------------------------------------------------
# Exportaciones: CSV, reporte HTML, respaldo
# ----------------------------------------------------------------------
def csv_presup(p,res):
    buf=io.StringIO(); w=csv.writer(buf,delimiter=";")
    w.writerow(["Capitulo","Descripcion","Unidad","Cantidad","Desp%","CostoDirecto","AIU","P.Unitario","Total"])
    for ch in p.get("chapters",[]):
        for it in ch.get("items",[]):
            r=res["items"][it["id"]]
            w.writerow([ch["nombre"],it["desc"],it["unidad"],it["cantidad"],it.get("desp",0),
                        f"{r['cd']:.2f}",f"{r['aiu']:.2f}",f"{r['pu']:.2f}",f"{r['tot']:.2f}"])
    w.writerow([]); w.writerow(["","","","","","","","SUBTOTAL",f"{res['agg']['sub']:.2f}"])
    w.writerow(["","","","","","","","ISV",f"{res['isv']:.2f}"])
    w.writerow(["","","","","","","","TOTAL",f"{res['grand']:.2f}"])
    return "\ufeff"+buf.getvalue()

def csv_compras(res):
    buf=io.StringIO(); w=csv.writer(buf,delimiter=";")
    w.writerow(["Insumo","Unidad","Cantidad tecnica","Presentacion","Cantidad a comprar","Precio","Importe"])
    for r in res["compras"]:
        w.writerow([r["nombre"],r["unidad"],r["cant"],r["compra"],r["qc"],
                    f"{r['precio']:.2f}",f"{r['importe']:.2f}"])
    return "\ufeff"+buf.getvalue()

def esc(s):
    return (str(s).replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")
            .replace('"',"&quot;"))

def L(v): return f"L {v:,.2f}"

def report_html(p):
    res=compute_project(p); s=SETTINGS
    aiu=p.get("aiu") or s["aiu"]
    h=[]
    h.append("<!doctype html><html lang=es><head><meta charset=utf-8>")
    h.append(f"<title>Presupuesto — {esc(p.get('nombre',''))}</title></head><body>")
    h.append(f"<h1>{esc(p.get('nombre','Proyecto'))}</h1>")
    h.append(f"<p>Cliente: {esc(p.get('cliente','—'))} · Ubicación: {esc(p.get('ubicacion','—'))} "
             f"· Fecha: {esc(p.get('fecha',TODAY()))} · Área: {p.get('area',0)} m²</p>")
    h.append(f"<p>Generado: {NOW_ISO()} · {APP_NAME} v{VERSION} · Moneda: HNL (L) · "
             f"TC referencia: {s['fx']['valor']:.4f} HNL/USD ({esc(s['fx']['fuente'])})</p><hr>")
    h.append("<h2>Resumen por capítulo</h2><table border=1 cellpadding=4>")
    h.append("<tr><th>Capítulo</th><th>Total (L)</th><th>%</th></tr>")
    g=res["grand"] or 1
    for c in res["chapters"]:
        h.append(f"<tr><td>{esc(c['nombre'])}</td><td align=right>{c['total']:,.2f}</td>"
                 f"<td align=right>{c['total']/g*100:.1f}%</td></tr>")
    a=res["agg"]
    h.append(f"<tr><td><b>Subtotal</b></td><td align=right><b>{a['sub']:,.2f}</b></td><td></td></tr>")
    if res["isv"]>0:
        h.append(f"<tr><td>ISV ({s['isv_tasa']:.0f}%)</td><td align=right>{res['isv']:,.2f}</td><td></td></tr>")
    h.append(f"<tr><td><b>TOTAL</b></td><td align=right><b>{res['grand']:,.2f}</b></td><td></td></tr></table>")
    if res["per_m2"]: h.append(f"<p>Costo por m²: <b>{L(res['per_m2'])}</b></p>")
    h.append(f"<p>Desglose: Materiales {L(a['mat'])} · Mano de obra {L(a['mo'])} · "
             f"Equipo {L(a['eq'])} · Herramientas {L(a['her'])} · "
             f"AIU ({res['aiu_pct']:.1f}%) {L(a['aiu'])}</p>")
    h.append("<h2>Detalle y APU</h2>")
    for ch in p.get("chapters",[]):
        h.append(f"<h3>{esc(ch['nombre'])}</h3><table border=1 cellpadding=4>")
        h.append("<tr><th>Descripción</th><th>Un</th><th>Cant</th><th>P.U. (L)</th><th>Total (L)</th></tr>")
        for it in ch.get("items",[]):
            r=res["items"][it["id"]]
            h.append(f"<tr><td>{esc(it['desc'])}</td><td>{esc(it['unidad'])}</td>"
                     f"<td align=right>{it['cantidad']}</td><td align=right>{r['pu']:,.2f}</td>"
                     f"<td align=right>{r['tot']:,.2f}</td></tr>")
            det=["<details><summary>APU</summary><table border=1 cellpadding=3>"]
            det.append("<tr><th>Insumo</th><th>Cant/un</th><th>Cant c/desp</th><th>Precio</th><th>Importe/un</th></tr>")
            for mid,c,q,price,imp in r["mdet"]:
                det.append(f"<tr><td>{esc(CAT_BY_ID.get(mid,{}).get('nombre',mid))}</td>"
                           f"<td>{c}</td><td>{q:.3f}</td><td align=right>{price:,.2f}</td>"
                           f"<td align=right>{imp:,.2f}</td></tr>")
            for rid,n,rate,cost in r["ldet"]:
                det.append(f"<tr><td>MO: {esc(CAT_BY_ID.get(rid,{}).get('nombre',rid))} ×{n} "
                           f"(rend. {(it.get('apu') or {}).get('rend',0)}/día, factor {s['prestaciones']:.2f})</td>"
                           f"<td></td><td></td><td align=right>{rate:,.2f}</td>"
                           f"<td align=right>{cost:,.2f}</td></tr>")
            for eid,c,price,imp in r["edet"]:
                det.append(f"<tr><td>EQ: {esc(CAT_BY_ID.get(eid,{}).get('nombre',eid))}</td>"
                           f"<td>{c}</td><td></td><td align=right>{price:,.2f}</td>"
                           f"<td align=right>{imp:,.2f}</td></tr>")
            det.append(f"<tr><td>Herramientas ({s['herramientas']:.0f}% MO)</td><td></td><td></td>"
                       f"<td></td><td align=right>{r['her']:,.2f}</td></tr>")
            det.append(f"<tr><td><b>Costo directo</b></td><td></td><td></td><td></td>"
                       f"<td align=right><b>{r['cd']:,.2f}</b></td></tr>")
            det.append(f"<tr><td>AIU {res['aiu_pct']:.1f}%</td><td></td><td></td><td></td>"
                       f"<td align=right>{r['aiu']:,.2f}</td></tr></table></details>")
            h.append(f"<tr><td colspan=5>{''.join(det)}</td></tr>")
        h.append("</table>")
    h.append("<h2>Lista de compras (redondeada a presentación)</h2><table border=1 cellpadding=4>")
    h.append("<tr><th>Insumo</th><th>Cant. técnica</th><th>Comprar</th><th>Presentación</th><th>Precio</th><th>Importe</th></tr>")
    for r in res["compras"]:
        h.append(f"<tr><td>{esc(r['nombre'])}</td><td align=right>{r['cant']} {esc(r['unidad'])}</td>"
                 f"<td align=right><b>{r['qc']}</b></td><td>{esc(r['compra'])}</td>"
                 f"<td align=right>{r['precio']:,.2f}</td><td align=right>{r['importe']:,.2f}</td></tr>")
    h.append("</table>")
    h.append("<h2>Insumos críticos (80% del costo de materiales)</h2><ol>")
    for r in res["pareto"]:
        h.append(f"<li>{esc(r['nombre'])}: {L(r['importe'])}</li>")
    h.append("</ol>")
    modo=p.get("isv_modo",s["isv_modo"])
    nota={"incluido":"Los precios unitarios se consideran con ISV incluido.",
          "agregar":f"Se agrega ISV del {s['isv_tasa']:.0f}% al subtotal.",
          "ninguno":"No se aplica ISV en este presupuesto."}.get(modo,"")
    h.append("<h2>Condiciones</h2><ul>")
    h.append(f"<li>{nota}</li>")
    h.append(f"<li>AIU aplicado: A {aiu.get('a',0)}% · I {aiu.get('i',0)}% · U {aiu.get('u',0)}%.</li>")
    h.append(f"<li>Mano de obra con factor de prestaciones {s['prestaciones']:.2f} y herramientas {s['herramientas']:.0f}% de MO.</li>")
    h.append("<li>Precios referenciales sujetos a cotización formal del proveedor; verifique antes de contratar.</li>")
    h.append("</ul><hr><p>_______________________<br>Elaborado por</p>")
    h.append("<p><button onclick='window.print()'>Imprimir / Guardar PDF</button></p>")
    h.append("</body></html>")
    return "".join(h)

def make_backup():
    global LAST_BACKUP
    name=f"respaldo_QTO_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
    path=os.path.join(DATA_DIR,name)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for fn in ("settings.json","price_overrides.json","price_history.json"):
            fp=os.path.join(DATA_DIR,fn)
            if os.path.exists(fp): z.write(fp,fn)
        pdir=paths()["projects"]
        for fn in os.listdir(pdir):
            if fn.endswith(".json"): z.write(os.path.join(pdir,fn),"projects/"+fn)
    LAST_BACKUP=path
    return name

def restore_backup(raw):
    z=zipfile.ZipFile(io.BytesIO(raw))
    for n in z.namelist():
        if ".." in n or n.startswith("/") or n.startswith("\\"): continue
        if n in ("settings.json","price_overrides.json","price_history.json") or \
           (n.startswith("projects/") and n.endswith(".json")):
            dest=os.path.join(DATA_DIR,n.replace("/",os.sep))
            os.makedirs(os.path.dirname(dest),exist_ok=True)
            with open(dest,"wb") as f: f.write(z.read(n))
    load_state()

# ----------------------------------------------------------------------
# Servidor HTTP local
# ----------------------------------------------------------------------
SHUTDOWN_EVENT=threading.Event()

class Handler(BaseHTTPRequestHandler):
    server_version=f"QTOHN/{VERSION}"
    def log_message(self,*a): pass

    def _send(self,code,body,ctype="application/json; charset=utf-8",extra=None):
        if isinstance(body,str): body=body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type",ctype)
        self.send_header("Content-Length",str(len(body)))
        self.send_header("Cache-Control","no-store")
        if extra:
            for k,v in extra.items(): self.send_header(k,v)
        self.end_headers()
        try: self.wfile.write(body)
        except Exception: pass

    def _json(self,obj,code=200):
        self._send(code,json.dumps(obj,ensure_ascii=False,default=str))

    def _body(self):
        n=int(self.headers.get("Content-Length",0) or 0)
        if n>8_000_000: raise ValueError("cuerpo demasiado grande")
        return self.rfile.read(n) if n else b""

    def _ok_host(self):
        host=(self.headers.get("Host") or "").split(":")[0].lower()
        return host in ("127.0.0.1","localhost","[::1]","::1")

    def do_GET(self):
        if not self._ok_host(): return self._send(403,"host no permitido","text/plain; charset=utf-8")
        u=urllib.parse.urlparse(self.path); q=urllib.parse.parse_qs(u.query); path=u.path
        try:
            if path=="/": return self._send(200,PAGE,"text/html; charset=utf-8")
            if path=="/favicon.ico": return self._send(204,b"","image/x-icon")
            if path=="/api/ping": return self._json({"app":APP_ID,"version":VERSION})
            if path=="/api/bootstrap":
                return self._json({"settings":SETTINGS,"catalog":catalog_view(),
                    "recipes":[{"id":r["id"],"desc":r["desc"],"unidad":r["unidad"]} for r in RECIPES.values()],
                    "calc_ops":CALC_OPS,"gen_ops":GEN_OPS,"version":VERSION,
                    "data_dir":DATA_DIR,"base_date":BASE_DATE.isoformat()})
            if path=="/api/projects":
                out=[]
                for fn in os.listdir(paths()["projects"]):
                    if fn.endswith(".json"):
                        fp=os.path.join(paths()["projects"],fn)
                        d=load_json(fp,{})
                        out.append({"id":d.get("id",fn[:-5]),"nombre":d.get("nombre",fn),
                                    "fecha":d.get("fecha",""),"mtime":os.path.getmtime(fp)})
                out.sort(key=lambda x:-x["mtime"])
                return self._json(out)
            if path=="/api/projects/get":
                pid=re.sub(r"[^\w-]","",q.get("id",[""])[0])
                d=load_json(os.path.join(paths()["projects"],pid+".json"),None)
                return self._json(d) if d else self._json({"error":"no existe"},404)
            if path=="/api/net/job":
                j=JOBS.get(q.get("id",[""])[0])
                return self._json(j or {"error":"job no existe"})
            if path=="/api/net/history":
                iid=q.get("id",[""])[0]
                return self._json([h for h in HISTORY if h["insumo"]==iid][-10:])
            if path=="/api/backup":
                return self._json({"ok":True,"file":make_backup()})
            if path=="/report":
                pid=re.sub(r"[^\w-]","",q.get("id",[""])[0])
                d=load_json(os.path.join(paths()["projects"],pid+".json"),None)
                if not d: return self._send(404,"Proyecto no guardado.","text/plain; charset=utf-8")
                return self._send(200,report_html(d),"text/html; charset=utf-8")
            if path=="/download":
                kind=q.get("kind",[""])[0]; pid=re.sub(r"[^\w-]","",q.get("id",[""])[0])
                if kind=="backup":
                    if not LAST_BACKUP or not os.path.exists(LAST_BACKUP): make_backup()
                    with open(LAST_BACKUP,"rb") as f: data=f.read()
                    return self._send(200,data,"application/zip",
                        {"Content-Disposition":f'attachment; filename="{os.path.basename(LAST_BACKUP)}"'})
                d=load_json(os.path.join(paths()["projects"],pid+".json"),None)
                if not d: return self._send(404,"Primero guarde el proyecto.","text/plain; charset=utf-8")
                if kind=="json":
                    return self._send(200,json.dumps(d,ensure_ascii=False,indent=1),
                        "application/json",{"Content-Disposition":f'attachment; filename="proyecto_{pid}.json"'})
                res=compute_project(d)
                if kind=="csv_presup": txt,name=csv_presup(d,res),f"presupuesto_{pid}.csv"
                elif kind=="csv_compras": txt,name=csv_compras(res),f"compras_{pid}.csv"
                else: return self._send(400,"tipo inválido","text/plain; charset=utf-8")
                return self._send(200,txt.encode("utf-8"),"text/csv; charset=utf-8",
                                  {"Content-Disposition":f'attachment; filename="{name}"'})
            return self._send(404,"no encontrado","text/plain; charset=utf-8")
        except Exception as ex:
            cprint("GET error:",traceback.format_exc())
            return self._json({"error":str(ex)},500)

    def do_POST(self):
        if not self._ok_host(): return self._send(403,"host no permitido","text/plain; charset=utf-8")
        origin=self.headers.get("Origin")
        if origin and "127.0.0.1" not in origin and "localhost" not in origin:
            return self._send(403,"origen no permitido","text/plain; charset=utf-8")
        u=urllib.parse.urlparse(self.path); path=u.path
        try:
            raw=self._body()
            if path=="/api/restore":
                restore_backup(raw); return self._json({"ok":True})
            d=json.loads(raw.decode("utf-8")) if raw else {}
            if path=="/api/projects/save":
                p=d.get("project") or d
                pid=re.sub(r"[^\w-]","",p.get("id") or uid()); p["id"]=pid
                save_json(os.path.join(paths()["projects"],pid+".json"),p)
                SETTINGS["last_project"]=pid; persist_settings()
                return self._json({"ok":True,"id":pid})
            if path=="/api/projects/delete":
                pid=re.sub(r"[^\w-]","",d.get("id",""))
                fp=os.path.join(paths()["projects"],pid+".json")
                if os.path.exists(fp): os.remove(fp)
                return self._json({"ok":True})
            if path=="/api/compute":
                return self._json(compute_project(d.get("project",d)))
            if path=="/api/mkitem":
                return self._json(mk_item(d.get("kind","supply"),d.get("key",""),
                    d.get("cantidad",1),d.get("desc"),d.get("desp"),d.get("unidad"),d.get("precio")))
            if path=="/api/calc/run":
                return self._json(run_calc(d.get("op"),d.get("params",{})))
            if path=="/api/gen/run":
                return self._json(run_gen(d.get("op"),d.get("params",{})))
            if path=="/api/settings":
                SETTINGS.update(d.get("settings",{})); persist_settings()
                return self._json({"ok":True,"settings":SETTINGS})
            if path=="/api/net/prices":
                ids=[i for i in d.get("ids",[]) if i in CAT_BY_ID]
                return self._json(job_prices(ids))
            if path=="/api/net/fx": return self._json(job_fx())
            if path=="/api/net/infl": return self._json(job_infl())
            if path=="/api/net/cancel":
                j=JOBS.get(d.get("id"))
                if j: j["cancel"]=True
                return self._json({"ok":True})
            if path=="/api/net/apply":
                apply_price(d["insumo"],d["precio"],d.get("fuente","Manual"),
                            d.get("url",""),d.get("evidencia",""))
                return self._json({"ok":True,"catalog":catalog_view()})
            if path=="/api/net/source":
                iid=d.get("insumo")
                if iid not in CAT_BY_ID: return self._json({"error":"insumo desconocido"},400)
                ov=OVERRIDES.setdefault(iid,{})
                ov["url"]=d.get("url",""); persist_prices()
                return self._json({"ok":True})
            if path=="/api/import":
                items=import_csv_text(d.get("csv",""))
                return self._json({"items":items,"n":len(items)})
            if path=="/api/shutdown":
                self._json({"ok":True}); SHUTDOWN_EVENT.set()
                return
            return self._json({"error":"ruta inválida"},404)
        except Exception as ex:
            cprint("POST error:",traceback.format_exc())
            return self._json({"error":str(ex)},500)

def import_csv_text(txt):
    txt=str(txt).lstrip("\ufeff")
    lines=[l for l in txt.splitlines() if l.strip()]
    if not lines: return []
    delim=";" if lines[0].count(";")>=lines[0].count(",") else ","
    rows=list(csv.reader(lines,delimiter=delim))
    hdr=[norm(x).strip() for x in rows[0]]
    def col(*names):
        for n in names:
            for i,h in enumerate(hdr):
                if h==n: return i
        for n in names:
            for i,h in enumerate(hdr):
                if n in h: return i
        return None
    ci_d=col("descripcion","concepto","detalle","item")
    ci_u=col("unidad","un")
    ci_c=col("cantidad","cant","qty")
    ci_p=col("precio unitario","p.unitario","p.u","precio","pu","unitario","costo")
    out=[]
    start=1 if ci_d is not None else 0
    for r in rows[start:]:
        if not r: continue
        desc=r[ci_d] if ci_d is not None and ci_d<len(r) else r[0]
        u=r[ci_u] if ci_u is not None and ci_u<len(r) else "u"
        cant=parse_num(r[ci_c]) if ci_c is not None and ci_c<len(r) else None
        cant=cant if cant is not None else 1.0
        precio=None
        if ci_p is not None and ci_p<len(r):
            precio=parse_num(str(r[ci_p]).replace("L","").replace("l",""))
        out.append(mk_item("custom","",cant,desc=desc,unidad=u,precio=precio))
    return out

# ----------------------------------------------------------------------
# Interfaz (HTML + JS, estilos nativos del navegador)
# ----------------------------------------------------------------------
PAGE = r'''<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>QTO Honduras</title>
</head>
<body>
<h1>QTO Honduras <small>— cuantificación, APU y presupuesto</small></h1>
<p>
 Proyecto: <select id="proj_sel" onchange="openProject(this.value)"></select>
 <button onclick="newProject()">Nuevo</button>
 <button onclick="saveProject(false)">Guardar</button>
 <button onclick="dupProject()">Duplicar</button>
 <button onclick="delProject()">Eliminar</button>
 <span id="save_lbl"></span>
 | Moneda: <select id="mon_sel" onchange="setMoneda(this.value)"><option value="HNL">Lempiras (L)</option><option value="USD">Dólares ($)</option></select>
 <span id="fx_lbl"></span>
 | <button onclick="undo()">Deshacer (Ctrl+Z)</button>
</p>
<p>
 <button onclick="setTab('presup')" id="tb_presup"><b>Presupuesto</b></button>
 <button onclick="setTab('precios')" id="tb_precios">Precios y red</button>
 <button onclick="setTab('calc')" id="tb_calc">Calculadoras</button>
 <button onclick="setTab('gen')" id="tb_gen">Generadores</button>
 <button onclick="setTab('compras')" id="tb_compras">Lista de compras</button>
 <button onclick="setTab('reportes')" id="tb_reportes">Reportes</button>
 <button onclick="setTab('ajustes')" id="tb_ajustes">Ajustes</button>
 <button onclick="setTab('ayuda')" id="tb_ayuda">Ayuda</button>
</p>
<hr>

<div id="tab_presup">
 <fieldset><legend>Datos del proyecto</legend>
  Nombre <input id="m_nombre" size="30" onchange="updMeta('nombre',this.value)">
  Cliente <input id="m_cliente" size="20" onchange="updMeta('cliente',this.value)">
  Ubicación <input id="m_ubicacion" size="20" onchange="updMeta('ubicacion',this.value)">
  Área m² <input id="m_area" type="number" step="0.01" size="6" onchange="updMeta('area',this.value)">
  Fecha <input id="m_fecha" type="date" onchange="updMeta('fecha',this.value)">
 </fieldset>
 <fieldset><legend>Parámetros de costo</legend>
  A% <input id="a_a" type="number" step="0.1" size="4" onchange="updAiu()">
  I% <input id="a_i" type="number" step="0.1" size="4" onchange="updAiu()">
  U% <input id="a_u" type="number" step="0.1" size="4" onchange="updAiu()">
  ISV <select id="a_isv" onchange="updMeta('isv_modo',this.value)">
   <option value="incluido">Incluido en precios</option>
   <option value="agregar">Agregar al subtotal</option>
   <option value="ninguno">No aplicar</option></select>
  <span id="param_lbl"></span>
 </fieldset>
 <p>
  Agregar:
  <select id="add_kind" onchange="fillAddSel()">
   <option value="recipe">Actividad con APU</option>
   <option value="supply">Insumo directo</option>
   <option value="custom">Ítem libre</option>
  </select>
  <select id="add_key"></select>
  <span id="add_custom" hidden>
   <input id="add_desc" placeholder="Descripción" size="25">
   <input id="add_unidad" placeholder="Unidad" size="5">
   <input id="add_precio" type="number" step="0.01" placeholder="P.U. directo" size="8">
  </span>
  Cantidad <input id="add_cant" type="number" step="0.01" value="1" size="6">
  Capítulo <select id="add_ch"></select>
  <button onclick="addItem()">Agregar ítem</button>
  | <input id="new_ch_name" placeholder="Nuevo capítulo" size="15">
  <button onclick="addChapter()">Crear capítulo</button>
 </p>
 <table border="1" cellpadding="4" id="items_table" width="100%"></table>
 <h3>Totales</h3>
 <div id="totbox"></div>
 <div id="warns"></div>
</div>

<div id="tab_precios" hidden>
 <fieldset><legend>Tipo de cambio e inflación</legend>
  <span id="fx_info"></span>
  <button onclick="refreshFx()">Actualizar TC en línea</button>
  <button onclick="refreshInfl()">Actualizar inflación (Banco Mundial)</button>
  <p>TC manual: <input id="fx_manual" type="number" step="0.0001" size="8">
   <button onclick="setFxManual()">Fijar</button>
   Inflación anual % manual: <input id="infl_manual" type="number" step="0.1" size="5">
   <button onclick="setInflManual()">Fijar</button>
   <label><input type="checkbox" id="ajustar_infl" onchange="SET.ajustar_inflacion=this.checked;saveSettings();compute()"> Ajustar precios base por inflación</label></p>
 </fieldset>
 <p>
  Filtro <input id="pfilter" size="25" oninput="renderPrices()" placeholder="nombre, categoría, alias…">
  <button onclick="startPrices(selectedIds())">Buscar en red (seleccionados)</button>
  <button onclick="startPrices(CAT.map(c=>c.id))">Buscar TODO (lento)</button>
  <button onclick="cancelJob()">Cancelar sondeo</button>
  <span id="job_lbl"></span>
 </p>
 <table border="1" cellpadding="3" id="ptable" width="100%"></table>
 <h3>Candidatos encontrados</h3>
 <div id="cands"><p>Sin sondeo aún. Seleccione insumos y pulse «Buscar en red». Cada candidato muestra su evidencia y fuente; aplique solo los que considere válidos.</p></div>
 <h3>Bitácora de red</h3>
 <pre id="netlog"></pre>
</div>

<div id="tab_calc" hidden>
 <p>Operación: <select id="calc_op" onchange="calcForm()"></select>
  <button onclick="runCalc()">Calcular</button></p>
 <div id="calc_form"></div>
 <div id="calc_out"></div>
</div>

<div id="tab_gen" hidden>
 <p>Tipo: <select id="gen_op" onchange="genForm()"></select>
  <button onclick="runGen()">Generar vista previa</button></p>
 <div id="gen_form"></div>
 <div id="gen_out"></div>
</div>

<div id="tab_compras" hidden>
 <p><button onclick="dl('csv_compras')">Exportar CSV de compras</button>
 Consolidado de materiales con redondeo a presentación comercial (sacos, piezas, cajas, quintales…).</p>
 <div id="compras_box"></div>
</div>

<div id="tab_reportes" hidden>
 <p>
  <button onclick="openReport()">Reporte completo (imprimir / PDF)</button>
  <button onclick="dl('csv_presup')">CSV presupuesto</button>
  <button onclick="dl('csv_compras')">CSV compras</button>
  <button onclick="dl('json')">Proyecto JSON</button>
 </p>
 <p>Importar CSV (columnas: descripcion; unidad; cantidad; precio):<br>
  <input type="file" id="imp_file" accept=".csv,.txt">
  <button onclick="importCsv()">Importar al presupuesto</button></p>
 <div id="rep_summary"></div>
</div>

<div id="tab_ajustes" hidden>
 <fieldset><legend>General</legend>
  Ciudad <input id="s_ciudad" size="15">
  Factor prestaciones MO <input id="s_prest" type="number" step="0.01" size="5">
  Herramientas % MO <input id="s_herr" type="number" step="0.1" size="5">
  Desperdicio % por defecto <input id="s_desp" type="number" step="0.1" size="5">
  ISV % <input id="s_isvt" type="number" step="0.1" size="5">
  <label><input type="checkbox" id="s_auto"> Aplicar automáticamente candidatos de alta confianza</label>
  <p><button onclick="saveSettingsFromForm()">Guardar ajustes</button></p>
 </fieldset>
 <fieldset><legend>Dominios priorizados en búsquedas (uno por línea)</legend>
  <textarea id="s_doms" rows="4" cols="50"></textarea>
 </fieldset>
 <fieldset><legend>Jornales y equipo (L/día o L/hora)</legend>
  <table border="1" cellpadding="3" id="mo_table"></table>
 </fieldset>
 <fieldset><legend>Datos y respaldo</legend>
  <p>Carpeta de datos: <code id="s_dir"></code></p>
  <button onclick="backup()">Crear respaldo .zip</button>
  <span id="bk_lbl"></span>
  <p>Restaurar respaldo: <input type="file" id="rs_file" accept=".zip">
   <button onclick="restore()">Restaurar</button></p>
  <button onclick="shutdownApp()">Cerrar aplicación</button>
 </fieldset>
</div>

<div id="tab_ayuda" hidden>
 <h3>Unidades usadas en Honduras</h3>
 <table border="1" cellpadding="4">
  <tr><th>Unidad</th><th>Equivalencia</th></tr>
  <tr><td>Vara</td><td>0.8359 m (1 m ≈ 1.196 varas)</td></tr>
  <tr><td>Quintal (qq)</td><td>100 lb = 45.36 kg</td></tr>
  <tr><td>Saco de cemento</td><td>42.5 kg</td></tr>
  <tr><td>Pie tablar (pt)</td><td>1" × 12" × 1' de madera</td></tr>
  <tr><td>Bloque estándar</td><td>15×20×40 cm (6") · 12.5 bloques/m²</td></tr>
  <tr><td>Galón</td><td>3.785 L</td></tr>
 </table>
 <h3>Cómo se calcula cada precio unitario (APU)</h3>
 <ul>
  <li><b>Materiales</b>: cantidades por unidad × precio efectivo × (1 + desperdicio%).</li>
  <li><b>Mano de obra</b>: Σ(jornal × cuadrilla) ÷ rendimiento diario × factor de prestaciones.</li>
  <li><b>Equipo</b>: alquiler por unidad de ítem.</li>
  <li><b>Herramientas</b>: % de la mano de obra.</li>
  <li><b>Costo directo</b> = materiales + MO + equipo + herramientas. Luego se aplica <b>AIU</b> (Administración, Imprevistos, Utilidad).</li>
  <li><b>ISV</b>: 15% en Honduras; configurable como incluido, agregado o no aplicado.</li>
 </ul>
 <h3>Precios y red</h3>
 <ul>
  <li>Los precios base son referenciales (dic-2026) y totalmente editables.</li>
  <li>«Buscar en red» consulta buscadores públicos y páginas de proveedores; extrae montos en L/$ con su contexto y los propone como candidatos. Usted confirma.</li>
  <li>Puede fijar una URL de proveedor por insumo (botón «Fuente») para sondeos directos.</li>
  <li>El tipo de cambio se obtiene de dos APIs públicas; la inflación de Honduras del Banco Mundial y se usa para envejecer precios base antiguos.</li>
  <li>Consultas puntuales con pausa entre peticiones y caché local. Verifique siempre con cotización formal.</li>
 </ul>
 <h3>Ventana y empaquetado .exe</h3>
 <p>La aplicación abre en ventana propia e independiente (sin pestañas). Si prefiere una pestaña del navegador, ejecútela con <code>--tab</code>. Para ventana nativa real instale <code>pywebview</code> y use <code>--native</code>.</p>
 <pre>pip install pyinstaller
pyinstaller --onefile --name QTO-Honduras qto_honduras.py
(Opcional: --noconsole --icon app.ico)
Con pywebview: --hidden-import webview.platforms.edgechromium</pre>
 <p>Los datos quedan en la carpeta QTO_datos junto al ejecutable (portable).</p>
 <p id="about"></p>
</div>

<script>
"use strict";
let B=null, SET=null, CAT=[], CATID={}, RECIPES=[], P=null, C=null;
let UNDO=[], LASTCANDS={}, JOBID=null, JOBTIMER=null, GENPRE=null, CALCPRE=null;
let CALCOPS=[], GENOPS=[], MON="HNL", FXV=26.3, CANDSIG="";
const $=id=>document.getElementById(id);
const esc=s=>String(s==null?"":s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
const nf=new Intl.NumberFormat("es-HN",{minimumFractionDigits:2,maximumFractionDigits:2});
function money(v){ if(v==null||isNaN(v)) return "—";
 if(MON==="USD"){ return "$ "+nf.format(v/FXV); } return "L "+nf.format(v); }
function debounce(fn,ms){ let t; return (...a)=>{clearTimeout(t); t=setTimeout(()=>fn(...a),ms);}; }
function normJs(s){ return String(s).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,""); }
function safeUrl(u){ return /^https?:\/\//i.test(String(u))?String(u):"#"; }
function parseMoneyJs(v){
 let t=String(v==null?"":v).trim().replace(/[Ll$%\s]/g,"");
 if(!t) return NaN;
 if(t.includes(",")&&t.includes(".")){
  if(t.lastIndexOf(",")>t.lastIndexOf(".")) t=t.replace(/\./g,"").replace(",",".");
  else t=t.replace(/,/g,"");
 } else if(t.includes(",")){
  const p=t.split(","); t=(p.length===2&&p[1].length===2)?t.replace(",","."):t.replace(/,/g,"");
 } else if(t.includes(".")){
  const p=t.split("."); if(p.length>2||(p.length===2&&p[1].length===3&&p[0].length<=3)) t=t.replace(/\./g,"");
 }
 return parseFloat(t);
}

async function api(path,method="GET",body=null){
 const opt={method,headers:{}};
 if(body!==null){ opt.headers["Content-Type"]="application/json"; opt.body=JSON.stringify(body); }
 const r=await fetch(path,opt);
 if(!r.ok){ let m; try{m=(await r.json()).error;}catch(e){m=r.statusText;} throw new Error(m||("HTTP "+r.status)); }
 return r.json();
}

async function boot(){
 B=await api("/api/bootstrap");
 SET=B.settings; CAT=B.catalog; RECIPES=B.recipes; CALCOPS=B.calc_ops; GENOPS=B.gen_ops;
 CATID={}; CAT.forEach(c=>CATID[c.id]=c);
 MON=SET.moneda||"HNL"; FXV=SET.fx.valor;
 $("mon_sel").value=MON;
 $("about").textContent="Versión "+B.version+" · datos en "+B.data_dir+" · precios base "+B.base_date;
 $("s_dir").textContent=B.data_dir;
 await refreshProjects();
 const last=SET.last_project;
 let opened=false;
 if(last){ try{ const d=await api("/api/projects/get?id="+last); if(d&&d.id){P=d;opened=true;} }catch(e){} }
 if(!opened) P=blankProject();
 fillCalcOps(); fillGenOps(); renderAll(); compute();
}
function blankProject(){
 return {id:(crypto.randomUUID?crypto.randomUUID().replace(/-/g,"").slice(0,10):String(Date.now())),
  nombre:"Proyecto nuevo",cliente:"",ubicacion:SET.ciudad,fecha:new Date().toISOString().slice(0,10),
  area:0,aiu:{...SET.aiu},isv_modo:SET.isv_modo,
  chapters:[{id:"c"+Date.now(),nombre:"1. General",items:[]}]};
}
async function refreshProjects(){
 const list=await api("/api/projects");
 $("proj_sel").innerHTML='<option value="">— abrir —</option>'+
  list.map(p=>`<option value="${p.id}" ${P&&P.id===p.id?"selected":""}>${esc(p.nombre)}</option>`).join("");
}
async function openProject(id){ if(!id) return;
 try{ const d=await api("/api/projects/get?id="+id); if(d&&d.id){ pushUndo(); P=d; renderAll(); compute(); } }
 catch(e){ alert("No se pudo abrir: "+e.message); } }
function newProject(){ pushUndo(); P=blankProject(); renderAll(); compute(); }
async function saveProject(auto){
 try{ await api("/api/projects/save","POST",{project:P});
  $("save_lbl").textContent=" guardado "+new Date().toLocaleTimeString();
  if(!auto) refreshProjects();
 }catch(e){ $("save_lbl").textContent=" error al guardar: "+e.message; }
}
const autosave=debounce(()=>saveProject(true),1200);
async function dupProject(){ pushUndo(); P.id=blankProject().id; P.nombre=P.nombre+" (copia)";
 renderAll(); await saveProject(false); refreshProjects(); }
async function delProject(){ if(!confirm("¿Eliminar el proyecto actual del disco?")) return;
 await api("/api/projects/delete","POST",{id:P.id}); P=blankProject(); renderAll(); compute(); refreshProjects(); }
function pushUndo(){ UNDO.push(JSON.stringify(P)); if(UNDO.length>40)UNDO.shift(); }
function undo(){ if(!UNDO.length) return; P=JSON.parse(UNDO.pop()); renderAll(); compute(); refreshProjects(); }
document.addEventListener("keydown",e=>{ if(e.ctrlKey&&e.key.toLowerCase()==="z"){e.preventDefault();undo();} });

function setTab(t){
 ["presup","precios","calc","gen","compras","reportes","ajustes","ayuda"].forEach(x=>{
  $("tab_"+x).hidden=(x!==t);
  const btn=$("tb_"+x); const txt=btn.textContent;
  btn.innerHTML=(x===t)?"<b>"+esc(txt)+"</b>":esc(txt);
 });
 if(t==="precios") renderPrices();
 if(t==="compras") renderCompras();
 if(t==="ajustes") renderSettings();
 if(t==="reportes") renderRepSummary();
}
async function setMoneda(m){ MON=m; SET.moneda=m;
 try{ await api("/api/settings","POST",{settings:{moneda:m}}); }catch(e){}
 renderComputed(); renderPrices(); }
function renderAll(){
 $("m_nombre").value=P.nombre||""; $("m_cliente").value=P.cliente||"";
 $("m_ubicacion").value=P.ubicacion||""; $("m_area").value=P.area||"";
 $("m_fecha").value=P.fecha||"";
 $("a_a").value=P.aiu.a; $("a_i").value=P.aiu.i; $("a_u").value=P.aiu.u;
 $("a_isv").value=P.isv_modo||"incluido";
 $("fx_lbl").textContent=" TC: "+FXV.toFixed(4)+" L/USD ("+SET.fx.fuente+")";
 fillAddSel(); fillChSel(); renderItems();
}
function updMeta(k,v){ P[k]=(k==="area")?(parseFloat(v)||0):v; if(k==="nombre")refreshProjects(); markDirty(); }
function updAiu(){ P.aiu={a:parseFloat($("a_a").value)||0,i:parseFloat($("a_i").value)||0,u:parseFloat($("a_u").value)||0}; markDirty(); }
function markDirty(){ compute(); autosave(); }

function ensureChapter(){ if(!P.chapters.length) P.chapters.push({id:"c"+Date.now(),nombre:"1. General",items:[]}); }
function fillChSel(){ $("add_ch").innerHTML=P.chapters.map(c=>`<option value="${c.id}">${esc(c.nombre)}</option>`).join(""); }
function fillAddSel(){
 const k=$("add_kind").value;
 $("add_custom").hidden=(k!=="custom");
 if(k==="recipe") $("add_key").innerHTML=RECIPES.map(r=>`<option value="${r.id}">${esc(r.desc)} (${esc(r.unidad)})</option>`).join("");
 else if(k==="supply"){
  const cats={}; CAT.forEach(c=>{ if(c.cat!=="Mano de obra"){(cats[c.cat]=cats[c.cat]||[]).push(c);} });
  $("add_key").innerHTML=Object.keys(cats).map(g=>`<optgroup label="${esc(g)}">`+
   cats[g].map(c=>`<option value="${c.id}">${esc(c.nombre)} — ${money(c.efec)}/${esc(c.unidad)}</option>`).join("")+"</optgroup>").join("");
 } else $("add_key").innerHTML="";
}
async function addItem(){
 ensureChapter();
 const kind=$("add_kind").value, cant=parseFloat($("add_cant").value)||1;
 const chid=$("add_ch").value||P.chapters[0].id;
 let it;
 try{
  if(kind==="custom") it=await api("/api/mkitem","POST",{kind:"custom",cantidad:cant,
    desc:$("add_desc").value||"Ítem",unidad:$("add_unidad").value||"u",
    precio:parseFloat($("add_precio").value)||null});
  else it=await api("/api/mkitem","POST",{kind,key:$("add_key").value,cantidad:cant});
 }catch(e){ alert("No se pudo crear el ítem: "+e.message); return; }
 pushUndo();
 P.chapters.find(c=>c.id===chid).items.push(it);
 renderItems(); markDirty();
}
function addChapter(){ const n=$("new_ch_name").value.trim()||("Capítulo "+(P.chapters.length+1));
 pushUndo(); P.chapters.push({id:"c"+Date.now()+Math.floor(Math.random()*1000),nombre:n,items:[]}); $("new_ch_name").value="";
 fillChSel(); renderItems(); markDirty(); }
function delChapter(id){ if(!confirm("¿Eliminar capítulo y sus ítems?"))return; pushUndo();
 P.chapters=P.chapters.filter(c=>c.id!==id); fillChSel(); renderItems(); markDirty(); }
function updChName(id,v){ const c=P.chapters.find(x=>x.id===id); if(c){c.nombre=v; fillChSel(); renderItems(); autosave();} }
function findItem(id){ for(const c of P.chapters) for(const it of c.items) if(it.id===id) return [c,it]; return [null,null]; }
function upd(id,field,v){ const [,it]=findItem(id); if(!it)return;
 if(field==="cantidad"||field==="desp") it[field]=parseFloat(v)||0;
 else if(field==="override"){ const n=parseFloat(v); it.override=(v===""||v==null||isNaN(n))?null:n; }
 else it[field]=v;
 markDirty(); }
function moveItem(id,chid){ const [c,it]=findItem(id); if(!c||!it||c.id===chid)return; pushUndo();
 c.items=c.items.filter(x=>x.id!==id); P.chapters.find(x=>x.id===chid).items.push(it);
 renderItems(); markDirty(); }
async function dupItem(id){ const [c,it]=findItem(id); if(!it)return; pushUndo();
 const cp=JSON.parse(JSON.stringify(it)); cp.id=(Math.random().toString(16).slice(2,12));
 c.items.push(cp); renderItems(); markDirty(); }
function delItem(id){ const [c]=findItem(id); if(!c)return; pushUndo();
 c.items=c.items.filter(x=>x.id!==id); renderItems(); markDirty(); }

function renderItems(){
 let h="";
 for(const c of P.chapters){
  h+=`<tr><td colspan="11"><b><input value="${esc(c.nombre)}" size="30" onchange="updChName('${c.id}',this.value)"></b>
   <button onclick="delChapter('${c.id}')">eliminar capítulo</button>
   <span id="cht_${c.id}"></span></td></tr>`;
  h+=`<tr><th>Descripción</th><th>Un</th><th>Cantidad</th><th>Desp%</th><th>P. directo</th><th>P.U.</th><th>Total</th><th>Capítulo</th><th>APU</th><th></th><th></th></tr>`;
  for(const it of c.items){
   h+=`<tr>
    <td><input value="${esc(it.desc)}" size="34" onchange="upd('${it.id}','desc',this.value)"></td>
    <td><input value="${esc(it.unidad)}" size="4" onchange="upd('${it.id}','unidad',this.value)"></td>
    <td><input type="number" step="0.01" value="${it.cantidad}" size="6" onchange="upd('${it.id}','cantidad',this.value)"></td>
    <td><input type="number" step="0.1" value="${it.desp}" size="4" onchange="upd('${it.id}','desp',this.value)"></td>
    <td><input type="number" step="0.01" value="${it.override==null?"":it.override}" placeholder="auto" size="7" onchange="upd('${it.id}','override',this.value)"></td>
    <td align="right" id="pu_${it.id}"></td>
    <td align="right" id="tot_${it.id}"></td>
    <td><select onchange="moveItem('${it.id}',this.value)">`+
      P.chapters.map(x=>`<option value="${x.id}" ${x.id===c.id?"selected":""}>${esc(x.nombre)}</option>`).join("")+
    `</select></td>
    <td><button onclick="toggleApu('${it.id}')">APU</button></td>
    <td><button onclick="dupItem('${it.id}')">⧉</button></td>
    <td><button onclick="delItem('${it.id}')">✕</button></td></tr>
    <tr id="apu_${it.id}" hidden><td colspan="11"></td></tr>`;
  }
 }
 $("items_table").innerHTML=h;
 renderComputed();
}
function toggleApu(id){
 const tr=$("apu_"+id);
 if(!tr.hidden){ tr.hidden=true; return; }
 const [,it]=findItem(id); if(!it)return;
 const pr=C?C.prices:{};
 let h="<table border=1 cellpadding=3><tr><th colspan=5>Materiales (por unidad)</th></tr>";
 h+="<tr><th>Insumo</th><th>Cant/un</th><th>Precio</th><th>Importe</th><th></th></tr>";
 it.apu.mats.forEach((m,i)=>{
  h+=`<tr><td><select onchange="apuUpd('${id}','mats',${i},0,this.value)">`+
   CAT.map(c=>`<option value="${c.id}" ${c.id===m[0]?"selected":""}>${esc(c.nombre)}</option>`).join("")+
   `</select></td>
   <td><input type="number" step="0.001" value="${m[1]}" size="7" onchange="apuUpd('${id}','mats',${i},1,this.value)"></td>
   <td align=right>${money(pr[m[0]]||0)}</td>
   <td align=right>${money((pr[m[0]]||0)*m[1]*(1+it.desp/100))}</td>
   <td><button onclick="apuDel('${id}','mats',${i})">✕</button></td></tr>`;
 });
 h+=`<tr><td colspan=5><button onclick="apuAdd('${id}','mats')">+ material</button></td></tr>`;
 h+=`<tr><th colspan=5>Mano de obra — rendimiento de cuadrilla: <input type="number" step="0.1" value="${it.apu.rend}" size="6" onchange="apuRend('${id}',this.value)"> ${esc(it.unidad)}/día</th></tr>`;
 it.apu.crew.forEach((m,i)=>{
  h+=`<tr><td><select onchange="apuUpd('${id}','crew',${i},0,this.value)">`+
   CAT.filter(c=>c.cat==="Mano de obra").map(c=>`<option value="${c.id}" ${c.id===m[0]?"selected":""}>${esc(c.nombre)}</option>`).join("")+
   `</select></td><td>× <input type="number" step="1" value="${m[1]}" size="3" onchange="apuUpd('${id}','crew',${i},1,this.value)"></td>
   <td align=right>${money(pr[m[0]]||0)}/jornal</td><td colspan=2><button onclick="apuDel('${id}','crew',${i})">✕</button></td></tr>`;
 });
 h+=`<tr><td colspan=5><button onclick="apuAdd('${id}','crew')">+ mano de obra</button></td></tr>`;
 h+=`<tr><th colspan=5>Equipo</th></tr>`;
 it.apu.eq.forEach((m,i)=>{
  h+=`<tr><td><select onchange="apuUpd('${id}','eq',${i},0,this.value)">`+
   CAT.filter(c=>c.cat==="Equipo y transporte").map(c=>`<option value="${c.id}" ${c.id===m[0]?"selected":""}>${esc(c.nombre)}</option>`).join("")+
   `</select></td><td><input type="number" step="0.01" value="${m[1]}" size="6" onchange="apuUpd('${id}','eq',${i},1,this.value)"></td>
   <td align=right>${money(pr[m[0]]||0)}</td><td align=right>${money((pr[m[0]]||0)*m[1])}</td>
   <td><button onclick="apuDel('${id}','eq',${i})">✕</button></td></tr>`;
 });
 h+=`<tr><td colspan=5><button onclick="apuAdd('${id}','eq')">+ equipo</button></td></tr></table>`;
 tr.firstElementChild.innerHTML=h; tr.hidden=false;
}
function apuUpd(id,sec,i,f,v){ const [,it]=findItem(id);
 it.apu[sec][i][f]=(f===1)?(parseFloat(v)||0):v; toggleApuRefresh(id); markDirty(); }
function apuRend(id,v){ const [,it]=findItem(id); it.apu.rend=parseFloat(v)||0; markDirty(); }
function apuDel(id,sec,i){ const [,it]=findItem(id); it.apu[sec].splice(i,1); toggleApuRefresh(id); markDirty(); }
function apuAdd(id,sec){ const [,it]=findItem(id);
 const def=sec==="mats"?["cem_gris_425",1]:sec==="crew"?["mo_ayudante",1]:["eq_mezcladora",0.1];
 it.apu[sec].push(def); toggleApuRefresh(id); markDirty(); }
function toggleApuRefresh(id){ $("apu_"+id).hidden=true; toggleApu(id); }

const compute=debounce(async function(){
 try{ C=await api("/api/compute","POST",{project:P}); renderComputed(); }
 catch(e){ $("warns").innerHTML="<p><b>Error de cómputo:</b> "+esc(e.message)+"</p>"; }
},150);

function renderComputed(){
 if(!C) return;
 $("param_lbl").textContent=" · Prestaciones ×"+C.prest.toFixed(2)+" · Herramientas "+C.herp+"% MO";
 for(const c of P.chapters){
  const ct=C.chapters.find(x=>x.id===c.id);
  const el=$("cht_"+c.id); if(el&&ct) el.textContent=" — "+money(ct.total);
  for(const it of c.items){
   const r=C.items[it.id]; if(!r)continue;
   const pu=$("pu_"+it.id), tt=$("tot_"+it.id);
   if(pu) pu.textContent=money(r.pu);
   if(tt) tt.innerHTML="<b>"+money(r.tot)+"</b>";
  }
 }
 const a=C.agg;
 let h='<table border="1" cellpadding="4">';
 h+=`<tr><td>Materiales</td><td align=right>${money(a.mat)}</td></tr>`;
 h+=`<tr><td>Mano de obra (c/ prestaciones)</td><td align=right>${money(a.mo)}</td></tr>`;
 h+=`<tr><td>Equipo</td><td align=right>${money(a.eq)}</td></tr>`;
 h+=`<tr><td>Herramientas</td><td align=right>${money(a.her)}</td></tr>`;
 h+=`<tr><td><b>Costo directo</b></td><td align=right><b>${money(a.cd)}</b></td></tr>`;
 h+=`<tr><td>AIU (${C.aiu_pct.toFixed(1)}%)</td><td align=right>${money(a.aiu)}</td></tr>`;
 h+=`<tr><td><b>Subtotal</b></td><td align=right><b>${money(a.sub)}</b></td></tr>`;
 if(C.isv>0) h+=`<tr><td>ISV (${SET.isv_tasa}%)</td><td align=right>${money(C.isv)}</td></tr>`;
 h+=`<tr><td><b>TOTAL</b></td><td align=right><b>${money(C.grand)}</b></td></tr>`;
 if(C.per_m2) h+=`<tr><td>Costo por m²</td><td align=right>${money(C.per_m2)}</td></tr>`;
 h+="</table>";
 $("totbox").innerHTML=h;
 $("warns").innerHTML=C.warns.length?("<p><b>Avisos:</b></p><ul>"+C.warns.map(w=>"<li>"+esc(w)+"</li>").join("")+"</ul>"):"";
 if(!$("tab_compras").hidden) renderCompras();
}

/* ---------- Precios y red ---------- */
function renderPrices(){
 $("fx_info").innerHTML="USD/HNL: <b>"+SET.fx.valor+"</b> ("+esc(SET.fx.fuente)+", "+esc(SET.fx.fecha)+") · "+
  "Inflación HN: <b>"+SET.infl.valor+"%</b> ("+esc(SET.infl.fuente)+(SET.infl.anio?", "+SET.infl.anio:"")+")";
 $("fx_manual").value=SET.fx.valor; $("infl_manual").value=SET.infl.valor;
 $("ajustar_infl").checked=!!SET.ajustar_inflacion;
 const f=normJs($("pfilter").value||"");
 let h="<tr><th></th><th>Insumo</th><th>Categoría</th><th>Un</th><th>Base</th><th>Efectivo</th><th>Fuente</th><th>Fecha</th><th>Acciones</th></tr>";
 for(const c of CAT){
  if(f && !normJs(c.nombre+" "+c.cat+" "+c.aliases).includes(f)) continue;
  h+=`<tr><td><input type="checkbox" class="psel" value="${c.id}"></td>
   <td>${esc(c.nombre)}</td><td>${esc(c.cat)}</td><td>${esc(c.unidad)}</td>
   <td align=right>${money(c.base)}</td>
   <td align=right><b>${money(c.efec)}</b>${c.aj?" <small>(ajustado IPC)</small>":""}</td>
   <td><small>${esc(c.fuente)}${c.url?' · <a href="'+esc(safeUrl(c.url))+'" target="_blank" rel="noopener">enlace</a>':""}</small></td>
   <td><small>${esc(c.fecha)}</small></td>
   <td><button onclick="startPrices(['${c.id}'])">Red</button>
    <button onclick="editPrice('${c.id}')">Editar</button>
    <button onclick="setSource('${c.id}')">Fuente</button>
    <button onclick="showHist('${c.id}')">Historial</button></td></tr>`;
 }
 $("ptable").innerHTML=h;
}
function selectedIds(){ return Array.from(document.querySelectorAll(".psel:checked")).map(x=>x.value); }
function busy(){ return !!JOBTIMER; }
async function startPrices(ids){
 if(busy()){ alert("Hay un sondeo en curso. Espere a que termine o cancélelo."); return; }
 if(!ids.length){ alert("Seleccione al menos un insumo (casillas) o use «Buscar TODO»."); return; }
 CANDSIG=""; LASTCANDS={};
 $("cands").innerHTML="<p>Sondeando… los candidatos aparecerán aquí con su evidencia.</p>";
 const j=await api("/api/net/prices","POST",{ids});
 JOBID=j.id; pollJob();
}
async function refreshFx(){ if(busy()){alert("Hay un sondeo en curso.");return;} const j=await api("/api/net/fx","POST",{}); JOBID=j.id; pollJob(); }
async function refreshInfl(){ if(busy()){alert("Hay un sondeo en curso.");return;} const j=await api("/api/net/infl","POST",{}); JOBID=j.id; pollJob(); }
async function cancelJob(){ if(JOBID) await api("/api/net/cancel","POST",{id:JOBID}); }
function pollJob(){
 if(JOBTIMER) clearInterval(JOBTIMER);
 JOBTIMER=setInterval(async ()=>{
  if(!JOBID) return;
  let j; try{ j=await api("/api/net/job?id="+JOBID); }catch(e){ return; }
  $("job_lbl").textContent=" "+j.kind+": "+j.done+"/"+j.total+" ("+j.status+")";
  $("netlog").textContent=(j.log||[]).join("\n");
  $("netlog").scrollTop=$("netlog").scrollHeight;
  if(j.kind==="precios" && j.results){
   const sig=j.done+"|"+Object.values(j.results).reduce((a,v)=>a+v.length,0);
   if(sig!==CANDSIG){ CANDSIG=sig; renderCands(j.results); }
  }
  if(j.status!=="corriendo"){
   clearInterval(JOBTIMER); JOBTIMER=null;
   if(j.kind==="fx"&&j.results&&j.results.fx){ SET.fx=j.results.fx; FXV=SET.fx.valor;
    $("fx_lbl").textContent=" TC: "+FXV.toFixed(4)+" L/USD ("+SET.fx.fuente+")"; renderPrices(); renderComputed(); }
   if(j.kind==="infl"&&j.results&&j.results.infl){ SET.infl=j.results.infl; await reloadCatalog(); renderPrices(); compute(); }
   if(j.kind==="precios"){ await reloadCatalog(); renderPrices(); compute(); }
  }
 },1000);
}
async function reloadCatalog(){
 const d=await (await fetch("/api/bootstrap")).json();
 SET=d.settings; CAT=d.catalog; CATID={}; CAT.forEach(c=>CATID[c.id]=c);
 FXV=SET.fx.valor; MON=SET.moneda||MON; $("mon_sel").value=MON;
 $("fx_lbl").textContent=" TC: "+FXV.toFixed(4)+" L/USD ("+SET.fx.fuente+")";
 fillAddSel();
}
function renderCands(results){
 LASTCANDS=results;
 let h="";
 for(const iid of Object.keys(results)){
  const c=CATID[iid]; const cs=results[iid];
  h+="<h4>"+esc(c?c.nombre:iid)+" <small>(efectivo actual: "+money(c?c.efec:0)+")</small></h4>";
  if(!cs.length){ h+="<p>Sin candidatos. Fije una URL de proveedor con «Fuente» o edite manualmente.</p>"; continue; }
  h+='<table border="1" cellpadding="3"><tr><th>Precio</th><th>Moneda orig.</th><th>Confianza</th><th>Rango</th><th>Evidencia</th><th>Fuente</th><th></th></tr>';
  cs.forEach((cd,i)=>{
   h+=`<tr><td align=right><b>${money(cd.precio)}</b></td><td>${esc(cd.moneda)}</td>
    <td>${cd.score}</td><td>${cd.rango?"ok":"⚠ fuera de rango"}</td>
    <td><small>${esc(cd.contexto)}</small></td>
    <td><a href="${esc(safeUrl(cd.url))}" target="_blank" rel="noopener">${esc(hostOf(cd.url))}</a></td>
    <td><button onclick="applyCand('${iid}',${i})">Aplicar</button></td></tr>`;
  });
  h+="</table>";
 }
 $("cands").innerHTML=h||"<p>Sin resultados.</p>";
}
function hostOf(u){ try{return new URL(u).hostname;}catch(e){return u;} }
async function applyCand(iid,i){
 const cd=(LASTCANDS[iid]||[])[i]; if(!cd) return;
 await api("/api/net/apply","POST",{insumo:iid,precio:cd.precio,
  fuente:"Red: "+hostOf(cd.url),url:cd.url,evidencia:cd.contexto});
 await reloadCatalog(); renderPrices(); compute();
 alert("Precio aplicado a "+(CATID[iid]?CATID[iid].nombre:iid));
}
async function editPrice(id){
 const c=CATID[id]; if(!c) return;
 const v=prompt("Nuevo precio en Lempiras para:\n"+c.nombre+" ("+c.unidad+")",c.efec);
 if(v===null) return;
 const n=parseMoneyJs(v);
 if(!(n>0)){ alert("Valor inválido"); return; }
 await api("/api/net/apply","POST",{insumo:id,precio:n,fuente:"Manual"});
 await reloadCatalog(); renderPrices(); renderSettings(); compute();
}
async function applyMo(id){
 const el=$("mo_"+id); if(!el) return;
 const n=parseMoneyJs(el.value);
 if(!(n>0)){ alert("Valor inválido"); return; }
 await api("/api/net/apply","POST",{insumo:id,precio:n,fuente:"Manual (Ajustes)"});
 await reloadCatalog(); renderPrices(); renderSettings(); compute();
}
async function setSource(id){
 const c=CATID[id]; if(!c) return;
 const u=prompt("URL de página del proveedor para sondeo directo de:\n"+c.nombre,c.url||"https://");
 if(u===null) return;
 await api("/api/net/source","POST",{insumo:id,url:u.trim()});
 await reloadCatalog(); renderPrices();
}
async function showHist(id){
 const hs=await api("/api/net/history?id="+id);
 $("cands").innerHTML="<h4>Historial — "+esc(CATID[id]?CATID[id].nombre:id)+"</h4>"+
  (hs.length?("<table border=1 cellpadding=3><tr><th>Fecha</th><th>Precio</th><th>Fuente</th></tr>"+
   hs.map(x=>`<tr><td>${esc(x.fecha)}</td><td align=right>${money(x.precio)}</td><td>${esc(x.fuente)}</td></tr>`).join("")+"</table>")
   :"<p>Sin registros.</p>");
}
async function setFxManual(){
 const v=parseFloat($("fx_manual").value); if(!(v>0))return;
 SET.fx={valor:v,fecha:new Date().toISOString().slice(0,10),fuente:"Manual"};
 FXV=v; await api("/api/settings","POST",{settings:{fx:SET.fx}});
 $("fx_lbl").textContent=" TC: "+FXV.toFixed(4)+" L/USD (Manual)"; renderPrices(); renderComputed();
}
async function setInflManual(){
 const v=parseFloat($("infl_manual").value); if(isNaN(v))return;
 SET.infl={valor:v,anio:SET.infl.anio||new Date().getFullYear(),fuente:"Manual"};
 await api("/api/settings","POST",{settings:{infl:SET.infl}});
 await reloadCatalog(); renderPrices(); compute();
}
async function saveSettings(){ try{ await api("/api/settings","POST",{settings:SET}); }catch(e){} }

/* ---------- Calculadoras ---------- */
function fillCalcOps(){ $("calc_op").innerHTML=CALCOPS.map(o=>`<option value="${o.op}">${esc(o.nombre)}</option>`).join(""); calcForm(); }
function paramForm(ops,op,prefix){
 const o=ops.find(x=>x.op===op); if(!o) return "";
 return o.params.map(p=>{
  if(p.t==="sel") return esc(p.l)+' <select id="'+prefix+p.k+'">'+p.opts.map(x=>`<option ${x===p.d?"selected":""}>${esc(x)}</option>`).join("")+"</select> ";
  return esc(p.l)+' <input id="'+prefix+p.k+'" type="number" step="0.01" value="'+p.d+'" size="7"> ';
 }).join(" · ");
}
function readParams(ops,op,prefix){
 const o=ops.find(x=>x.op===op); const out={};
 if(o) o.params.forEach(p=>{ const el=$(prefix+p.k); if(el) out[p.k]=el.value; });
 return out;
}
function calcForm(){ $("calc_form").innerHTML=paramForm(CALCOPS,$("calc_op").value,"cp_"); $("calc_out").innerHTML=""; }
async function runCalc(){
 const op=$("calc_op").value;
 try{ CALCPRE=await api("/api/calc/run","POST",{op,params:readParams(CALCOPS,op,"cp_")}); }
 catch(e){ alert("Error de cálculo: "+e.message); return; }
 let h="<table border=1 cellpadding=4><tr><th>Concepto</th><th>Resultado</th></tr>";
 CALCPRE.rows.forEach(r=>h+=`<tr><td>${esc(r[0])}</td><td><b>${esc(r[1])}</b></td></tr>`);
 h+="</table>";
 if(CALCPRE.items.length){
  h+="<p>Ítems listos para el presupuesto:</p><ul>"+
   CALCPRE.items.map(i=>`<li>${esc(i.desc)} — ${i.cantidad} ${esc(i.unidad)}</li>`).join("")+"</ul>";
  h+='<p>Capítulo destino: <select id="calc_ch">'+P.chapters.map(c=>`<option value="${c.id}">${esc(c.nombre)}</option>`).join("")+
   '</select> <button onclick="addCalcItems()">Agregar al presupuesto</button></p>';
 }
 $("calc_out").innerHTML=h;
}
function addCalcItems(){
 if(!CALCPRE||!CALCPRE.items.length) return;
 ensureChapter();
 const sel=$("calc_ch"); const chid=(sel&&sel.value)||P.chapters[0].id;
 pushUndo();
 P.chapters.find(c=>c.id===chid).items.push(...CALCPRE.items);
 renderItems(); markDirty(); setTab("presup");
}

/* ---------- Generadores ---------- */
function fillGenOps(){ $("gen_op").innerHTML=GENOPS.map(o=>`<option value="${o.op}">${esc(o.nombre)}</option>`).join(""); genForm(); }
function genForm(){ $("gen_form").innerHTML=paramForm(GENOPS,$("gen_op").value,"gp_"); $("gen_out").innerHTML=""; }
async function runGen(){
 const op=$("gen_op").value;
 try{ GENPRE=await api("/api/gen/run","POST",{op,params:readParams(GENOPS,op,"gp_")}); }
 catch(e){ alert("Error al generar: "+e.message); return; }
 let n=0; GENPRE.chapters.forEach(c=>n+=c.items.length);
 let h="<p><b>"+esc(GENPRE.resumen)+"</b> — "+GENPRE.chapters.length+" capítulos, "+n+" ítems.</p><ul>";
 GENPRE.chapters.forEach(c=>{ h+="<li>"+esc(c.nombre)+" ("+c.items.length+" ítems)</li>"; });
 h+="</ul><p><button onclick=\"applyGen('add')\">Añadir al proyecto actual</button> "+
    "<button onclick=\"applyGen('replace')\">Reemplazar todo el proyecto</button></p>";
 $("gen_out").innerHTML=h;
}
function applyGen(mode){
 if(!GENPRE) return;
 pushUndo();
 if(mode==="replace"){ P.chapters=GENPRE.chapters;
  const gp=readParams(GENOPS,$("gen_op").value,"gp_");
  if(gp.ancho&&gp.largo) P.area=parseFloat(gp.ancho)*parseFloat(gp.largo);
  else if(gp.area) P.area=parseFloat(gp.area);
 } else P.chapters.push(...GENPRE.chapters);
 ensureChapter(); fillChSel(); renderItems(); markDirty(); setTab("presup");
}

/* ---------- Compras / reportes ---------- */
function renderCompras(){
 if(!C){ $("compras_box").innerHTML="<p>Calcule primero el presupuesto.</p>"; return; }
 let h='<table border="1" cellpadding="4"><tr><th>Insumo</th><th>Cant. técnica</th><th>Comprar</th><th>Presentación</th><th>P. unit</th><th>Importe</th></tr>';
 let tot=0;
 C.compras.forEach(r=>{ tot+=r.importe;
  h+=`<tr><td>${esc(r.nombre)}</td><td align=right>${r.cant} ${esc(r.unidad)}</td>
   <td align=right><b>${r.qc}</b></td><td>${esc(r.compra)}</td>
   <td align=right>${money(r.precio)}</td><td align=right>${money(r.importe)}</td></tr>`; });
 h+=`<tr><td colspan=5><b>Total materiales (compra redondeada)</b></td><td align=right><b>${money(tot)}</b></td></tr></table>`;
 $("compras_box").innerHTML=h;
}
function renderRepSummary(){
 if(!C) return;
 let h="<h3>Capítulos</h3><table border=1 cellpadding=4><tr><th>Capítulo</th><th>Total</th><th>%</th></tr>";
 C.chapters.forEach(c=>{ h+=`<tr><td>${esc(c.nombre)}</td><td align=right>${money(c.total)}</td><td align=right>${(c.total/(C.grand||1)*100).toFixed(1)}%</td></tr>`; });
 h+="</table><h3>Insumos críticos (80% del costo)</h3><ol>"+
  C.pareto.map(r=>`<li>${esc(r.nombre)} — ${money(r.importe)}</li>`).join("")+"</ol>";
 $("rep_summary").innerHTML=h;
}
async function dl(kind){ await saveProject(true); window.location="/download?kind="+kind+"&id="+P.id; }
async function openReport(){
 const w=window.open("","_blank");
 await saveProject(true);
 const u="/report?id="+P.id;
 if(w){ try{w.opener=null;}catch(e){} w.location=u; } else window.location=u;
}
async function importCsv(){
 const f=$("imp_file").files[0]; if(!f){alert("Seleccione un archivo CSV.");return;}
 const txt=await f.text();
 let r; try{ r=await api("/api/import","POST",{csv:txt}); }catch(e){ alert("Error al importar: "+e.message); return; }
 if(!r.n){alert("No se reconocieron filas.");return;}
 pushUndo();
 P.chapters.push({id:"c"+Date.now(),nombre:"Importado CSV",items:r.items});
 fillChSel(); renderItems(); markDirty(); alert(r.n+" ítems importados.");
}

/* ---------- Ajustes ---------- */
function renderSettings(){
 $("s_ciudad").value=SET.ciudad; $("s_prest").value=SET.prestaciones;
 $("s_herr").value=SET.herramientas; $("s_desp").value=SET.desp_default;
 $("s_isvt").value=SET.isv_tasa; $("s_auto").checked=!!SET.auto_aplicar;
 $("s_doms").value=(SET.dominios||[]).join("\n");
 let h="<tr><th>Recurso</th><th>Precio (L)</th><th></th></tr>";
 CAT.filter(c=>c.cat==="Mano de obra"||c.cat==="Equipo y transporte").forEach(c=>{
  h+=`<tr><td>${esc(c.nombre)} (${esc(c.unidad)})</td>
   <td><input type="number" step="1" id="mo_${c.id}" value="${c.efec}" size="8"></td>
   <td><button onclick="applyMo('${c.id}')">Aplicar</button></td></tr>`;
 });
 $("mo_table").innerHTML=h;
}
async function saveSettingsFromForm(){
 const s={ciudad:$("s_ciudad").value,
  prestaciones:parseFloat($("s_prest").value)||1.5,
  herramientas:parseFloat($("s_herr").value)||0,
  desp_default:parseFloat($("s_desp").value)||0,
  isv_tasa:parseFloat($("s_isvt").value)||15,
  auto_aplicar:$("s_auto").checked,
  dominios:$("s_doms").value.split("\n").map(x=>x.trim()).filter(Boolean)};
 const r=await api("/api/settings","POST",{settings:s});
 SET=r.settings; alert("Ajustes guardados."); compute(); renderPrices();
}
async function backup(){
 const r=await api("/api/backup");
 $("bk_lbl").innerHTML=' <a href="/download?kind=backup">'+esc(r.file)+"</a> (descargar)";
}
async function restore(){
 const f=$("rs_file").files[0]; if(!f){alert("Seleccione el .zip de respaldo.");return;}
 if(!confirm("Esto reemplaza ajustes, precios y proyectos. ¿Continuar?"))return;
 const buf=await f.arrayBuffer();
 const r=await fetch("/api/restore",{method:"POST",headers:{"Content-Type":"application/octet-stream"},body:buf});
 if(r.ok){ alert("Restaurado. La página se recargará."); location.reload(); }
 else alert("Error al restaurar.");
}
async function shutdownApp(){
 if(!confirm("¿Cerrar el servidor y salir? Guarde antes."))return;
 await saveProject(false);
 try{ await api("/api/shutdown","POST",{}); }catch(e){}
 document.body.innerHTML="<h1>Aplicación cerrada.</h1><p>Puede cerrar esta pestaña.</p>";
}

boot().catch(e=>{ document.body.insertAdjacentHTML("afterbegin","<p><b>Error de inicio:</b> "+esc(e.message)+"</p>"); });
</script>
</body>
</html>
'''

# ----------------------------------------------------------------------
# Ventana propia (modo aplicación Edge/Chrome) / nativa opcional
# ----------------------------------------------------------------------
def find_app_browser():
    """Localiza Edge/Chrome/Brave/Vivaldi/Chromium para abrir ventana propia."""
    if os.name != "nt":
        for name in ("microsoft-edge","msedge","google-chrome","google-chrome-stable",
                     "chrome","chromium","chromium-browser","brave-browser","vivaldi"):
            p = shutil.which(name)
            if p: return p
        return None
    pf   = os.environ.get("ProgramFiles", r"C:\Program Files")
    pf86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
    la   = os.environ.get("LOCALAPPDATA", "")
    paths = [
      os.path.join(pf86,"Microsoft","Edge","Application","msedge.exe"),
      os.path.join(pf,  "Microsoft","Edge","Application","msedge.exe"),
      os.path.join(pf,  "Google","Chrome","Application","chrome.exe"),
      os.path.join(pf86,"Google","Chrome","Application","chrome.exe"),
      os.path.join(la,  "Google","Chrome","Application","chrome.exe"),
      os.path.join(la,  "BraveSoftware","Brave-Browser","Application","brave.exe"),
      os.path.join(pf,  "BraveSoftware","Brave-Browser","Application","brave.exe"),
      os.path.join(la,  "Vivaldi","Application","vivaldi.exe"),
      os.path.join(pf,  "Chromium","Application","chrome.exe"),
    ]
    for p in paths:
        if p and os.path.isfile(p): return p
    if winreg:
        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            for exe in ("msedge.exe","chrome.exe"):
                try:
                    k = winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\\"+exe)
                    v,_ = winreg.QueryValueEx(k,""); winreg.CloseKey(k)
                    if v and os.path.isfile(v): return v
                except Exception:
                    pass
    for name in ("msedge","chrome"):
        p = shutil.which(name)
        if p: return p
    return None

def launch_app_window(url):
    """Ventana independiente sin pestañas ni barra de direcciones (modo app)."""
    exe = find_app_browser()
    if not exe: return None
    profile = os.path.join(DATA_DIR, "ventana_perfil")
    try: os.makedirs(profile, exist_ok=True)
    except Exception: pass
    args = [exe,
            "--app="+url,
            "--user-data-dir="+profile,
            "--window-size=1480,940",
            "--no-first-run","--no-default-browser-check",
            "--disable-session-crashed-bubble","--disable-infobars",
            "--noerrdialogs","--disable-features=Translate"]
    try:
        proc = subprocess.Popen(args, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                creationflags=getattr(subprocess,"CREATE_NO_WINDOW",0))
        cprint("Ventana propia:", os.path.basename(exe), "(modo aplicación)")
        return proc
    except Exception as ex:
        cprint("No se pudo abrir ventana propia:", ex)
        return None

def run_native_window(url):
    """Ventana nativa real si pywebview está instalado. Bloquea hasta cerrarla."""
    try:
        import webview
    except Exception:
        return False
    try:
        win = webview.create_window(APP_NAME, url, width=1480, height=940, min_size=(980,640))
        NATIVE_WIN.append(win)
        try: win.events.closed += lambda: SHUTDOWN_EVENT.set()
        except Exception: pass
        cprint("Ventana nativa (pywebview).")
        webview.start()
        return True
    except Exception as ex:
        cprint("Ventana nativa no disponible:", ex)
        return False

# ----------------------------------------------------------------------
# Arranque
# ----------------------------------------------------------------------
def find_port(preferred):
    for p in range(preferred, preferred+25):
        try:
            s=socket.socket(); s.bind(("127.0.0.1",p)); s.close(); return p
        except OSError: continue
    return preferred

def existing_instance(port):
    try:
        req=urllib.request.Request(f"http://127.0.0.1:{port}/api/ping")
        with urllib.request.urlopen(req,timeout=1.2) as r:
            d=json.loads(r.read().decode())
            return d.get("app")==APP_ID
    except Exception:
        return False

def main():
    global DATA_DIR, LOG
    ap=argparse.ArgumentParser(description=f"{APP_NAME} v{VERSION}")
    ap.add_argument("--port",type=int,default=8765)
    ap.add_argument("--tab",action="store_true",help="Abrir en pestaña del navegador en vez de ventana propia")
    ap.add_argument("--native",action="store_true",help="Preferir ventana nativa (requiere pywebview)")
    ap.add_argument("--no-window","--no-browser",dest="no_window",action="store_true",
                    help="Solo servidor, sin abrir ventana ni navegador")
    ap.add_argument("--data-dir",default=None)
    ap.add_argument("--version",action="store_true")
    args=ap.parse_args()
    if args.version:
        cprint(f"{APP_NAME} {VERSION}"); return

    DATA_DIR=resolve_data_dir(args.data_dir)
    try:
        LOG=logging.getLogger("qto")
        LOG.setLevel(logging.INFO)
        fh=logging.FileHandler(os.path.join(DATA_DIR,"qto.log"),encoding="utf-8")
        fh.setFormatter(logging.Formatter("%(asctime)s %(message)s"))
        LOG.addHandler(fh)
    except Exception: LOG=None

    load_state()

    if existing_instance(args.port):
        url=f"http://127.0.0.1:{args.port}/"
        cprint("Ya hay una instancia abierta:",url)
        if not args.no_window:
            if args.tab:
                webbrowser.open(url)
            else:
                if not launch_app_window(url): webbrowser.open(url)
        return

    port=find_port(args.port)
    url=f"http://127.0.0.1:{port}/"
    httpd=ThreadingHTTPServer(("127.0.0.1",port),Handler)
    httpd.daemon_threads=True
    threading.Thread(target=httpd.serve_forever,kwargs={"poll_interval":0.3},daemon=True).start()

    cprint("="*56)
    cprint(f"  {APP_NAME} v{VERSION}")
    cprint(f"  Interfaz: {url}")
    cprint(f"  Datos:    {DATA_DIR}")
    cprint("  Cierre con la X de la ventana, Ctrl+C o «Cerrar aplicación».")
    cprint("="*56)

    def watch():
        SHUTDOWN_EVENT.wait()
        try: httpd.shutdown()
        except Exception: pass
        for w in NATIVE_WIN:
            try: w.destroy()
            except Exception: pass
    threading.Thread(target=watch,daemon=True).start()

    proc=None
    try:
        if args.no_window:
            SHUTDOWN_EVENT.wait()
        elif args.tab:
            webbrowser.open(url)
            SHUTDOWN_EVENT.wait()
        else:
            opened=False
            if args.native:
                opened=run_native_window(url)      # bloquea hasta cerrar la ventana
                if opened: SHUTDOWN_EVENT.set()
            if not opened:
                proc=launch_app_window(url)
                if proc:
                    threading.Thread(target=lambda:(proc.wait(),SHUTDOWN_EVENT.set()),daemon=True).start()
                    SHUTDOWN_EVENT.wait()
                else:
                    if run_native_window(url):
                        SHUTDOWN_EVENT.set()
                    else:
                        cprint("Sin navegador de aplicación disponible; abriendo pestaña.")
                        webbrowser.open(url)
                        SHUTDOWN_EVENT.wait()
    except KeyboardInterrupt:
        SHUTDOWN_EVENT.set()
    finally:
        try: httpd.shutdown()
        except Exception: pass
        try: httpd.server_close()
        except Exception: pass
        if proc and proc.poll() is None:
            try: proc.terminate()
            except Exception: pass
        persist_settings(); persist_prices()
        cprint("Sesión finalizada.")

if __name__=="__main__":
    main()
