# -*- coding: utf-8 -*-
"""
QTO HONDURAS — Cuantificación de obra, APU y presupuesto (HNL/USD)
==================================================================
Aplicación de escritorio nativa (Tkinter). Ventana propia, sin
navegador y SIN dependencias externas: solo la biblioteca estándar.

COMPILAR A .EXE (Windows):
    pip install pyinstaller
    pyinstaller --onefile --noconsole --name QTO-Honduras qto_honduras.py
    (Tkinter se incluye automáticamente; no hace falta nada más.)

EJECUTAR:
    python qto_honduras.py
    Flags: --data-dir RUTA  --version

DATOS (portable): carpeta "QTO_datos" junto al .exe / script.
Si no es escribible, usa %APPDATA%\\QTO_Honduras.
Compatible con los proyectos/precios de las versiones anteriores.

RED: sondeo de precios en fuentes públicas, tipo de cambio USD/HNL
en línea (2 APIs) e inflación Honduras (Banco Mundial). Todo con
caché, tiempos límite y evidencia visible; nada se aplica sin
confirmar (salvo aplicación automática en Ajustes).

Precios base referenciales (dic-2026), editables. Verifique siempre
con cotización formal del proveedor.
"""

import os, sys, io, re, csv, json, math, time, uuid, gzip, zlib, ssl, socket
import zipfile, logging, argparse, threading, webbrowser, traceback, shutil, queue
import urllib.request, urllib.parse, urllib.error
from datetime import datetime, date
from html.parser import HTMLParser

import tkinter as tk
from tkinter import ttk, simpledialog, messagebox, filedialog

APP_ID    = "QTO-HN"
APP_NAME  = "QTO Honduras"
VERSION   = "2.0.0"
BASE_DATE = date(2026, 12, 1)
UA        = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) QTO-Honduras/2.0"
SSL_CTX   = ssl.create_default_context()
NOW_ISO   = lambda: datetime.now().strftime("%Y-%m-%d %H:%M")
TODAY     = lambda: date.today().isoformat()
uid       = lambda: uuid.uuid4().hex[:10]

# ----------------------------------------------------------------------
# Utilidades / persistencia
# ----------------------------------------------------------------------
def base_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

def resolve_data_dir(cli=None):
    d = os.path.abspath(cli) if cli else os.path.join(base_dir(), "QTO_datos")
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
    os.makedirs(os.path.join(d, "reports"), exist_ok=True)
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
    t = threading.Thread(target=fn, args=a, daemon=True); t.start(); return t

DEFAULT_SETTINGS = {
    "ciudad": "Tegucigalpa",
    "moneda": "HNL",
    "fx":   {"valor": 26.30, "fecha": "2026-12-01", "fuente": "Referencial editable"},
    "infl": {"valor": 4.5, "anio": 2025, "fuente": "Referencial editable"},
    "ajustar_inflacion": True,
    "aiu": {"a": 12.0, "i": 3.0, "u": 5.0},
    "isv_modo": "incluido",
    "isv_tasa": 15.0,
    "prestaciones": 1.50,
    "herramientas": 5.0,
    "desp_default": 5.0,
    "auto_aplicar": False,
    "dominios": ["larach.com", "honduras.argos.co"],
    "last_project": None,
}

# ----------------------------------------------------------------------
# Unidades (Honduras)
# ----------------------------------------------------------------------
VARA = 0.8359; LB = 0.45359237; QQ = 100*LB; PIE = 0.3048; GAL = 3.785411784
UNITS = {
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
 I("cem_gris_425","Cemento gris 42.5 kg","Cementos y agregados","saco",228,"saco 42.5 kg",1,"cemento gris bolsa saco 42.5 argos bijao cenosa"),
 I("cal","Cal hidratada 25 kg","Cementos y agregados","saco",92,"saco 25 kg",1,"cal hidratada"),
 I("arena","Arena de río","Cementos y agregados","m³",500,"m³ (cuartos de m³)",0.25,"arena fina arena amarilla arena rio metro cubico"),
 I("grava_34","Grava 3/4\"","Cementos y agregados","m³",620,"m³ (cuartos de m³)",0.25,"grava tres cuartos piedrin 3/4"),
 I("piedrin_12","Piedrín 1/2\"","Cementos y agregados","m³",600,"m³ (cuartos de m³)",0.25,"piedrin media pulgada"),
 I("rafaga","Ráfaga (mezcla arena-grava)","Cementos y agregados","m³",450,"m³",0.25,"rafaga material selecto base"),
 I("agua","Agua (cisterna)","Cementos y agregados","m³",60,"m³",0.5,"agua cisterna pipa"),
 I("viaje_acarreo","Acarreo de material (viaje 6 m³)","Equipo y transporte","viaje",1500,"viaje 6 m³",1,"flete acarreo volteo camion"),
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
 I("madera_pino","Madera de pino (pie tablar)","Madera","pt",24,"pie tablar",1,"pino costanera regla tabla madera pie tablar pt"),
 I("plycem_6mm","Placa fibrocemento Plycem 6 mm (1.22x2.44)","Madera","hoja",560,"hoja 1.22x2.44 m",1,"plycem fibrocemento cielo tabla yeso"),
 I("bloque15","Bloque de concreto 15x20x40 (6\")","Bloques y prefabricados","u",26,"u",1,"bloque seis pulgadas 15 muro"),
 I("bloque10","Bloque de concreto 10x20x40 (4\")","Bloques y prefabricados","u",21,"u",1,"bloque cuatro pulgadas 10 tabique"),
 I("vigueta","Vigueta pretensada","Bloques y prefabricados","m",98,"m",0.5,"vigueta losa pretensada"),
 I("bovedilla","Bovedilla de concreto","Bloques y prefabricados","u",36,"u",1,"bovedilla bloque losa"),
 I("adoquin","Adoquín de concreto 6 cm","Bloques y prefabricados","m²",285,"m²",0.5,"adoquin empedrado"),
 I("poste_concreto","Poste de concreto 2.4 m","Bloques y prefabricados","u",285,"u",1,"poste cerca concreto"),
 I("lamina_g26_8","Lámina galvanizada cal.26 — 8 pies","Cubiertas","pieza",235,"pieza 0.85x2.44 m",1,"lamina zinc galvanizada calibre 26 ocho pies"),
 I("lamina_g26_12","Lámina galvanizada cal.26 — 12 pies","Cubiertas","pieza",352,"pieza 0.85x3.66 m",1,"lamina zinc galvanizada calibre 26 doce pies"),
 I("lamina_az26_12","Lámina aluzinc cal.26 — 12 pies","Cubiertas","pieza",410,"pieza 0.85x3.66 m",1,"aluzinc lamina techo"),
 I("lamina_pvc","Lámina translúcida PVC — 8 pies","Cubiertas","pieza",320,"pieza",1,"lamina plastica transparente tragaluces"),
 I("cumalate","Cumalate galvanizado 3 m","Cubiertas","pieza",280,"pieza 3 m",1,"cumalate caballete"),
 I("impermeab","Impermeabilizante acrílico","Cubiertas","gal",450,"galón",1,"impermeabilizante sellador techo"),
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
 I("mo_ayudante","Ayudante de construcción","Mano de obra","jornal",330,"jornal",0.5,"peon ayudante"),
 I("mo_albanil","Albañil","Mano de obra","jornal",460,"jornal",0.5,"albanil oficial"),
 I("mo_maestro","Maestro de obra","Mano de obra","jornal",620,"jornal",0.5,"maestro jefe cuadrilla"),
 I("mo_fierrero","Fierrero","Mano de obra","jornal",500,"jornal",0.5,"fierrero armador"),
 I("mo_carpintero","Carpintero","Mano de obra","jornal",500,"jornal",0.5,"carpintero"),
 I("mo_electricista","Electricista","Mano de obra","jornal",540,"jornal",0.5,"electricista"),
 I("mo_plomero","Plomero","Mano de obra","jornal",520,"jornal",0.5,"plomero fontanero"),
 I("mo_pintor","Pintor","Mano de obra","jornal",430,"jornal",0.5,"pintor"),
 I("eq_mezcladora","Mezcladora de concreto (alquiler)","Equipo y transporte","día",450,"día",0.5,"mezcladora trompo"),
 I("eq_vibrador","Vibrador de concreto (alquiler)","Equipo y transporte","día",400,"día",0.5,"vibrador"),
 I("eq_compactadora","Compactadora tipo sapo (alquiler)","Equipo y transporte","día",650,"día",0.5,"compactadora bailarina sapo"),
 I("eq_andamio","Andamio (cuerpo, alquiler)","Equipo y transporte","día",120,"día",0.5,"andamio"),
 I("eq_retro","Retroexcavadora","Equipo y transporte","hora",1500,"hora",1,"retroexcavadora maquina"),
]
CAT_BY_ID = {c["id"]: c for c in CATALOG}

# ----------------------------------------------------------------------
# Recetas APU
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
# Estado
# ----------------------------------------------------------------------
SETTINGS = {}; OVERRIDES = {}; HISTORY = []; JOBS = {}
NET_LOCK = threading.Lock(); HOST_LAST = {}

def paths():
    return {"settings": os.path.join(DATA_DIR,"settings.json"),
            "overrides": os.path.join(DATA_DIR,"price_overrides.json"),
            "history": os.path.join(DATA_DIR,"price_history.json"),
            "projects": os.path.join(DATA_DIR,"projects")}

def load_state():
    global SETTINGS, OVERRIDES, HISTORY
    p = paths()
    SETTINGS = dict(DEFAULT_SETTINGS); SETTINGS.update(load_json(p["settings"], {}))
    OVERRIDES = load_json(p["overrides"], {})
    HISTORY = load_json(p["history"], [])

def persist_settings(): save_json(paths()["settings"], SETTINGS)
def persist_prices():
    save_json(paths()["overrides"], OVERRIDES)
    save_json(paths()["history"], HISTORY[-500:])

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
            out[c["id"]] = {"p":round(c["base"]*f,2),"fuente":"Base referencial (dic-2026)",
                            "fecha":BASE_DATE.isoformat(),"url":"","aj":abs(f-1)>1e-6}
    return out

def catalog_view():
    pr = effective_prices(); rows=[]
    for c in CATALOG:
        e = pr[c["id"]]
        rows.append({**c,"efec":e["p"],"fuente":e["fuente"],"fecha":e["fecha"],
                     "url":OVERRIDES.get(c["id"],{}).get("url",c["url"]),"aj":e["aj"]})
    return rows

# ----------------------------------------------------------------------
# Red
# ----------------------------------------------------------------------
def throttle(url):
    host = urllib.parse.urlparse(url).netloc
    with NET_LOCK:
        wait = 1.2-(time.time()-HOST_LAST.get(host,0))
        if wait>0: time.sleep(wait)
        HOST_LAST[host]=time.time()

def http_get(url, timeout=9, max_bytes=600000):
    throttle(url)
    req = urllib.request.Request(url, headers={
        "User-Agent":UA,"Accept-Language":"es-HN,es;q=0.9,en;q=0.5",
        "Accept":"text/html,application/xhtml+xml,application/json;q=0.9,*/*;q=0.5",
        "Accept-Encoding":"gzip"})
    with urllib.request.urlopen(req, timeout=timeout, context=SSL_CTX) as r:
        raw = r.read(max_bytes)
        if "gzip" in (r.headers.get("Content-Encoding") or "").lower():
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
    seen={}
    for pat,cur in PRICE_RES:
        for m in re.finditer(pat, text, re.I):
            v = parse_num(m.group(1))
            if v is None: continue
            lo=max(0,m.start()-110); hi=min(len(text),m.end()+110)
            ctx = text[lo:hi].strip(); nctx = norm(ctx)
            moneda = "HNL"
            if cur=="USD": moneda="USD"; v=round(v*fx,2)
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
            seen[key]={"precio":round(v,2),"moneda":moneda,"contexto":ctx[:220],
                       "url":url,"score":score,"rango":rango}
    return sorted(seen.values(), key=lambda c:-c["score"])[:4]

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
        except Exception: continue
    return [], None

def keywords_for(c):
    base = norm(c["nombre"]+" "+c["aliases"]).split()
    stop={"de","la","el","y","c/","x","por","(por","kg)","(incl.","solo"}
    return [w.strip('()".,') for w in base if w not in stop and len(w)>2][:10]

def new_job(kind,total):
    j={"id":uid(),"kind":kind,"status":"corriendo","log":[],"results":{},
       "total":total,"done":0,"cancel":False,"started":NOW_ISO()}
    JOBS[j["id"]]=j
    for k in list(JOBS.keys())[:-25]: JOBS.pop(k,None)
    return j

def jlog(j,msg):
    j["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
    j["log"]=j["log"][-200:]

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
            kws=keywords_for(c); base=pr[iid]["p"]; cands=[]
            ovurl=OVERRIDES.get(iid,{}).get("url") or c.get("url")
            urls=[ovurl] if ovurl else []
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
            jlog(j,f"USD/HNL = {val:.4f} ({src})"); j["status"]="listo"
        else:
            j["status"]="error"; jlog(j,"Sin fuente en línea; se mantiene el valor manual.")
        j["done"]=1
    except Exception as ex:
        j["status"]="error"; jlog(j,repr(ex))

def job_infl():
    j=new_job("infl",1); spawn(_run_infl,j); return j

def _run_infl(j):
    try:
        url="https://api.worldbank.org/v2/country/HN/indicator/FP.CPI.TOTL.ZG?format=json&per_page=6"
        txt,_,_=http_get(url,timeout=10)
        d=json.loads(txt); rec=None
        for row in d[1]:
            if row.get("value") is not None: rec=row; break
        if rec:
            SETTINGS["infl"]={"valor":round(float(rec["value"]),2),"anio":int(rec["date"]),
                              "fuente":"Banco Mundial (FP.CPI.TOTL.ZG)"}
            persist_settings(); j["results"]={"infl":SETTINGS["infl"]}
            jlog(j,f"Inflación Honduras {rec['date']}: {rec['value']:.2f}%"); j["status"]="listo"
        else:
            j["status"]="error"; jlog(j,"Respuesta sin datos.")
        j["done"]=1
    except Exception as ex:
        j["status"]="error"; jlog(j,"Banco Mundial no disponible: "+type(ex).__name__)

def apply_price(iid,precio,fuente,url="",evidencia=""):
    if iid not in CAT_BY_ID: raise ValueError("insumo desconocido")
    OVERRIDES[iid]={"precio":round(float(precio),2),"fecha":TODAY(),
                    "fuente":fuente,"url":url,"evidencia":str(evidencia)[:300]}
    HISTORY.append({"insumo":iid,"precio":round(float(precio),2),"fecha":NOW_ISO(),"fuente":fuente})
    HISTORY[:] = HISTORY[-500:]
    persist_prices()

# ----------------------------------------------------------------------
# Ítems / cómputo
# ----------------------------------------------------------------------
def mk_item(kind,key,cantidad,desc=None,desp=None,unidad=None,precio=None):
    if kind=="recipe":
        if key not in RECIPES: raise ValueError("receta desconocida: "+str(key))
        r=RECIPES[key]
        apu={"mats":[list(x) for x in r["mats"]],"crew":[list(x) for x in r["crew"]],
             "rend":r["rend"],"eq":[list(x) for x in r["eq"]]}
        d=desc or r["desc"]; u=unidad or r["unidad"]
        dd=SETTINGS["desp_default"] if desp is None else desp
    elif kind=="supply":
        if key not in CAT_BY_ID: raise ValueError("insumo desconocido: "+str(key))
        c=CAT_BY_ID[key]
        apu={"mats":[[key,1.0]],"crew":[],"rend":0,"eq":[]}
        d=desc or c["nombre"]; u=unidad or c["unidad"]; dd=0 if desp is None else desp
    else:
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
                if CAT_BY_ID.get(mid,{}).get("cat","") not in ("Mano de obra","Equipo y transporte"):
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
            if it.get("override") is not None: cd=float(it["override"])
            aiu_v=cd*aiu_pct; pu=cd+aiu_v
            cant=float(it.get("cantidad",0)); tot=pu*cant
            if cant<=0: warns.append(f"Cantidad ≤ 0: «{it['desc']}»")
            items[it["id"]]={"mat":mat,"mo":mo,"eq":eq,"her":her,"cd":cd,"aiu":aiu_v,
                             "pu":pu,"tot":tot,"mdet":mdet,"ldet":ldet,"edet":edet}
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
        price=pr[mid]["p"]; step=float(c.get("step",1) or 0)
        qc=math.ceil(q/step)*step if step>0 else round(q,2)
        crows.append({"id":mid,"nombre":c["nombre"],"unidad":c["unidad"],"cant":round(q,3),
                      "compra":c["compra"],"qc":round(qc,3),"precio":price,"importe":round(qc*price,2)})
    crows.sort(key=lambda r:-r["importe"])
    pareto=[]; acc=0; tot_c=sum(r["importe"] for r in crows) or 1
    for r in crows:
        acc+=r["importe"]; pareto.append(r)
        if acc/tot_c>=0.8: break
    return {"items":items,"chapters":chapters,"agg":agg,"isv":isv,"grand":grand,
            "per_m2":per_m2,"compras":crows,"pareto":pareto,"warns":warns[:40],
            "prices":{k:v["p"] for k,v in pr.items()},
            "prest":prest,"herp":herp,"aiu_pct":aiu_pct*100}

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
        area=L*H; rid="mamp15" if pa.get("esp","15")=="15" else "mamp10"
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
        kg=n*L*BAR_KG_M[d]; barras=math.ceil(n*L/6.0)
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
        hojas=math.ceil(a/(0.78*(pies*0.3048-0.15))*1.03)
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
        n=_f(pa.get("n"),12); row("Salidas completas",f"{n:.0f} puntos")
        items.append(mk_item("recipe","elect_sal",n))
    elif op=="sanitario":
        nd=_f(pa.get("desague"),5); na=_f(pa.get("agua"),6)
        items.append(mk_item("recipe","sanit_punto",nd))
        items.append(mk_item("recipe","agua_punto",na))
        row("Descargas",f"{nd:.0f}"); row("Agua potable",f"{na:.0f}")
    elif op=="unidades":
        v=_f(pa.get("valor"),1); de=pa.get("de","vara"); a=pa.get("a","m")
        if de not in UNITS or a not in UNITS: row("Error","Unidad no reconocida.")
        else:
            cd,fd=UNITS[de]; ca,fa=UNITS[a]
            if cd!=ca: row("Error","Categorías distintas (longitud/área/volumen/masa/capacidad).")
            else: row("Resultado",f"{v} {de} = {v*fd/fa:.6f} {a}")
    return {"rows":rows,"items":items}

# ----------------------------------------------------------------------
# Generadores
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
        vz=nz*0.8*0.8*0.25; vc=per*0.20*0.25
        ncol=nz; vcol=ncol*0.15*0.15*H; vs=per*0.15*0.20
        vanos=(npu+1)*0.8*2.1 + area*0.12
        aext=max(0.0,per*H-vanos*0.7); aint=max(0.0,(A+L)*0.9*H-vanos*0.3); amu=aext+aint
        chs.append(_ch("1. Preliminares",[mk_item("recipe","limpieza",area*1.2),mk_item("recipe","trazo",area)]))
        exc=vz*1.3+per*0.3*0.4
        chs.append(_ch("2. Movimiento de tierras",[
            mk_item("recipe","exc_manual",exc), mk_item("recipe","relleno",area*0.10),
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
            chs.append(_ch("6. Losa",[mk_item("recipe","losa_vigueta",area*1.05),
                                        mk_item("recipe","apuntalam",area*1.05)]))
        else:
            at=area*1.25
            r=run_calc("cubierta",{"area":at,"pies":"12","cumalate":A/3})
            chs.append(_ch("6. Cubierta",[mk_item("recipe","estruct_mad",at)]+r["items"]))
        ac=[mk_item("recipe","repello",amu*2,desc="Repello interior y exterior"),
            mk_item("recipe","pintura_full",amu*2)]
        ac.append(mk_item("recipe","ceramica_full",area) if pa.get("ceramica","si")=="si"
                  else mk_item("recipe","piso_concreto",area))
        ac.append(mk_item("recipe","puerta_inst",npu+1))
        ac.append(mk_item("recipe","ventana_inst",round(area*0.12,1)))
        chs.append(_ch("7. Acabados",ac))
        sal=12+hab*4+banos*3
        chs.append(_ch("8. Instalaciones eléctricas",[
            mk_item("recipe","elect_sal",sal),
            mk_item("supply","interruptor",math.ceil(hab+banos+3)),
            mk_item("supply","centro_carga",1), mk_item("supply","breaker_1x20",4),
            mk_item("supply","foco_led",math.ceil(hab+banos+4)), mk_item("supply","electrodo",1)]))
        chs.append(_ch("9. Hidrosanitario",[
            mk_item("recipe","zanja",12), mk_item("recipe","sanit_punto",banos*4+3),
            mk_item("recipe","agua_punto",banos*3+3), mk_item("supply","pvc_san4",2),
            mk_item("supply","registro",2), mk_item("supply","inodoro",banos),
            mk_item("supply","lavamanos",banos), mk_item("supply","llave_lav",banos),
            mk_item("supply","mezcl_ducha",banos), mk_item("supply","lavatrastos",1),
            mk_item("supply","tanque_1100",1), mk_item("supply","llave_paso",banos+2)]))
        resumen=f"Vivienda {area:.0f} m² — {sum(len(c['items']) for c in chs)} ítems"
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
        if pa.get("puas")=="si": it.append(mk_item("supply","alambre_puas",math.ceil(Lg*3)))
        chs=[_ch("Muro perimetral",it)]; resumen=f"Muro {Lg:.0f} m × {H:.1f} m"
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
# Exportaciones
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
    return (str(s).replace("&","&amp;").replace("<","&lt;").replace(">","&gt;").replace('"',"&quot;"))

def L(v): return f"L {v:,.2f}"

def report_html(p):
    res=compute_project(p); s=SETTINGS; aiu=p.get("aiu") or s["aiu"]
    h=["<!doctype html><html lang=es><head><meta charset=utf-8>",
       f"<title>Presupuesto — {esc(p.get('nombre',''))}</title></head><body>",
       f"<h1>{esc(p.get('nombre','Proyecto'))}</h1>",
       f"<p>Cliente: {esc(p.get('cliente','—'))} · Ubicación: {esc(p.get('ubicacion','—'))} "
       f"· Fecha: {esc(p.get('fecha',TODAY()))} · Área: {p.get('area',0)} m²</p>",
       f"<p>Generado: {NOW_ISO()} · {APP_NAME} v{VERSION} · TC: {s['fx']['valor']:.4f} HNL/USD "
       f"({esc(s['fx']['fuente'])})</p><hr>",
       "<h2>Resumen por capítulo</h2><table border=1 cellpadding=4>",
       "<tr><th>Capítulo</th><th>Total (L)</th><th>%</th></tr>"]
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
    h.append(f"<p>Materiales {L(a['mat'])} · MO {L(a['mo'])} · Equipo {L(a['eq'])} · "
             f"Herramientas {L(a['her'])} · AIU ({res['aiu_pct']:.1f}%) {L(a['aiu'])}</p>")
    h.append("<h2>Detalle y APU</h2>")
    for ch in p.get("chapters",[]):
        h.append(f"<h3>{esc(ch['nombre'])}</h3><table border=1 cellpadding=4>")
        h.append("<tr><th>Descripción</th><th>Un</th><th>Cant</th><th>P.U. (L)</th><th>Total (L)</th></tr>")
        for it in ch.get("items",[]):
            r=res["items"][it["id"]]
            h.append(f"<tr><td>{esc(it['desc'])}</td><td>{esc(it['unidad'])}</td>"
                     f"<td align=right>{it['cantidad']}</td><td align=right>{r['pu']:,.2f}</td>"
                     f"<td align=right>{r['tot']:,.2f}</td></tr>")
            det=["<details><summary>APU</summary><table border=1 cellpadding=3>",
                 "<tr><th>Insumo</th><th>Cant/un</th><th>Cant c/desp</th><th>Precio</th><th>Importe/un</th></tr>"]
            for mid,c,q,price,imp in r["mdet"]:
                det.append(f"<tr><td>{esc(CAT_BY_ID.get(mid,{}).get('nombre',mid))}</td><td>{c}</td>"
                           f"<td>{q:.3f}</td><td align=right>{price:,.2f}</td><td align=right>{imp:,.2f}</td></tr>")
            for rid,n,rate,cost in r["ldet"]:
                det.append(f"<tr><td>MO: {esc(CAT_BY_ID.get(rid,{}).get('nombre',rid))} ×{n} "
                           f"(rend. {(it.get('apu') or {}).get('rend',0)}/día)</td><td></td><td></td>"
                           f"<td align=right>{rate:,.2f}</td><td align=right>{cost:,.2f}</td></tr>")
            for eid,c,price,imp in r["edet"]:
                det.append(f"<tr><td>EQ: {esc(CAT_BY_ID.get(eid,{}).get('nombre',eid))}</td><td>{c}</td>"
                           f"<td></td><td align=right>{price:,.2f}</td><td align=right>{imp:,.2f}</td></tr>")
            det.append(f"<tr><td>Herramientas ({s['herramientas']:.0f}% MO)</td><td></td><td></td><td></td>"
                       f"<td align=right>{r['her']:,.2f}</td></tr>")
            det.append(f"<tr><td><b>Costo directo</b></td><td></td><td></td><td></td>"
                       f"<td align=right><b>{r['cd']:,.2f}</b></td></tr>")
            det.append(f"<tr><td>AIU {res['aiu_pct']:.1f}%</td><td></td><td></td><td></td>"
                       f"<td align=right>{r['aiu']:,.2f}</td></tr></table></details>")
            h.append(f"<tr><td colspan=5>{''.join(det)}</td></tr>")
        h.append("</table>")
    h.append("<h2>Lista de compras</h2><table border=1 cellpadding=4>")
    h.append("<tr><th>Insumo</th><th>Cant. técnica</th><th>Comprar</th><th>Presentación</th><th>Precio</th><th>Importe</th></tr>")
    for r in res["compras"]:
        h.append(f"<tr><td>{esc(r['nombre'])}</td><td align=right>{r['cant']} {esc(r['unidad'])}</td>"
                 f"<td align=right><b>{r['qc']}</b></td><td>{esc(r['compra'])}</td>"
                 f"<td align=right>{r['precio']:,.2f}</td><td align=right>{r['importe']:,.2f}</td></tr>")
    h.append("</table><h2>Insumos críticos (80% del costo)</h2><ol>")
    for r in res["pareto"]: h.append(f"<li>{esc(r['nombre'])}: {L(r['importe'])}</li>")
    h.append("</ol>")
    modo=p.get("isv_modo",s["isv_modo"])
    nota={"incluido":"Precios con ISV incluido.","agregar":f"Se agrega ISV del {s['isv_tasa']:.0f}% al subtotal.",
          "ninguno":"No se aplica ISV."}.get(modo,"")
    h.append("<h2>Condiciones</h2><ul>")
    h.append(f"<li>{nota}</li><li>AIU: A {aiu.get('a',0)}% · I {aiu.get('i',0)}% · U {aiu.get('u',0)}%.</li>")
    h.append(f"<li>Prestaciones ×{s['prestaciones']:.2f} · Herramientas {s['herramientas']:.0f}% MO.</li>")
    h.append("<li>Precios referenciales sujetos a cotización formal del proveedor.</li></ul>")
    h.append("<hr><p>_______________________<br>Elaborado por</p>")
    h.append("<p><button onclick='window.print()'>Imprimir / Guardar PDF</button></p></body></html>")
    return "".join(h)

def make_backup(dest=None):
    if dest is None:
        dest=os.path.join(DATA_DIR,f"respaldo_QTO_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip")
    with zipfile.ZipFile(dest,"w",zipfile.ZIP_DEFLATED) as z:
        for fn in ("settings.json","price_overrides.json","price_history.json"):
            fp=os.path.join(DATA_DIR,fn)
            if os.path.exists(fp): z.write(fp,fn)
        for fn in os.listdir(paths()["projects"]):
            if fn.endswith(".json"): z.write(os.path.join(paths()["projects"],fn),"projects/"+fn)
    return dest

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
    ci_d=col("descripcion","concepto","detalle","item"); ci_u=col("unidad","un")
    ci_c=col("cantidad","cant","qty"); ci_p=col("precio unitario","p.unitario","p.u","precio","pu","unitario","costo")
    out=[]; start=1 if ci_d is not None else 0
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
# Diálogos Tkinter
# ----------------------------------------------------------------------
def money(v):
    if v is None: return "—"
    try: v=float(v)
    except Exception: return "—"
    if SETTINGS.get("moneda")=="USD":
        fx=float(SETTINGS["fx"]["valor"]) or 26.3
        return f"$ {v/fx:,.2f}"
    return f"L {v:,.2f}"

class ItemDialog(tk.Toplevel):
    def __init__(self, app, ch, it):
        super().__init__(app.root)
        self.app=app; self.ch=ch; self.it=it; self.result=None
        self.title("Editar ítem"); self.transient(app.root); self.grab_set()
        self.resizable(False,False)
        f=ttk.Frame(self,padding=10); f.pack(fill="both",expand=True)
        ttk.Label(f,text="Descripción").grid(row=0,column=0,sticky="w")
        self.desc=ttk.Entry(f,width=52); self.desc.grid(row=0,column=1,columnspan=3,sticky="we",pady=2)
        self.desc.insert(0,it["desc"])
        ttk.Label(f,text="Unidad").grid(row=1,column=0,sticky="w")
        self.unidad=ttk.Entry(f,width=8); self.unidad.grid(row=1,column=1,sticky="w")
        self.unidad.insert(0,it["unidad"])
        ttk.Label(f,text="Cantidad").grid(row=1,column=2,sticky="e")
        self.cant=ttk.Entry(f,width=10); self.cant.grid(row=1,column=3,sticky="w")
        self.cant.insert(0,str(it["cantidad"]))
        ttk.Label(f,text="Desperdicio %").grid(row=2,column=0,sticky="w")
        self.desp=ttk.Entry(f,width=8); self.desp.grid(row=2,column=1,sticky="w")
        self.desp.insert(0,str(it.get("desp",0)))
        ttk.Label(f,text="P. directo (vacío=auto)").grid(row=2,column=2,sticky="e")
        self.ov=ttk.Entry(f,width=10); self.ov.grid(row=2,column=3,sticky="w")
        if it.get("override") is not None: self.ov.insert(0,str(it["override"]))
        ttk.Label(f,text="Capítulo").grid(row=3,column=0,sticky="w")
        self.chcb=ttk.Combobox(f,state="readonly",width=30,
                               values=[c["nombre"] for c in app.P["chapters"]])
        self.chcb.grid(row=3,column=1,columnspan=3,sticky="w")
        self.chcb.current(app.P["chapters"].index(ch))
        bf=ttk.Frame(f); bf.grid(row=4,column=0,columnspan=4,pady=(10,0),sticky="e")
        ttk.Button(bf,text="Aceptar",command=self.ok).pack(side="left",padx=4)
        ttk.Button(bf,text="Cancelar",command=self.destroy).pack(side="left")
        self.bind("<Return>",lambda e:self.ok()); self.bind("<Escape>",lambda e:self.destroy())
        self.desc.focus_set()
    def ok(self):
        cant=parse_num(self.cant.get()); desp=parse_num(self.desp.get())
        ov=self.ov.get().strip(); ovn=parse_num(ov) if ov else None
        if cant is None: messagebox.showerror("Valor inválido","Cantidad inválida.",parent=self); return
        self.result={"desc":self.desc.get().strip() or "Ítem","unidad":self.unidad.get().strip() or "u",
                     "cantidad":cant,"desp":desp if desp is not None else 0.0,
                     "override":ovn,"ch_idx":self.chcb.current()}
        self.destroy()

class RowDialog(tk.Toplevel):
    def __init__(self, app, section, current=None):
        super().__init__(app.root)
        self.result=None; self.title("Insumo"); self.transient(app.root); self.grab_set()
        self.resizable(False,False)
        if section=="crew": pool=[c for c in CATALOG if c["cat"]=="Mano de obra"]
        elif section=="eq": pool=[c for c in CATALOG if c["cat"]=="Equipo y transporte"]
        else: pool=[c for c in CATALOG if c["cat"] not in ("Mano de obra","Equipo y transporte")]
        self.pool=pool
        f=ttk.Frame(self,padding=10); f.pack(fill="both",expand=True)
        ttk.Label(f,text="Insumo / recurso").grid(row=0,column=0,sticky="w")
        self.cb=ttk.Combobox(f,state="readonly",width=48,values=[c["nombre"] for c in pool])
        self.cb.grid(row=0,column=1,pady=2)
        ttk.Label(f,text="Cantidad por unidad").grid(row=1,column=0,sticky="w")
        self.q=ttk.Entry(f,width=12); self.q.grid(row=1,column=1,sticky="w")
        if current:
            ids=[c["id"] for c in pool]
            if current[0] in ids: self.cb.current(ids.index(current[0]))
            elif pool: self.cb.current(0)
            self.q.insert(0,str(current[1]))
        else:
            if pool: self.cb.current(0)
            self.q.insert(0,"1")
        bf=ttk.Frame(f); bf.grid(row=2,column=0,columnspan=2,pady=(10,0),sticky="e")
        ttk.Button(bf,text="Aceptar",command=self.ok).pack(side="left",padx=4)
        ttk.Button(bf,text="Cancelar",command=self.destroy).pack(side="left")
        self.bind("<Return>",lambda e:self.ok()); self.bind("<Escape>",lambda e:self.destroy())
    def ok(self):
        i=self.cb.current()
        if i<0: return
        q=parse_num(self.q.get())
        if q is None: messagebox.showerror("Valor inválido","Cantidad inválida.",parent=self); return
        self.result=[self.pool[i]["id"],q]; self.destroy()

class ApuDialog(tk.Toplevel):
    def __init__(self, app, it):
        super().__init__(app.root)
        self.app=app; self.it=it
        self.title("APU — "+it["desc"]); self.transient(app.root); self.geometry("860x640")
        top=ttk.Frame(self,padding=8); top.pack(fill="both",expand=True)
        ttk.Label(top,text=f"Unidad: {it['unidad']} · Desperdicio: {it.get('desp',0)}%").pack(anchor="w")
        self.cost_lbl=ttk.Label(top,text=""); self.cost_lbl.pack(anchor="w",pady=(0,6))
        nb=ttk.Notebook(top); nb.pack(fill="both",expand=True)
        self.trees={}
        for sec,title,cols in (
            ("mats","Materiales",("insumo","cant","precio","importe")),
            ("crew","Mano de obra",("recurso","cuadrilla","jornal","costo")),
            ("eq","Equipo",("insumo","cant","precio","importe"))):
            fr=ttk.Frame(nb,padding=6); nb.add(fr,text=title)
            if sec=="crew":
                rf=ttk.Frame(fr); rf.pack(fill="x")
                ttk.Label(rf,text="Rendimiento de cuadrilla ("+it["unidad"]+"/día):").pack(side="left")
                self.rend=ttk.Entry(rf,width=8); self.rend.pack(side="left",padx=4)
                self.rend.insert(0,str(it["apu"].get("rend",0)))
                self.rend.bind("<FocusOut>",self.rend_changed); self.rend.bind("<Return>",self.rend_changed)
            tv=ttk.Treeview(fr,columns=cols,show="headings",height=10)
            for c,w in zip(cols,(340,90,110,120)):
                tv.heading(c,text=c.capitalize()); tv.column(c,width=w,anchor="e" if c!="insumo" and c!="recurso" else "w")
            tv.pack(fill="both",expand=True)
            tv.bind("<Double-1>",lambda e,s=sec:self.edit_row(s))
            bf=ttk.Frame(fr); bf.pack(fill="x",pady=4)
            ttk.Button(bf,text="Agregar",command=lambda s=sec:self.add_row(s)).pack(side="left")
            ttk.Button(bf,text="Editar",command=lambda s=sec:self.edit_row(s)).pack(side="left",padx=4)
            ttk.Button(bf,text="Quitar",command=lambda s=sec:self.del_row(s)).pack(side="left")
            self.trees[sec]=tv
        ttk.Button(top,text="Cerrar",command=self.destroy).pack(anchor="e",pady=(6,0))
        self.refresh()
    def rend_changed(self,e=None):
        v=parse_num(self.rend.get())
        self.it["apu"]["rend"]=v if v is not None else 0.0
        self.app.mark_dirty(); self.refresh()
    def refresh(self):
        pr=effective_prices(); it=self.it; apu=it["apu"]; desp=1+float(it.get("desp",0))/100
        mat=0
        tv=self.trees["mats"]; tv.delete(*tv.get_children(""))
        for i,(mid,c) in enumerate(apu.get("mats",[])):
            p=pr.get(mid,{}).get("p",0); imp=c*desp*p; mat+=imp
            tv.insert("", "end", iid=str(i), values=(CAT_BY_ID.get(mid,{}).get("nombre",mid),c,money(p),money(imp)))
        mo=0; rend=float(apu.get("rend",0) or 0)
        tv=self.trees["crew"]; tv.delete(*tv.get_children(""))
        for i,(rid,n) in enumerate(apu.get("crew",[])):
            rate=pr.get(rid,{}).get("p",0); cost=rate*n/rend*float(SETTINGS["prestaciones"]) if rend>0 else 0
            mo+=cost
            tv.insert("", "end", iid=str(i), values=(CAT_BY_ID.get(rid,{}).get("nombre",rid),n,money(rate),money(cost)))
        eq=0
        tv=self.trees["eq"]; tv.delete(*tv.get_children(""))
        for i,(eid,c) in enumerate(apu.get("eq",[])):
            p=pr.get(eid,{}).get("p",0); imp=c*p; eq+=imp
            tv.insert("", "end", iid=str(i), values=(CAT_BY_ID.get(eid,{}).get("nombre",eid),c,money(p),money(imp)))
        her=mo*float(SETTINGS["herramientas"])/100
        cd=mat+mo+eq+her
        if it.get("override") is not None: cd=float(it["override"])
        aiu=self.app.aiu_pct()/100
        self.cost_lbl.config(text=f"Costo directo: {money(cd)}  ·  P.U. con AIU: {money(cd*(1+aiu))}")
    def add_row(self,sec):
        d=RowDialog(self.app,sec); self.wait_window(d)
        if d.result:
            self.it["apu"][sec].append(d.result)
            self.app.mark_dirty(); self.refresh()
    def edit_row(self,sec):
        tv=self.trees[sec]; sel=tv.selection()
        if not sel: return
        i=int(sel[0]); cur=self.it["apu"][sec][i]
        d=RowDialog(self.app,sec,cur); self.wait_window(d)
        if d.result:
            self.it["apu"][sec][i]=d.result
            self.app.mark_dirty(); self.refresh()
    def del_row(self,sec):
        tv=self.trees[sec]; sel=tv.selection()
        if not sel: return
        self.it["apu"][sec].pop(int(sel[0]))
        self.app.mark_dirty(); self.refresh()

class OpenDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.result=None; self.title("Abrir proyecto"); self.transient(app.root); self.grab_set()
        self.geometry("520x380")
        f=ttk.Frame(self,padding=8); f.pack(fill="both",expand=True)
        self.lb=tk.Listbox(f); self.lb.pack(fill="both",expand=True)
        self.items=[]
        for fn in os.listdir(paths()["projects"]):
            if fn.endswith(".json"):
                fp=os.path.join(paths()["projects"],fn)
                d=load_json(fp,{})
                self.items.append((d.get("id",fn[:-5]),d.get("nombre",fn),d.get("fecha",""),os.path.getmtime(fp)))
        self.items.sort(key=lambda x:-x[3])
        for pid,nombre,fecha,_ in self.items:
            self.lb.insert("end",f"{nombre}   [{fecha}]")
        if self.items: self.lb.selection_set(0)
        self.lb.bind("<Double-1>",lambda e:self.ok())
        bf=ttk.Frame(f); bf.pack(fill="x",pady=6)
        ttk.Button(bf,text="Abrir",command=self.ok).pack(side="left")
        ttk.Button(bf,text="Cancelar",command=self.destroy).pack(side="left",padx=6)
    def ok(self):
        s=self.lb.curselection()
        if s: self.result=self.items[s[0]][0]
        self.destroy()

# ----------------------------------------------------------------------
# Aplicación principal
# ----------------------------------------------------------------------
class App:
    def __init__(self, root):
        self.root=root
        root.title(f"{APP_NAME} — Cuantificación y Presupuesto")
        root.geometry("1420x880"); root.minsize(1040,660)
        self.P=None; self.C=None; self.undo=[]
        self.job=None; self._log_idx=0; self._cand_n=-1; self.cand_map={}
        self._save_after=None
        self.calc_items=[]; self.gen_pre=None
        self.calc_widgets={}; self.gen_widgets={}
        self._build_menu(); self._build_top(); self._build_tabs(); self._build_status()
        self.load_last_or_new()
        root.bind("<Control-z>",lambda e:self.undo_last())
        root.bind("<Control-s>",lambda e:self.save_project())
        root.bind("<Control-n>",lambda e:self.new_project())
        root.bind("<Control-o>",lambda e:self.open_project())
        root.protocol("WM_DELETE_WINDOW",self.on_close)
        self.root.after(300,self._poll_job)

    # ---------- helpers ----------
    def status(self,msg): self.status_lbl.config(text=msg)
    def aiu_pct(self):
        a=self.P.get("aiu",SETTINGS["aiu"])
        return float(a.get("a",0))+float(a.get("i",0))+float(a.get("u",0))
    def push_undo(self):
        self.undo.append(json.dumps(self.P)); self.undo=self.undo[-40:]
    def undo_last(self):
        if not self.undo: return
        self.P=json.loads(self.undo.pop()); self.reload_project_ui(); self.mark_dirty()
    def mark_dirty(self):
        self.recompute()
        if self._save_after: self.root.after_cancel(self._save_after)
        self._save_after=self.root.after(1200,self.save_project)
    def blank_project(self):
        return {"id":uid(),"nombre":"Proyecto nuevo","cliente":"","ubicacion":SETTINGS["ciudad"],
                "fecha":TODAY(),"area":0,"aiu":dict(SETTINGS["aiu"]),"isv_modo":SETTINGS["isv_modo"],
                "chapters":[{"id":uid(),"nombre":"1. General","items":[]}]}
    def load_last_or_new(self):
        pid=SETTINGS.get("last_project"); d=None
        if pid: d=load_json(os.path.join(paths()["projects"],re.sub(r"[^\w-]","",pid)+".json"),None)
        self.P=d if d and d.get("id") else self.blank_project()
        self.reload_project_ui(); self.recompute()
    def reload_project_ui(self):
        for k,w in self.meta.items():
            w.delete(0,"end"); w.insert(0,str(self.P.get(k,"") or ""))
        a=self.P.get("aiu",SETTINGS["aiu"])
        for k,w in self.aiu_w.items():
            w.delete(0,"end"); w.insert(0,str(a.get(k,0)))
        self.isv_cb.set(self.P.get("isv_modo","incluido"))
        self.root.title(f"{APP_NAME} — {self.P.get('nombre','Proyecto')}")
        self.refresh_chapter_controls()
    def find_item(self,iid):
        if not iid or not iid.startswith("it_"): return None,None
        rid=iid[3:]
        for ch in self.P["chapters"]:
            for it in ch["items"]:
                if it["id"]==rid: return ch,it
        return None,None
    def sel_item(self):
        s=self.tree.selection()
        return self.find_item(s[0]) if s else (None,None)

    # ---------- menu / top / status ----------
    def _build_menu(self):
        m=tk.Menu(self.root); self.root.config(menu=m)
        ar=tk.Menu(m,tearoff=0)
        ar.add_command(label="Nuevo proyecto\tCtrl+N",command=self.new_project)
        ar.add_command(label="Abrir proyecto…\tCtrl+O",command=self.open_project)
        ar.add_command(label="Guardar\tCtrl+S",command=self.save_project)
        ar.add_command(label="Duplicar proyecto",command=self.dup_project)
        ar.add_command(label="Eliminar proyecto",command=self.del_project)
        ar.add_separator()
        ar.add_command(label="Importar CSV…",command=self.import_csv)
        ar.add_command(label="Exportar CSV presupuesto…",command=lambda:self.export_csv("presup"))
        ar.add_command(label="Exportar CSV compras…",command=lambda:self.export_csv("compras"))
        ar.add_command(label="Reporte HTML (imprimir/PDF)…",command=self.open_report)
        ar.add_separator()
        ar.add_command(label="Crear respaldo .zip…",command=self.backup)
        ar.add_command(label="Restaurar respaldo…",command=self.restore)
        ar.add_separator()
        ar.add_command(label="Salir",command=self.on_close)
        m.add_cascade(label="Archivo",menu=ar)
        ed=tk.Menu(m,tearoff=0)
        ed.add_command(label="Deshacer\tCtrl+Z",command=self.undo_last)
        m.add_cascade(label="Editar",menu=ed)
        ay=tk.Menu(m,tearoff=0)
        ay.add_command(label="Ayuda",command=lambda:self.nb.select(self.tab_ayuda))
        ay.add_command(label="Acerca de",command=lambda:messagebox.showinfo(
            "Acerca de",f"{APP_NAME} v{VERSION}\nVentana nativa Tkinter · sin dependencias externas\nDatos: {DATA_DIR}"))
        m.add_cascade(label="Ayuda",menu=ay)

    def _build_top(self):
        f=ttk.Frame(self.root,padding=(8,6)); f.pack(fill="x")
        self.meta={}
        for i,(k,l,w) in enumerate((("nombre","Proyecto",30),("cliente","Cliente",18),
                                    ("ubicacion","Ubicación",16),("area","Área m²",8),("fecha","Fecha",10))):
            ttk.Label(f,text=l+":").grid(row=0,column=i*2,sticky="e",padx=(6,2))
            e=ttk.Entry(f,width=w); e.grid(row=0,column=i*2+1,sticky="w")
            e.bind("<FocusOut>",lambda ev,kk=k:self.meta_changed(kk))
            e.bind("<Return>",lambda ev,kk=k:self.meta_changed(kk))
            self.meta[k]=e
        f2=ttk.Frame(self.root,padding=(8,0)); f2.pack(fill="x")
        ttk.Label(f2,text="AIU  A%").pack(side="left")
        self.aiu_w={}
        for k in ("a","i","u"):
            e=ttk.Entry(f2,width=5); e.pack(side="left",padx=(2,6))
            e.bind("<FocusOut>",lambda ev:self.aiu_changed()); e.bind("<Return>",lambda ev:self.aiu_changed())
            self.aiu_w[k]=e
            if k!="u": ttk.Label(f2,text=k.upper()+"%").pack(side="left")
        ttk.Label(f2,text="ISV").pack(side="left",padx=(10,2))
        self.isv_cb=ttk.Combobox(f2,state="readonly",width=20,
                                 values=["incluido","agregar","ninguno"])
        self.isv_cb.pack(side="left"); self.isv_cb.bind("<<ComboboxSelected>>",lambda e:self.aiu_changed())
        ttk.Label(f2,text="Moneda").pack(side="left",padx=(10,2))
        self.mon_cb=ttk.Combobox(f2,state="readonly",width=6,values=["HNL","USD"])
        self.mon_cb.pack(side="left"); self.mon_cb.set(SETTINGS.get("moneda","HNL"))
        self.mon_cb.bind("<<ComboboxSelected>>",self.mon_changed)
        self.fx_lbl=ttk.Label(f2,text=""); self.fx_lbl.pack(side="left",padx=10)
        ttk.Button(f2,text="Deshacer (Ctrl+Z)",command=self.undo_last).pack(side="right")
        self.update_fx_label()

    def _build_status(self):
        self.status_lbl=ttk.Label(self.root,text="Listo",anchor="w",padding=(8,3))
        self.status_lbl.pack(fill="x",side="bottom")

    def _build_tabs(self):
        self.nb=ttk.Notebook(self.root); self.nb.pack(fill="both",expand=True,padx=8,pady=6)
        self.tab_presup=ttk.Frame(self.nb); self.nb.add(self.tab_presup,text="Presupuesto")
        self.tab_precios=ttk.Frame(self.nb); self.nb.add(self.tab_precios,text="Precios y red")
        self.tab_calc=ttk.Frame(self.nb); self.nb.add(self.tab_calc,text="Calculadoras")
        self.tab_gen=ttk.Frame(self.nb); self.nb.add(self.tab_gen,text="Generadores")
        self.tab_compras=ttk.Frame(self.nb); self.nb.add(self.tab_compras,text="Lista de compras")
        self.tab_rep=ttk.Frame(self.nb); self.nb.add(self.tab_rep,text="Reportes")
        self.tab_aj=ttk.Frame(self.nb); self.nb.add(self.tab_aj,text="Ajustes")
        self.tab_ayuda=ttk.Frame(self.nb); self.nb.add(self.tab_ayuda,text="Ayuda")
        self._build_presup(); self._build_precios(); self._build_calc(); self._build_gen()
        self._build_compras(); self._build_reportes(); self._build_ajustes(); self._build_ayuda()

    # ---------- Presupuesto ----------
    def _build_presup(self):
        t=self.tab_presup
        bar=ttk.Frame(t,padding=6); bar.pack(fill="x")
        ttk.Label(bar,text="Agregar:").pack(side="left")
        self.add_kind=ttk.Combobox(bar,state="readonly",width=16,
                                   values=["Actividad con APU","Insumo directo","Ítem libre"])
        self.add_kind.pack(side="left",padx=4); self.add_kind.current(0)
        self.add_kind.bind("<<ComboboxSelected>>",self.fill_add_key)
        self.add_key=ttk.Combobox(bar,state="readonly",width=44); self.add_key.pack(side="left",padx=4)
        self.add_desc=ttk.Entry(bar,width=24); self.add_uni=ttk.Entry(bar,width=6); self.add_pre=ttk.Entry(bar,width=9)
        ttk.Label(bar,text="Cant.").pack(side="left",padx=(8,2))
        self.add_cant=ttk.Entry(bar,width=8); self.add_cant.pack(side="left"); self.add_cant.insert(0,"1")
        ttk.Label(bar,text="Capítulo").pack(side="left",padx=(8,2))
        self.add_ch=ttk.Combobox(bar,state="readonly",width=18); self.add_ch.pack(side="left")
        ttk.Button(bar,text="Agregar ítem",command=self.add_item).pack(side="left",padx=6)
        bar2=ttk.Frame(t,padding=(6,0)); bar2.pack(fill="x")
        ttk.Button(bar2,text="Editar ítem",command=self.edit_item).pack(side="left")
        ttk.Button(bar2,text="APU del ítem",command=self.open_apu).pack(side="left",padx=4)
        ttk.Button(bar2,text="Duplicar ítem",command=self.dup_item).pack(side="left")
        ttk.Button(bar2,text="Eliminar ítem",command=self.del_item).pack(side="left",padx=4)
        ttk.Label(bar2,text="   Nuevo capítulo:").pack(side="left")
        self.new_ch=ttk.Entry(bar2,width=18); self.new_ch.pack(side="left",padx=4)
        ttk.Button(bar2,text="Crear",command=self.add_chapter).pack(side="left")
        ttk.Button(bar2,text="Renombrar capítulo",command=self.rename_chapter).pack(side="left",padx=4)
        ttk.Button(bar2,text="Eliminar capítulo",command=self.del_chapter).pack(side="left")
        mid=ttk.Frame(t); mid.pack(fill="both",expand=True,padx=6,pady=6)
        cols=("unidad","cant","desp","pu","total")
        self.tree=ttk.Treeview(mid,columns=cols,show="tree headings",selectmode="browse")
        self.tree.heading("#0",text="Descripción"); self.tree.column("#0",width=430,anchor="w")
        for c,w,a in (("unidad",60,"center"),("cant",80,"e"),("desp",60,"e"),("pu",120,"e"),("total",130,"e")):
            self.tree.heading(c,text={"unidad":"Un","cant":"Cantidad","desp":"Desp%","pu":"P.U.","total":"Total"}[c])
            self.tree.column(c,width=w,anchor=a)
        self.tree.tag_configure("cap",font=("TkDefaultFont",10,"bold"))
        ys=ttk.Scrollbar(mid,orient="vertical",command=self.tree.yview)
        self.tree.configure(yscrollcommand=ys.set)
        self.tree.pack(side="left",fill="both",expand=True); ys.pack(side="left",fill="y")
        self.tree.bind("<Double-1>",lambda e:self.edit_item())
        self.tree.bind("<Delete>",lambda e:self.del_item())
        bot=ttk.Frame(t); bot.pack(fill="x",padx=6,pady=(0,6))
        self.tot_lbl=ttk.Label(bot,text="",justify="left"); self.tot_lbl.pack(side="left",anchor="w")
        self.warn_txt=tk.Text(bot,height=4,width=60,wrap="word"); self.warn_txt.pack(side="right",fill="x",expand=True)
        self.warn_txt.configure(state="disabled")
        self.fill_add_key()

    def fill_add_key(self,e=None):
        k=self.add_kind.current()
        for w in (self.add_desc,self.add_uni,self.add_pre): w.pack_forget()
        if k==0:
            self.add_key.pack(side="left",padx=4)
            self._add_pool=[("recipe",r["id"],f"{r['desc']} ({r['unidad']})") for r in RECIPES.values()]
        elif k==1:
            self.add_key.pack(side="left",padx=4)
            self._add_pool=[("supply",c["id"],f"{c['nombre']} — {money(c['base'])}/{c['unidad']}")
                            for c in CATALOG if c["cat"]!="Mano de obra"]
        else:
            self.add_key.pack_forget()
            self.add_desc.pack(side="left",padx=2); self.add_desc.delete(0,"end"); self.add_desc.insert(0,"Descripción")
            self.add_uni.pack(side="left",padx=2); self.add_uni.delete(0,"end"); self.add_uni.insert(0,"u")
            self.add_pre.pack(side="left",padx=2); self.add_pre.delete(0,"end")
            self._add_pool=[]
            return
        self.add_key["values"]=[x[2] for x in self._add_pool]
        if self._add_pool: self.add_key.current(0)

    def refresh_chapter_controls(self):
        names=[c["nombre"] for c in self.P["chapters"]]
        self.add_ch["values"]=names
        if names: self.add_ch.current(0)

    def add_item(self):
        if not self.P["chapters"]:
            self.P["chapters"].append({"id":uid(),"nombre":"1. General","items":[]})
            self.refresh_chapter_controls()
        ci=self.add_ch.current(); ci=ci if ci>=0 else 0
        ch=self.P["chapters"][ci]
        cant=parse_num(self.add_cant.get()) or 1.0
        k=self.add_kind.current()
        try:
            if k==2:
                it=mk_item("custom","",cant,desc=self.add_desc.get().strip() or "Ítem",
                           unidad=self.add_uni.get().strip() or "u",precio=parse_num(self.add_pre.get()))
            else:
                i=self.add_key.current()
                if i<0: return
                kind,key,_=self._add_pool[i]
                it=mk_item(kind,key,cant)
        except Exception as ex:
            messagebox.showerror("Error",str(ex)); return
        self.push_undo(); ch["items"].append(it); self.mark_dirty()
        self.status(f"Agregado: {it['desc']}")

    def add_chapter(self):
        n=self.new_ch.get().strip() or f"Capítulo {len(self.P['chapters'])+1}"
        self.push_undo(); self.P["chapters"].append({"id":uid(),"nombre":n,"items":[]})
        self.new_ch.delete(0,"end"); self.refresh_chapter_controls(); self.mark_dirty()

    def _sel_chapter(self):
        s=self.tree.selection()
        if not s: return None
        iid=s[0]
        if iid.startswith("ch_"):
            rid=iid[3:]
            return next((c for c in self.P["chapters"] if c["id"]==rid),None)
        ch,_=self.find_item(iid); return ch

    def rename_chapter(self):
        ch=self._sel_chapter()
        if not ch: messagebox.showinfo("Seleccione capítulo","Seleccione un capítulo en la tabla."); return
        n=simpledialog.askstring("Renombrar capítulo","Nombre:",initialvalue=ch["nombre"],parent=self.root)
        if n: self.push_undo(); ch["nombre"]=n; self.refresh_chapter_controls(); self.mark_dirty()

    def del_chapter(self):
        ch=self._sel_chapter()
        if not ch: messagebox.showinfo("Seleccione capítulo","Seleccione un capítulo en la tabla."); return
        if not messagebox.askyesno("Eliminar capítulo",f"¿Eliminar «{ch['nombre']}» y sus {len(ch['items'])} ítems?"): return
        self.push_undo(); self.P["chapters"]=[c for c in self.P["chapters"] if c["id"]!=ch["id"]]
        self.refresh_chapter_controls(); self.mark_dirty()

    def edit_item(self):
        ch,it=self.sel_item()
        if not it: return
        d=ItemDialog(self,self.root and ch,it); self.root.wait_window(d)
        if not d.result: return
        self.push_undo()
        r=d.result
        it["desc"]=r["desc"]; it["unidad"]=r["unidad"]; it["cantidad"]=r["cantidad"]
        it["desp"]=r["desp"]; it["override"]=r["override"]
        ni=r["ch_idx"]
        if ni>=0 and self.P["chapters"][ni]["id"]!=ch["id"]:
            ch["items"]=[x for x in ch["items"] if x["id"]!=it["id"]]
            self.P["chapters"][ni]["items"].append(it)
        self.mark_dirty()

    def open_apu(self):
        ch,it=self.sel_item()
        if not it: messagebox.showinfo("Seleccione ítem","Seleccione un ítem para editar su APU."); return
        ApuDialog(self,it)

    def dup_item(self):
        ch,it=self.sel_item()
        if not it: return
        self.push_undo(); cp=json.loads(json.dumps(it)); cp["id"]=uid(); ch["items"].append(cp); self.mark_dirty()

    def del_item(self):
        ch,it=self.sel_item()
        if not it: return
        self.push_undo(); ch["items"]=[x for x in ch["items"] if x["id"]!=it["id"]]; self.mark_dirty()

    def meta_changed(self,k):
        v=self.meta[k].get()
        self.P[k]=(parse_num(v) or 0.0) if k=="area" else v
        if k=="nombre": self.root.title(f"{APP_NAME} — {self.P.get('nombre','Proyecto')}")
        self.mark_dirty()

    def aiu_changed(self):
        self.P["aiu"]={k:(parse_num(w.get()) or 0.0) for k,w in self.aiu_w.items()}
        self.P["isv_modo"]=self.isv_cb.get()
        self.mark_dirty()

    def mon_changed(self,e=None):
        SETTINGS["moneda"]=self.mon_cb.get(); persist_settings()
        self.recompute(); self.refresh_catalog()

    def update_fx_label(self):
        fx=SETTINGS["fx"]
        self.fx_lbl.config(text=f"TC {fx['valor']:.4f} L/USD ({fx['fuente']})")

    # ---------- cómputo / refresco ----------
    def recompute(self):
        self.C=compute_project(self.P)
        self.refresh_tree(); self.refresh_totals(); self.refresh_compras(); self.refresh_rep_summary()

    def refresh_tree(self):
        t=self.tree
        sel=t.selection(); closed={i for i in t.get_children("") if not t.item(i,"open")}
        t.delete(*t.get_children(""))
        for ch in self.P["chapters"]:
            cid="ch_"+ch["id"]
            ct=next((c["total"] for c in self.C["chapters"] if c["id"]==ch["id"]),0)
            t.insert("", "end", iid=cid, text=ch["nombre"],
                     values=("","","","",money(ct)),tags=("cap",),open=(cid not in closed))
            for it in ch["items"]:
                r=self.C["items"].get(it["id"])
                if not r: continue
                t.insert(cid,"end",iid="it_"+it["id"],text=it["desc"],
                         values=(it["unidad"],it["cantidad"],it.get("desp",0),money(r["pu"]),money(r["tot"])))
        if sel and t.exists(sel[0]): t.selection_set(sel[0]); t.see(sel[0])

    def refresh_totals(self):
        a=self.C["agg"]; C=self.C
        txt=(f"Materiales {money(a['mat'])}   ·   MO {money(a['mo'])}   ·   Equipo {money(a['eq'])}   ·   "
             f"Herramientas {money(a['her'])}\n"
             f"Costo directo {money(a['cd'])}   ·   AIU ({C['aiu_pct']:.1f}%) {money(a['aiu'])}   ·   "
             f"Subtotal {money(a['sub'])}\n")
        if C["isv"]>0: txt+=f"ISV ({SETTINGS['isv_tasa']:.0f}%) {money(C['isv'])}   ·   "
        txt+=f"TOTAL {money(C['grand'])}"
        if C["per_m2"]: txt+=f"   ·   Costo/m² {money(C['per_m2'])}"
        self.tot_lbl.config(text=txt)
        self.warn_txt.configure(state="normal"); self.warn_txt.delete("1.0","end")
        self.warn_txt.insert("end","\n".join("• "+w for w in C["warns"]) or "Sin avisos.")
        self.warn_txt.configure(state="disabled")

    # ---------- proyecto ----------
    def new_project(self):
        self.push_undo(); self.P=self.blank_project(); self.reload_project_ui(); self.mark_dirty()
        self.status("Proyecto nuevo.")
    def open_project(self):
        d=OpenDialog(self); self.root.wait_window(d)
        if not d.result: return
        p=load_json(os.path.join(paths()["projects"],d.result+".json"),None)
        if p: self.push_undo(); self.P=p; self.reload_project_ui(); self.recompute(); self.status("Proyecto abierto.")
    def save_project(self):
        if not self.P: return
        pid=re.sub(r"[^\w-]","",self.P.get("id") or uid()); self.P["id"]=pid
        save_json(os.path.join(paths()["projects"],pid+".json"),self.P)
        SETTINGS["last_project"]=pid; persist_settings()
        self.status("Guardado "+datetime.now().strftime("%H:%M:%S"))
    def dup_project(self):
        self.push_undo(); self.P["id"]=uid(); self.P["nombre"]=self.P.get("nombre","Proyecto")+" (copia)"
        self.reload_project_ui(); self.save_project()
    def del_project(self):
        if not messagebox.askyesno("Eliminar","¿Eliminar el proyecto actual del disco?"): return
        fp=os.path.join(paths()["projects"],self.P["id"]+".json")
        if os.path.exists(fp): os.remove(fp)
        self.P=self.blank_project(); self.reload_project_ui(); self.recompute()

    # ---------- Precios y red ----------
    def _build_precios(self):
        t=self.tab_precios
        fx=ttk.LabelFrame(t,text="Tipo de cambio e inflación",padding=6); fx.pack(fill="x",padx=6,pady=6)
        self.fxinfo=ttk.Label(fx,text=""); self.fxinfo.grid(row=0,column=0,columnspan=6,sticky="w")
        ttk.Button(fx,text="Actualizar TC en línea",command=self.refresh_fx).grid(row=1,column=0,sticky="w",pady=4)
        ttk.Button(fx,text="Actualizar inflación (Banco Mundial)",command=self.refresh_infl).grid(row=1,column=1,sticky="w",padx=6)
        ttk.Label(fx,text="TC manual:").grid(row=2,column=0,sticky="e")
        self.fx_manual=ttk.Entry(fx,width=10); self.fx_manual.grid(row=2,column=1,sticky="w")
        ttk.Button(fx,text="Fijar",command=self.set_fx_manual).grid(row=2,column=2,sticky="w")
        ttk.Label(fx,text="Inflación % manual:").grid(row=2,column=3,sticky="e")
        self.infl_manual=ttk.Entry(fx,width=8); self.infl_manual.grid(row=2,column=4,sticky="w")
        ttk.Button(fx,text="Fijar",command=self.set_infl_manual).grid(row=2,column=5,sticky="w")
        self.aj_infl=tk.BooleanVar(value=bool(SETTINGS.get("ajustar_inflacion")))
        ttk.Checkbutton(fx,text="Ajustar precios base por inflación",variable=self.aj_infl,
                        command=self.toggle_aj_infl).grid(row=3,column=0,columnspan=3,sticky="w")
        bar=ttk.Frame(t,padding=(6,0)); bar.pack(fill="x")
        ttk.Label(bar,text="Filtro:").pack(side="left")
        self.pfilter=ttk.Entry(bar,width=28); self.pfilter.pack(side="left",padx=4)
        self.pfilter.bind("<KeyRelease>",lambda e:self.refresh_catalog())
        ttk.Button(bar,text="Buscar en red (selección)",command=self.search_selected).pack(side="left",padx=6)
        ttk.Button(bar,text="Buscar TODO (lento)",command=self.search_all).pack(side="left")
        ttk.Button(bar,text="Cancelar sondeo",command=self.cancel_job).pack(side="left",padx=6)
        ttk.Button(bar,text="Editar precio",command=self.edit_price).pack(side="left")
        ttk.Button(bar,text="Fuente URL",command=self.set_source).pack(side="left",padx=4)
        ttk.Button(bar,text="Historial",command=self.show_history).pack(side="left")
        self.job_lbl=ttk.Label(bar,text=""); self.job_lbl.pack(side="left",padx=8)
        mid=ttk.Frame(t); mid.pack(fill="both",expand=True,padx=6,pady=6)
        cols=("cat","unidad","base","efec","fuente","fecha")
        self.ptree=ttk.Treeview(mid,columns=cols,show="tree headings",selectmode="extended",height=12)
        self.ptree.heading("#0",text="Insumo"); self.ptree.column("#0",width=330,anchor="w")
        for c,w,a in (("cat",150,"w"),("unidad",60,"center"),("base",90,"e"),("efec",100,"e"),
                      ("fuente",200,"w"),("fecha",90,"center")):
            self.ptree.heading(c,text=c.capitalize()); self.ptree.column(c,width=w,anchor=a)
        ys=ttk.Scrollbar(mid,orient="vertical",command=self.ptree.yview)
        self.ptree.configure(yscrollcommand=ys.set)
        self.ptree.pack(side="left",fill="both",expand=True); ys.pack(side="left",fill="y")
        self.ptree.bind("<Double-1>",lambda e:self.edit_price())
        cf=ttk.LabelFrame(t,text="Candidatos encontrados (doble clic o Aplicar)",padding=6)
        cf.pack(fill="x",padx=6,pady=(0,4))
        cols2=("insumo","precio","moneda","conf","rango","fuente","evidencia")
        self.ctree=ttk.Treeview(cf,columns=cols2,show="headings",height=6)
        for c,w,a in (("insumo",200,"w"),("precio",90,"e"),("moneda",60,"center"),("conf",50,"center"),
                      ("rango",70,"center"),("fuente",140,"w"),("evidencia",420,"w")):
            self.ctree.heading(c,text=c.capitalize()); self.ctree.column(c,width=w,anchor=a)
        self.ctree.pack(fill="x")
        self.ctree.bind("<Double-1>",lambda e:self.apply_candidate())
        ttk.Button(cf,text="Aplicar candidato seleccionado",command=self.apply_candidate).pack(anchor="e",pady=4)
        lf=ttk.LabelFrame(t,text="Bitácora de red",padding=4); lf.pack(fill="x",padx=6,pady=(0,6))
        self.netlog=tk.Text(lf,height=6,wrap="none"); self.netlog.pack(fill="x")
        self.netlog.configure(state="disabled")
        self.refresh_catalog()

    def refresh_catalog(self):
        self.catrows=catalog_view()
        fx=SETTINGS["fx"]; infl=SETTINGS["infl"]
        self.fxinfo.config(text=f"USD/HNL: {fx['valor']} ({fx['fuente']}, {fx['fecha']})   ·   "
                                f"Inflación HN: {infl['valor']}% ({infl['fuente']}"
                                + (f", {infl.get('anio')}" if infl.get('anio') else "")+")")
        self.fx_manual.delete(0,"end"); self.fx_manual.insert(0,str(fx["valor"]))
        self.infl_manual.delete(0,"end"); self.infl_manual.insert(0,str(infl["valor"]))
        self.update_fx_label()
        f=norm(self.pfilter.get()) if hasattr(self,"pfilter") else ""
        self.ptree.delete(*self.ptree.get_children(""))
        for c in self.catrows:
            if f and f not in norm(c["nombre"]+" "+c["cat"]+" "+c["aliases"]): continue
            self.ptree.insert("", "end", iid=c["id"], text=c["nombre"],
                              values=(c["cat"],c["unidad"],money(c["base"]),
                                      money(c["efec"])+(" *" if c["aj"] else ""),c["fuente"],c["fecha"]))

    def _busy(self):
        if self.job and self.job["status"]=="corriendo":
            messagebox.showinfo("Sondeo en curso","Espere a que termine o cancélelo."); return True
        return False

    def search_selected(self):
        ids=list(self.ptree.selection())
        if not ids: messagebox.showinfo("Seleccione insumos","Seleccione uno o más insumos en la tabla."); return
        self._start_prices(ids)
    def search_all(self):
        if not messagebox.askyesno("Buscar todo","Se sondearán todos los insumos. Puede tardar varios minutos. ¿Continuar?"): return
        self._start_prices([c["id"] for c in CATALOG])
    def _start_prices(self,ids):
        if self._busy(): return
        self._log_idx=0; self._cand_n=-1; self.cand_map={}
        self.netlog.configure(state="normal"); self.netlog.delete("1.0","end"); self.netlog.configure(state="disabled")
        self.ctree.delete(*self.ctree.get_children(""))
        self.job=job_prices(ids); self.status("Sondeo de precios iniciado…")

    def refresh_fx(self):
        if self._busy(): return
        self._log_idx=0; self.job=job_fx()
    def refresh_infl(self):
        if self._busy(): return
        self._log_idx=0; self.job=job_infl()
    def cancel_job(self):
        if self.job: self.job["cancel"]=True; self.status("Cancelando sondeo…")

    def _poll_job(self):
        j=self.job
        if j:
            self.netlog.configure(state="normal")
            while self._log_idx < len(j["log"]):
                self.netlog.insert("end",j["log"][self._log_idx]+"\n"); self._log_idx+=1
            self.netlog.see("end"); self.netlog.configure(state="disabled")
            self.job_lbl.config(text=f"{j['kind']}: {j['done']}/{j['total']} ({j['status']})")
            if j["kind"]=="precios":
                n=sum(len(v) for v in j["results"].values())
                if n!=self._cand_n: self._cand_n=n; self.render_candidates(j["results"])
            if j["status"]!="corriendo":
                self.job=None; self.job_lbl.config(text="")
                self.refresh_catalog(); self.recompute(); self.refresh_rates()
                self.status("Sondeo finalizado.")
        self.root.after(300,self._poll_job)

    def render_candidates(self,results):
        self.ctree.delete(*self.ctree.get_children("")); self.cand_map={}
        i=0
        for iid,cs in results.items():
            name=CAT_BY_ID.get(iid,{}).get("nombre",iid)
            for cd in cs:
                rid=f"c{i}"; i+=1
                self.cand_map[rid]=(iid,cd)
                host=urllib.parse.urlparse(cd["url"]).netloc
                self.ctree.insert("", "end", iid=rid,
                    values=(name,money(cd["precio"]),cd["moneda"],cd["score"],
                            "ok" if cd["rango"] else "⚠ rango",host,cd["contexto"]))

    def apply_candidate(self):
        s=self.ctree.selection()
        if not s: return
        iid,cd=self.cand_map[s[0]]
        apply_price(iid,cd["precio"],"Red: "+urllib.parse.urlparse(cd["url"]).netloc,cd["url"],cd["contexto"])
        self.refresh_catalog(); self.recompute(); self.refresh_rates()
        messagebox.showinfo("Precio aplicado",f"{CAT_BY_ID[iid]['nombre']}: {money(cd['precio'])}")

    def edit_price(self):
        s=self.ptree.selection()
        if not s: return
        iid=s[0]; c=CAT_BY_ID[iid]
        cur=effective_prices()[iid]["p"]
        v=simpledialog.askstring("Editar precio",f"{c['nombre']} ({c['unidad']})\nNuevo precio en L:",
                                 initialvalue=str(cur),parent=self.root)
        if v is None: return
        n=parse_num(v)
        if not n: messagebox.showerror("Valor inválido","Precio inválido."); return
        apply_price(iid,n,"Manual")
        self.refresh_catalog(); self.recompute(); self.refresh_rates()

    def set_source(self):
        s=self.ptree.selection()
        if not s: return
        iid=s[0]; c=CAT_BY_ID[iid]
        cur=OVERRIDES.get(iid,{}).get("url","")
        u=simpledialog.askstring("Fuente URL",f"Página del proveedor para:\n{c['nombre']}",
                                 initialvalue=cur or "https://",parent=self.root)
        if u is None: return
        OVERRIDES.setdefault(iid,{})["url"]=u.strip(); persist_prices(); self.refresh_catalog()

    def show_history(self):
        s=self.ptree.selection()
        if not s: return
        iid=s[0]
        hs=[h for h in HISTORY if h["insumo"]==iid][-12:]
        txt="\n".join(f"{h['fecha']}   {money(h['precio'])}   {h['fuente']}" for h in hs) or "Sin registros."
        messagebox.showinfo("Historial — "+CAT_BY_ID[iid]["nombre"],txt)

    def set_fx_manual(self):
        v=parse_num(self.fx_manual.get())
        if not v: return
        SETTINGS["fx"]={"valor":v,"fecha":TODAY(),"fuente":"Manual"}; persist_settings()
        self.refresh_catalog(); self.recompute()
    def set_infl_manual(self):
        v=parse_num(self.infl_manual.get())
        if v is None: return
        SETTINGS["infl"]={"valor":v,"anio":SETTINGS["infl"].get("anio",date.today().year),"fuente":"Manual"}
        persist_settings(); self.refresh_catalog(); self.recompute()
    def toggle_aj_infl(self):
        SETTINGS["ajustar_inflacion"]=bool(self.aj_infl.get()); persist_settings()
        self.refresh_catalog(); self.recompute()

    # ---------- Calculadoras ----------
    def _build_calc(self):
        t=self.tab_calc
        bar=ttk.Frame(t,padding=6); bar.pack(fill="x")
        ttk.Label(bar,text="Operación:").pack(side="left")
        self.calc_cb=ttk.Combobox(bar,state="readonly",width=46,values=[o["nombre"] for o in CALC_OPS])
        self.calc_cb.pack(side="left",padx=6); self.calc_cb.current(0)
        self.calc_cb.bind("<<ComboboxSelected>>",lambda e:self.calc_form())
        ttk.Button(bar,text="Calcular",command=self.run_calc_ui).pack(side="left",padx=6)
        self.calc_form_f=ttk.LabelFrame(t,text="Parámetros",padding=6); self.calc_form_f.pack(fill="x",padx=6)
        res=ttk.Frame(t); res.pack(fill="both",expand=True,padx=6,pady=6)
        self.calc_res=ttk.Treeview(res,columns=("v",),show="headings",height=8)
        self.calc_res.heading("v",text="Resultado"); self.calc_res.column("v",width=500,anchor="w")
        self.calc_res.pack(side="left",fill="both",expand=True)
        bf=ttk.Frame(t,padding=6); bf.pack(fill="x")
        ttk.Label(bf,text="Capítulo destino:").pack(side="left")
        self.calc_ch=ttk.Combobox(bf,state="readonly",width=22); self.calc_ch.pack(side="left",padx=6)
        ttk.Button(bf,text="Agregar ítems al presupuesto",command=self.add_calc_items).pack(side="left")
        self.calc_form()

    def _param_form(self,frame,ops,op,store):
        for w in frame.winfo_children(): w.destroy()
        store.clear()
        o=next(x for x in ops if x["op"]==op)
        for i,p in enumerate(o["params"]):
            ttk.Label(frame,text=p["l"]).grid(row=i,column=0,sticky="w",padx=4,pady=2)
            if p["t"]=="sel":
                w=ttk.Combobox(frame,state="readonly",width=12,values=p["opts"]); w.set(p["d"])
            else:
                w=ttk.Entry(frame,width=12); w.insert(0,str(p["d"]))
            w.grid(row=i,column=1,sticky="w"); store[p["k"]]=w

    def calc_form(self):
        self._param_form(self.calc_form_f,CALC_OPS,CALC_OPS[self.calc_cb.current()]["op"],self.calc_widgets)

    def run_calc_ui(self):
        op=CALC_OPS[self.calc_cb.current()]["op"]
        pa={k:w.get() for k,w in self.calc_widgets.items()}
        r=run_calc(op,pa); self.calc_items=r["items"]
        self.calc_res.delete(*self.calc_res.get_children(""))
        for a,b in r["rows"]: self.calc_res.insert("", "end", values=(f"{a}: {b}",))
        for it in self.calc_items:
            self.calc_res.insert("", "end", values=(f"→ {it['desc']} — {it['cantidad']} {it['unidad']}",))
        self.calc_ch["values"]=[c["nombre"] for c in self.P["chapters"]]
        if self.P["chapters"]: self.calc_ch.current(0)

    def add_calc_items(self):
        if not self.calc_items: return
        if not self.P["chapters"]:
            self.P["chapters"].append({"id":uid(),"nombre":"1. General","items":[]})
        ci=self.calc_ch.current(); ci=ci if ci>=0 else 0
        self.push_undo(); self.P["chapters"][ci]["items"].extend(self.calc_items)
        self.refresh_chapter_controls(); self.mark_dirty(); self.nb.select(self.tab_presup)
        self.status(f"{len(self.calc_items)} ítems agregados.")

    # ---------- Generadores ----------
    def _build_gen(self):
        t=self.tab_gen
        bar=ttk.Frame(t,padding=6); bar.pack(fill="x")
        ttk.Label(bar,text="Tipo:").pack(side="left")
        self.gen_cb=ttk.Combobox(bar,state="readonly",width=46,values=[o["nombre"] for o in GEN_OPS])
        self.gen_cb.pack(side="left",padx=6); self.gen_cb.current(0)
        self.gen_cb.bind("<<ComboboxSelected>>",lambda e:self.gen_form())
        ttk.Button(bar,text="Generar vista previa",command=self.run_gen_ui).pack(side="left",padx=6)
        self.gen_form_f=ttk.LabelFrame(t,text="Parámetros",padding=6); self.gen_form_f.pack(fill="x",padx=6)
        self.gen_res=ttk.Treeview(t,columns=("n",),show="tree headings",height=10)
        self.gen_res.heading("#0",text="Capítulo"); self.gen_res.heading("n",text="Ítems")
        self.gen_res.column("#0",width=420); self.gen_res.column("n",width=80,anchor="center")
        self.gen_res.pack(fill="both",expand=True,padx=6,pady=6)
        bf=ttk.Frame(t,padding=6); bf.pack(fill="x")
        ttk.Button(bf,text="Añadir al proyecto actual",command=lambda:self.apply_gen("add")).pack(side="left")
        ttk.Button(bf,text="Reemplazar todo el proyecto",command=lambda:self.apply_gen("replace")).pack(side="left",padx=8)
        self.gen_lbl=ttk.Label(bf,text=""); self.gen_lbl.pack(side="left",padx=10)
        self.gen_form()

    def gen_form(self):
        self._param_form(self.gen_form_f,GEN_OPS,GEN_OPS[self.gen_cb.current()]["op"],self.gen_widgets)

    def run_gen_ui(self):
        op=GEN_OPS[self.gen_cb.current()]["op"]
        pa={k:w.get() for k,w in self.gen_widgets.items()}
        self.gen_pre=run_gen(op,pa)
        self.gen_res.delete(*self.gen_res.get_children(""))
        for ch in self.gen_pre["chapters"]:
            cid=self.gen_res.insert("", "end", text=ch["nombre"], values=(len(ch["items"]),), open=False)
            for it in ch["items"]:
                self.gen_res.insert(cid,"end",text=f"  {it['desc']} — {it['cantidad']} {it['unidad']}",values=("",))
        self.gen_lbl.config(text=self.gen_pre["resumen"])

    def apply_gen(self,mode):
        if not self.gen_pre: return
        self.push_undo()
        if mode=="replace":
            self.P["chapters"]=self.gen_pre["chapters"]
            pa={k:w.get() for k,w in self.gen_widgets.items()}
            if pa.get("ancho") and pa.get("largo"):
                self.P["area"]=(parse_num(pa["ancho"]) or 0)*(parse_num(pa["largo"]) or 0)
            elif pa.get("area"): self.P["area"]=parse_num(pa["area"]) or 0
        else:
            self.P["chapters"].extend(self.gen_pre["chapters"])
        self.reload_project_ui(); self.mark_dirty(); self.nb.select(self.tab_presup)
        self.status("Generador aplicado.")

    # ---------- Compras ----------
    def _build_compras(self):
        t=self.tab_compras
        bar=ttk.Frame(t,padding=6); bar.pack(fill="x")
        ttk.Button(bar,text="Exportar CSV de compras",command=lambda:self.export_csv("compras")).pack(side="left")
        self.compras_tot=ttk.Label(bar,text=""); self.compras_tot.pack(side="left",padx=12)
        mid=ttk.Frame(t); mid.pack(fill="both",expand=True,padx=6,pady=6)
        cols=("unidad","cant","qc","compra","precio","importe")
        self.ctree2=ttk.Treeview(mid,columns=cols,show="tree headings")
        self.ctree2.heading("#0",text="Insumo"); self.ctree2.column("#0",width=320,anchor="w")
        for c,w,a in (("unidad",60,"center"),("cant",90,"e"),("qc",90,"e"),("compra",160,"w"),
                      ("precio",100,"e"),("importe",120,"e")):
            self.ctree2.heading(c,text={"unidad":"Un","cant":"Cant. técnica","qc":"Comprar",
                                        "compra":"Presentación","precio":"P. unit","importe":"Importe"}[c])
            self.ctree2.column(c,width=w,anchor=a)
        ys=ttk.Scrollbar(mid,orient="vertical",command=self.ctree2.yview)
        self.ctree2.configure(yscrollcommand=ys.set)
        self.ctree2.pack(side="left",fill="both",expand=True); ys.pack(side="left",fill="y")

    def refresh_compras(self):
        if not hasattr(self,"ctree2"): return
        self.ctree2.delete(*self.ctree2.get_children(""))
        tot=0
        for r in self.C["compras"]:
            tot+=r["importe"]
            self.ctree2.insert("", "end", text=r["nombre"],
                values=(r["unidad"],r["cant"],r["qc"],r["compra"],money(r["precio"]),money(r["importe"])))
        self.compras_tot.config(text=f"Total materiales (compra redondeada): {money(tot)}")

    # ---------- Reportes ----------
    def _build_reportes(self):
        t=self.tab_rep
        bar=ttk.Frame(t,padding=6); bar.pack(fill="x")
        ttk.Button(bar,text="Reporte HTML (imprimir/PDF)",command=self.open_report).pack(side="left")
        ttk.Button(bar,text="CSV presupuesto",command=lambda:self.export_csv("presup")).pack(side="left",padx=6)
        ttk.Button(bar,text="CSV compras",command=lambda:self.export_csv("compras")).pack(side="left")
        ttk.Button(bar,text="Proyecto JSON",command=self.export_json).pack(side="left",padx=6)
        ttk.Button(bar,text="Importar CSV",command=self.import_csv).pack(side="left")
        mid=ttk.Frame(t); mid.pack(fill="both",expand=True,padx=6,pady=6)
        self.rep_tree=ttk.Treeview(mid,columns=("total","pct"),show="tree headings",height=10)
        self.rep_tree.heading("#0",text="Capítulo"); self.rep_tree.heading("total",text="Total")
        self.rep_tree.heading("pct",text="%"); self.rep_tree.column("#0",width=380)
        self.rep_tree.column("total",width=140,anchor="e"); self.rep_tree.column("pct",width=70,anchor="e")
        self.rep_tree.pack(side="left",fill="both",expand=True)
        self.pareto_lb=tk.Listbox(mid,width=52); self.pareto_lb.pack(side="left",fill="y",padx=8)

    def refresh_rep_summary(self):
        if not hasattr(self,"rep_tree"): return
        self.rep_tree.delete(*self.rep_tree.get_children(""))
        g=self.C["grand"] or 1
        for c in self.C["chapters"]:
            self.rep_tree.insert("", "end", text=c["nombre"], values=(money(c["total"]),f"{c['total']/g*100:.1f}%"))
        self.pareto_lb.delete(0,"end")
        self.pareto_lb.insert("end","Insumos críticos (80% del costo):")
        for r in self.C["pareto"]:
            self.pareto_lb.insert("end",f"  {r['nombre']} — {money(r['importe'])}")

    def export_csv(self,kind):
        self.save_project()
        name="presupuesto" if kind=="presup" else "compras"
        fp=filedialog.asksaveasfilename(defaultextension=".csv",initialfile=f"{name}_{self.P['id']}.csv",
                                        filetypes=[("CSV","*.csv")])
        if not fp: return
        txt=csv_presup(self.P,self.C) if kind=="presup" else csv_compras(self.C)
        with open(fp,"w",encoding="utf-8",newline="") as f: f.write(txt)
        self.status("CSV exportado: "+fp)

    def export_json(self):
        fp=filedialog.asksaveasfilename(defaultextension=".json",initialfile=f"proyecto_{self.P['id']}.json",
                                        filetypes=[("JSON","*.json")])
        if not fp: return
        save_json(fp,self.P); self.status("Proyecto exportado.")

    def open_report(self):
        self.save_project()
        fp=os.path.join(DATA_DIR,"reports",f"presupuesto_{self.P['id']}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.html")
        with open(fp,"w",encoding="utf-8") as f: f.write(report_html(self.P))
        webbrowser.open("file:///"+os.path.abspath(fp).replace("\\","/"))
        self.status("Reporte generado (se abre para imprimir/PDF): "+fp)

    def import_csv(self):
        fp=filedialog.askopenfilename(filetypes=[("CSV","*.csv"),("Texto","*.txt"),("Todos","*.*")])
        if not fp: return
        with open(fp,"r",encoding="utf-8-sig",errors="replace") as f: txt=f.read()
        items=import_csv_text(txt)
        if not items: messagebox.showinfo("Importar","No se reconocieron filas."); return
        self.push_undo(); self.P["chapters"].append({"id":uid(),"nombre":"Importado CSV","items":items})
        self.refresh_chapter_controls(); self.mark_dirty()
        messagebox.showinfo("Importar",f"{len(items)} ítems importados.")

    # ---------- Ajustes ----------
    def _build_ajustes(self):
        t=self.tab_aj
        g=ttk.LabelFrame(t,text="General",padding=6); g.pack(fill="x",padx=6,pady=6)
        self.s_w={}
        for i,(k,l) in enumerate((("ciudad","Ciudad"),("prestaciones","Factor prestaciones MO"),
                                  ("herramientas","Herramientas % MO"),("desp_default","Desperdicio % por defecto"),
                                  ("isv_tasa","ISV %"))):
            ttk.Label(g,text=l+":").grid(row=i,column=0,sticky="w",pady=2)
            e=ttk.Entry(g,width=14); e.grid(row=i,column=1,sticky="w"); self.s_w[k]=e
        self.s_auto=tk.BooleanVar(value=bool(SETTINGS.get("auto_aplicar")))
        ttk.Checkbutton(g,text="Aplicar automáticamente candidatos de alta confianza",
                        variable=self.s_auto).grid(row=5,column=0,columnspan=2,sticky="w",pady=4)
        ttk.Button(g,text="Guardar ajustes",command=self.save_settings).grid(row=6,column=0,sticky="w",pady=4)
        d=ttk.LabelFrame(t,text="Dominios priorizados en búsquedas (uno por línea)",padding=6)
        d.pack(fill="x",padx=6,pady=6)
        self.s_doms=tk.Text(d,height=4,width=50); self.s_doms.pack(fill="x")
        r=ttk.LabelFrame(t,text="Jornales y equipo (L/día o L/hora)",padding=6); r.pack(fill="both",expand=True,padx=6,pady=6)
        self.rates=ttk.Treeview(r,columns=("unidad","precio"),show="tree headings",height=8)
        self.rates.heading("#0",text="Recurso"); self.rates.heading("unidad",text="Unidad")
        self.rates.heading("precio",text="Precio (L)")
        self.rates.column("#0",width=340); self.rates.column("unidad",width=80,anchor="center")
        self.rates.column("precio",width=110,anchor="e")
        self.rates.pack(side="left",fill="both",expand=True)
        ttk.Button(r,text="Editar precio seleccionado",command=self.edit_rate).pack(side="left",padx=8,anchor="n")
        b=ttk.LabelFrame(t,text="Datos y respaldo",padding=6); b.pack(fill="x",padx=6,pady=6)
        ttk.Label(b,text=f"Carpeta de datos: {DATA_DIR}").pack(anchor="w")
        bf=ttk.Frame(b); bf.pack(fill="x",pady=4)
        ttk.Button(bf,text="Crear respaldo .zip",command=self.backup).pack(side="left")
        ttk.Button(bf,text="Restaurar respaldo",command=self.restore).pack(side="left",padx=6)
        ttk.Button(bf,text="Salir",command=self.on_close).pack(side="right")
        self.load_settings_ui(); self.refresh_rates()

    def load_settings_ui(self):
        for k,w in self.s_w.items():
            w.delete(0,"end"); w.insert(0,str(SETTINGS.get(k,"")))
        self.s_auto.set(bool(SETTINGS.get("auto_aplicar")))
        self.s_doms.delete("1.0","end"); self.s_doms.insert("end","\n".join(SETTINGS.get("dominios",[])))
        self.aj_infl.set(bool(SETTINGS.get("ajustar_inflacion")))

    def save_settings(self):
        for k,w in self.s_w.items():
            v=w.get().strip()
            SETTINGS[k]=v if k=="ciudad" else (parse_num(v) if parse_num(v) is not None else SETTINGS[k])
        SETTINGS["auto_aplicar"]=bool(self.s_auto.get())
        SETTINGS["dominios"]=[x.strip() for x in self.s_doms.get("1.0","end").splitlines() if x.strip()]
        persist_settings(); self.recompute(); self.refresh_catalog()
        messagebox.showinfo("Ajustes","Ajustes guardados.")

    def refresh_rates(self):
        if not hasattr(self,"rates"): return
        pr=effective_prices()
        self.rates.delete(*self.rates.get_children(""))
        for c in CATALOG:
            if c["cat"] in ("Mano de obra","Equipo y transporte"):
                self.rates.insert("", "end", iid=c["id"], text=c["nombre"],
                                  values=(c["unidad"],f"{pr[c['id']]['p']:,.2f}"))

    def edit_rate(self):
        s=self.rates.selection()
        if not s: return
        iid=s[0]; cur=effective_prices()[iid]["p"]
        v=simpledialog.askstring("Editar precio",CAT_BY_ID[iid]["nombre"]+"\nNuevo precio en L:",
                                 initialvalue=str(cur),parent=self.root)
        if v is None: return
        n=parse_num(v)
        if not n: messagebox.showerror("Valor inválido","Precio inválido."); return
        apply_price(iid,n,"Manual (Ajustes)")
        self.refresh_rates(); self.refresh_catalog(); self.recompute()

    def backup(self):
        fp=filedialog.asksaveasfilename(defaultextension=".zip",
            initialfile=f"respaldo_QTO_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip",
            filetypes=[("ZIP","*.zip")])
        if not fp: return
        self.save_project(); make_backup(fp); self.status("Respaldo creado: "+fp)
        messagebox.showinfo("Respaldo","Respaldo creado.")

    def restore(self):
        fp=filedialog.askopenfilename(filetypes=[("ZIP","*.zip")])
        if not fp: return
        if not messagebox.askyesno("Restaurar","Esto reemplaza ajustes, precios y proyectos. ¿Continuar?"): return
        with open(fp,"rb") as f: restore_backup(f.read())
        self.load_settings_ui(); self.refresh_rates(); self.refresh_catalog()
        self.load_last_or_new(); self.status("Respaldo restaurado.")

    # ---------- Ayuda ----------
    def _build_ayuda(self):
        txt=tk.Text(self.tab_ayuda,wrap="word",padx=10,pady=10)
        txt.pack(fill="both",expand=True)
        txt.insert("end",
"UNIDADES USADAS EN HONDURAS\n"
"  Vara = 0.8359 m (1 m ≈ 1.196 varas)\n"
"  Quintal (qq) = 100 lb = 45.36 kg\n"
"  Saco de cemento = 42.5 kg\n"
"  Pie tablar (pt) = 1\" × 12\" × 1' de madera\n"
"  Bloque estándar 15×20×40 cm (6\") · 12.5 bloques/m²\n"
"  Galón = 3.785 L\n\n"
"CÓMO SE CALCULA CADA PRECIO UNITARIO (APU)\n"
"  Materiales: cantidades por unidad × precio efectivo × (1 + desperdicio%).\n"
"  Mano de obra: Σ(jornal × cuadrilla) ÷ rendimiento diario × factor de prestaciones.\n"
"  Equipo: alquiler por unidad de ítem.\n"
"  Herramientas: % de la mano de obra.\n"
"  Costo directo = materiales + MO + equipo + herramientas. Luego se aplica AIU.\n"
"  ISV: 15% en Honduras; configurable como incluido, agregado o no aplicado.\n\n"
"PRECIOS Y RED\n"
"  Los precios base son referenciales (dic-2026) y totalmente editables.\n"
"  «Buscar en red» consulta buscadores públicos y páginas de proveedores; extrae montos\n"
"  en L/$ con su contexto y los propone como candidatos. Usted confirma.\n"
"  Puede fijar una URL de proveedor por insumo (botón «Fuente») para sondeos directos.\n"
"  El tipo de cambio se obtiene de dos APIs públicas; la inflación de Honduras del\n"
"  Banco Mundial se usa para envejecer precios base antiguos.\n"
"  Verifique siempre con cotización formal del proveedor.\n\n"
"EMPACQUETADO COMO .EXE\n"
"  pip install pyinstaller\n"
"  pyinstaller --onefile --noconsole --name QTO-Honduras qto_honduras.py\n"
"  Tkinter se incluye automáticamente; no se necesita ninguna otra dependencia.\n"
"  Los datos quedan en la carpeta QTO_datos junto al ejecutable (portable).\n\n"
f"{APP_NAME} v{VERSION} · Datos: {DATA_DIR}\n")
        txt.configure(state="disabled")

    # ---------- cierre ----------
    def on_close(self):
        try:
            if self.job: self.job["cancel"]=True
            self.save_project(); persist_settings(); persist_prices()
        except Exception: pass
        self.root.destroy()

# ----------------------------------------------------------------------
# Arranque
# ----------------------------------------------------------------------
def main():
    global DATA_DIR, LOG
    ap=argparse.ArgumentParser(description=f"{APP_NAME} v{VERSION}")
    ap.add_argument("--data-dir",default=None)
    ap.add_argument("--version",action="store_true")
    args=ap.parse_args()
    if args.version:
        cprint(f"{APP_NAME} {VERSION}"); return
    DATA_DIR=resolve_data_dir(args.data_dir)
    try:
        LOG=logging.getLogger("qto"); LOG.setLevel(logging.INFO)
        fh=logging.FileHandler(os.path.join(DATA_DIR,"qto.log"),encoding="utf-8")
        fh.setFormatter(logging.Formatter("%(asctime)s %(message)s")); LOG.addHandler(fh)
    except Exception: LOG=None
    load_state()
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception: pass
    root=tk.Tk()
    try:
        style=ttk.Style()
        if "vista" in style.theme_names(): style.theme_use("vista")
    except Exception: pass
    App(root)
    cprint(f"{APP_NAME} v{VERSION} · datos en {DATA_DIR}")
    root.mainloop()

if __name__=="__main__":
    main()
