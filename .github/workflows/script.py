# -*- coding: utf-8 -*-
"""
ProjectDesk — Gantt scheduling, resources, costs, baselines, earned value.
Native desktop app (Tkinter). Standard library only; fpdf2 optional for PDF.

RUN:
    python projectdesk.py
BUILD EXE (Windows):
    pip install pyinstaller fpdf2
    pyinstaller --onefile --noconsole --name ProjectDesk projectdesk.py
    (Tkinter is bundled automatically. fpdf2 is pure-python and is picked up
     by PyInstaller when installed; without it the built-in PDF writer is used.)
FLAGS:
    --data-dir PATH   --version   [file.pdesk|.json|.xml|.csv]
DATA:
    ProjectDesk_data next to the exe/script (portable); falls back to %APPDATA%.
NETWORK (all optional, cached, offline-safe):
    - Public holidays by country/year (date.nager.at) -> working calendar
    - FX rates (open.er-api.com, jsDelivr fallback) -> currency display
    - Import project from URL (JSON / MS Project XML / CSV)
    - POST project JSON to a webhook URL
INTEROP:
    MS Project XML (MSPDI) import/export, CSV import/export, PDF report.
"""
import os, sys, io, re, csv, json, math, time, uuid, gzip, zlib, ssl, queue, copy
import zipfile, logging, argparse, threading, traceback
import urllib.request, urllib.parse, urllib.error
from datetime import datetime, date, timedelta
from bisect import bisect_left, bisect_right
from collections import deque
import xml.etree.ElementTree as ET
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
from tkinter import font as tkfont

APP_NAME = "ProjectDesk"
VERSION  = "1.0.1"
UA       = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) ProjectDesk/1.0"
SSL_CTX  = ssl.create_default_context()
TODAY    = lambda: date.today().isoformat()
NOW_ISO  = lambda: datetime.now().strftime("%Y-%m-%d %H:%M")

BAR_NORMAL   = "#3f6fb5"; BAR_CRIT = "#c93b3b"; BAR_SUM = "#2b2b2b"
BAR_BASE     = "#9a9a9a"; BAR_PROG = "#1d3f6e"; BAR_MANUAL = "#6b5b95"
LINK_COLOR   = "#7a7a7a"; LINK_CRIT = "#c93b3b"
WEEKEND_BG   = "#efefef"; HOLIDAY_BG = "#fdf3d0"; GRID = "#dcdcdc"
TODAY_LINE   = "#d0342c"; STATUS_LINE = "#1e7d32"; SEL_BG = "#dbe7f5"
CURVE_PV     = "#3f6fb5"; CURVE_EV = "#1e7d32"; CURVE_AC = "#c93b3b"

# ---------------------------------------------------------------- persistence
def base_dir():
    if getattr(sys, "frozen", False): return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

def resolve_data_dir(cli=None):
    d = os.path.abspath(cli) if cli else os.path.join(base_dir(), "ProjectDesk_data")
    try:
        os.makedirs(d, exist_ok=True)
        t = os.path.join(d, ".w")
        with open(t, "w", encoding="utf-8") as f: f.write("ok")
        os.remove(t)
    except Exception:
        root = os.environ.get("APPDATA") or os.path.expanduser("~")
        d = os.path.join(root, "ProjectDesk")
    for sub in ("projects", "cache", "reports", "backups"):
        os.makedirs(os.path.join(d, sub), exist_ok=True)
    return d

DATA_DIR = None; LOG = None
def log(*a):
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

DEFAULT_SETTINGS = {
    "display_currency": "HNL", "date_fmt": "%d/%m/%Y", "autosave_sec": 45,
    "critical_slack": 0.0, "default_link": "FS", "default_duration": 1.0,
    "level_within_float": True, "country": "HN", "view": "Entry",
    "fx": {"rates": {"USD": 1.0, "HNL": 26.30, "EUR": 0.92},
           "date": "2026-12-01", "source": "Built-in reference"},
    "recent": [], "last_project": None,
    "pdf": {"table": True, "gantt": True, "resources": True, "ev": True,
            "warns": True, "paper": "A4"},
}
SETTINGS = {}

def load_settings():
    global SETTINGS
    SETTINGS = copy.deepcopy(DEFAULT_SETTINGS)
    SETTINGS.update(load_json(os.path.join(DATA_DIR, "settings.json"), {}))

def persist_settings():
    save_json(os.path.join(DATA_DIR, "settings.json"), SETTINGS)

# ---------------------------------------------------------------- small utils
def dparse(s):
    if not s: return None
    if isinstance(s, date): return s
    s = str(s).strip()[:10]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try: return datetime.strptime(s, fmt).date()
        except Exception: pass
    return None

def dstr(d):
    if not d: return ""
    if isinstance(d, str): d = dparse(d)
    if not d: return ""
    try: return d.strftime(SETTINGS.get("date_fmt", "%d/%m/%Y"))
    except Exception: return d.isoformat()

def pnum(s, default=None):
    try:
        t = str(s).strip().replace(" ", "")
        if "," in t and "." in t:
            t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
        elif "," in t:
            p = t.split(",")
            t = t.replace(",", ".") if len(p) == 2 and len(p[-1]) != 3 else t.replace(",", "")
        return float(t)
    except Exception: return default

def dur_parse(s, week=5):
    if s is None: return None
    t = str(s).strip().lower().replace(",", ".")
    m = re.match(r"^(\d+(?:\.\d+)?)\s*(w|weeks?|sem)?", t)
    if not m: return None
    v = float(m.group(1))
    if m.group(2): v *= max(1, week)
    return v

def dur_str(d):
    return f"{float(d):g}d"

def lag_str(l):
    l = float(l)
    return "" if l == 0 else f"{l:+g}d"

def pred_str(pr, id_map):
    pid = id_map.get(pr["uid"], "?")
    t = pr.get("type", "FS"); l = pr.get("lag", 0)
    s = str(pid)
    if t != "FS": s += t
    if l: s += lag_str(l)
    return s

def parse_pred_token(tok, id_to_uid):
    m = re.match(r"^\s*(\d+)\s*(FS|SS|FF|SF)?\s*([+-]?\d+(?:\.\d+)?)?\s*d?\s*$", tok, re.I)
    if not m: return None
    uid = id_to_uid.get(int(m.group(1)))
    if uid is None: return None
    return {"uid": uid, "type": (m.group(2) or "FS").upper(), "lag": float(m.group(3) or 0)}

def easter(y):
    a=y%19; b=y//100; c=y%100; d=b//4; e=b%4; f=(b+8)//25; g=(b-f+1)//3
    h=(19*a+b-d-g+15)%30; i=c//4; k=c%4; l=(32+2*e+2*i-h-k)%7
    m=(a+11*h+22*l)//451; mo=(h+l-7*m+114)//31; da=((h+l-7*m+114)%31)+1
    return date(y, mo, da)

def hn_holidays(y):
    out = [(date(y,1,1),"Año Nuevo"), (date(y,4,14),"Día de las Américas"),
           (date(y,5,1),"Día del Trabajo"), (date(y,9,15),"Independencia"),
           (date(y,10,3),"Día del Soldado"), (date(y,10,21),"Fuerzas Armadas"),
           (date(y,12,25),"Navidad")]
    e = easter(y)
    out += [(e-timedelta(days=3),"Jueves Santo"), (e-timedelta(days=2),"Viernes Santo"),
            (e-timedelta(days=1),"Sábado de Gloria")]
    return out

COUNTRIES_FALLBACK = [
    ("HN","Honduras"),("US","United States"),("MX","Mexico"),("GT","Guatemala"),
    ("SV","El Salvador"),("NI","Nicaragua"),("CR","Costa Rica"),("PA","Panama"),
    ("CO","Colombia"),("ES","Spain"),("CA","Canada"),("GB","United Kingdom"),
    ("DE","Germany"),("FR","France"),("IT","Italy"),("PT","Portugal"),
    ("BR","Brazil"),("AR","Argentina"),("CL","Chile"),("PE","Peru"),
    ("EC","Ecuador"),("DO","Dominican Republic"),("NL","Netherlands"),
]

def new_uid(P):
    P["seq"] = int(P.get("seq", 0)) + 1
    return P["seq"]

def mk_task(P, name, dur=1.0, level=1, preds=None, pct=0.0):
    return {"uid": new_uid(P), "name": name, "level": int(level),
            "duration": float(dur), "manual": False, "manual_start": None,
            "constraint": {"type": "ASAP", "date": None}, "deadline": None,
            "preds": list(preds or []), "pct": float(pct),
            "actual_start": None, "actual_finish": None, "actual_cost": None,
            "fixed_cost": 0.0, "notes": "", "priority": 500, "level_floor": None}

def mk_res(P, name, rtype="work", rate=0.0, max_units=100.0, group="", label="", cost_use=0.0):
    return {"uid": new_uid(P), "name": name, "type": rtype, "std_rate": float(rate),
            "ovt_rate": 0.0, "cost_use": float(cost_use), "max_units": float(max_units),
            "group": group, "label": label}

def mk_asg(P, task_uid, res_uid, units=100.0, work=None, cost=None):
    return {"uid": new_uid(P), "task": task_uid, "res": res_uid,
            "units": float(units), "work": work, "cost": cost}

def blank_project():
    return {"id": uuid.uuid4().hex[:10], "name": "Untitled project", "manager": "",
            "description": "", "start": TODAY(), "status_date": TODAY(),
            "hours_per_day": 8.0, "workweek": [0,1,2,3,4], "holidays": [],
            "currency": "HNL", "tasks": [], "resources": [], "assignments": [],
            "baseline": None, "seq": 0}

LINK_TYPES = ("FS", "SS", "FF", "SF")
CONSTRAINTS = ("ASAP", "SNET", "SNLT", "FNET", "FNLT", "MSO", "MFO")

def normalize_project(P):
    if not isinstance(P, dict): P = {}
    b = blank_project()
    for k, v in b.items(): P.setdefault(k, v)
    for k in ("tasks", "resources", "assignments"):
        if not isinstance(P.get(k), list): P[k] = []
    seq = int(pnum(P.get("seq"), 0) or 0)
    # ---- tasks
    seen = set(); clean = []
    for t in P["tasks"]:
        if not isinstance(t, dict): continue
        try: u = int(t.get("uid") or 0)
        except Exception: u = 0
        if u <= 0 or u in seen:
            seq += 1; u = seq
        seen.add(u); t["uid"] = u; seq = max(seq, u)
        t["name"] = str(t.get("name") or "Task")
        t["level"] = max(1, int(pnum(t.get("level"), 1) or 1))
        t["duration"] = max(0.0, pnum(t.get("duration"), 1.0) or 0.0)
        t["pct"] = min(100.0, max(0.0, pnum(t.get("pct"), 0.0) or 0.0))
        t["manual"] = bool(t.get("manual"))
        for k in ("manual_start", "deadline", "actual_start", "actual_finish", "level_floor"):
            v = t.get(k)
            t[k] = dparse(v).isoformat() if (v and dparse(v)) else None
        t["actual_cost"] = pnum(t.get("actual_cost"), None)
        t["fixed_cost"] = pnum(t.get("fixed_cost"), 0.0) or 0.0
        t["notes"] = str(t.get("notes") or "")
        t["priority"] = int(pnum(t.get("priority"), 500) or 500)
        c = t.get("constraint") or {}
        ct = str(c.get("type", "ASAP")).upper()
        if ct not in CONSTRAINTS: ct = "ASAP"
        cd = dparse(c.get("date"))
        if ct != "ASAP" and not cd: ct = "ASAP"
        t["constraint"] = {"type": ct, "date": cd.isoformat() if cd else None}
        preds = []
        for p in (t.get("preds") or []):
            if not isinstance(p, dict): continue
            try: pu = int(p.get("uid"))
            except Exception: continue
            typ = str(p.get("type", "FS")).upper()
            if typ not in LINK_TYPES: typ = "FS"
            preds.append({"uid": pu, "type": typ, "lag": pnum(p.get("lag"), 0.0) or 0.0})
        t["preds"] = preds
        clean.append(t)
    P["tasks"] = clean
    tuids = {t["uid"] for t in clean}
    for t in clean:
        t["preds"] = [p for p in t["preds"] if p["uid"] in tuids and p["uid"] != t["uid"]]
    # ---- resources
    rseen = set(); rclean = []
    for r in P["resources"]:
        if not isinstance(r, dict): continue
        try: u = int(r.get("uid") or 0)
        except Exception: u = 0
        if u <= 0 or u in rseen:
            seq += 1; u = seq
        rseen.add(u); r["uid"] = u; seq = max(seq, u)
        r["name"] = str(r.get("name") or "Resource")
        if r.get("type") not in ("work", "material", "cost"): r["type"] = "work"
        r["std_rate"] = pnum(r.get("std_rate"), 0.0) or 0.0
        r["ovt_rate"] = pnum(r.get("ovt_rate"), 0.0) or 0.0
        r["cost_use"] = pnum(r.get("cost_use"), 0.0) or 0.0
        r["max_units"] = pnum(r.get("max_units"), 100.0) or 100.0
        r["group"] = str(r.get("group") or "")
        r["label"] = str(r.get("label") or "")
        rclean.append(r)
    P["resources"] = rclean
    ruids = {r["uid"] for r in rclean}
    # ---- assignments
    aclean = []
    for a in P["assignments"]:
        if not isinstance(a, dict): continue
        try: tu = int(a.get("task")); ru = int(a.get("res"))
        except Exception: continue
        if tu not in tuids or ru not in ruids: continue
        try: u = int(a.get("uid") or 0)
        except Exception: u = 0
        if u <= 0:
            seq += 1; u = seq
        a["uid"] = u; seq = max(seq, u)
        a["task"] = tu; a["res"] = ru
        a["units"] = pnum(a.get("units"), 100.0) or 0.0
        a["work"] = pnum(a.get("work"), None)
        a["cost"] = pnum(a.get("cost"), None)
        aclean.append(a)
    P["assignments"] = aclean
    # ---- calendar / misc
    ww = sorted({int(x) for x in (P.get("workweek") or [0,1,2,3,4])
                 if str(x).lstrip("-").isdigit() and 0 <= int(x) <= 6})
    P["workweek"] = ww or [0]
    P["hours_per_day"] = min(24.0, max(1.0, pnum(P.get("hours_per_day"), 8.0) or 8.0))
    hol = []
    for h in (P.get("holidays") or []):
        if isinstance(h, dict) and dparse(h.get("date")):
            hol.append({"date": dparse(h["date"]).isoformat(),
                        "name": str(h.get("name") or "Holiday"),
                        "src": str(h.get("src") or "Manual")})
    P["holidays"] = hol
    bl = P.get("baseline")
    if isinstance(bl, dict) and isinstance(bl.get("tasks"), dict):
        P["baseline"] = {"set": bl.get("set") or NOW_ISO(),
                         "tasks": {str(k): v for k, v in bl["tasks"].items() if isinstance(v, dict)}}
    else:
        P["baseline"] = None
    P["start"] = (dparse(P.get("start")) or date.today()).isoformat()
    P["status_date"] = (dparse(P.get("status_date")) or date.today()).isoformat()
    P["currency"] = str(P.get("currency") or "HNL")
    P["name"] = str(P.get("name") or "Untitled project")
    P["manager"] = str(P.get("manager") or "")
    P["description"] = str(P.get("description") or "")
    pid = re.sub(r"[^\w-]", "", str(P.get("id") or ""))
    P["id"] = pid or uuid.uuid4().hex[:10]
    P["seq"] = seq
    return P

# ---------------------------------------------------------------- seed / templates
def seed_house():
    P = blank_project()
    P["name"] = "House construction — Tegucigalpa"
    P["manager"] = "Site engineer"
    P["description"] = "Single-storey block house, 120 m². Demo with progress, baseline and a deliberate mason overallocation."
    start = date.today() - timedelta(days=35)
    start -= timedelta(days=start.weekday())
    P["start"] = start.isoformat(); P["status_date"] = TODAY()
    for y in sorted({start.year, date.today().year, (start + timedelta(days=200)).year}):
        for d, n in hn_holidays(y):
            P["holidays"].append({"date": d.isoformat(), "name": n, "src": "Built-in (HN)"})
    R = {}
    for key, name, typ, rate, mx, grp, lab in [
        ("pm","Project Manager","work",90,100,"Management",""),
        ("mas","Mason","work",60,300,"Labor",""),
        ("hel","Helper","work",42,600,"Labor",""),
        ("car","Carpenter","work",65,200,"Labor",""),
        ("ele","Electrician","work",70,100,"Trades",""),
        ("plo","Plumber","work",66,100,"Trades",""),
        ("pai","Painter","work",55,200,"Trades",""),
        ("exc","Excavator (machine)","work",1500,100,"Equipment",""),
        ("con","Concrete 210 kg/cm²","material",2600,0,"Materials","m³"),
        ("blo","Concrete block 15 cm","material",26,0,"Materials","u"),
        ("reb","Rebar G40","material",47.5,0,"Materials","kg")]:
        r = mk_res(P, name, typ, rate, mx, grp, lab); R[key] = r["uid"]
        P["resources"].append(r)
    rows = [
        (1,"1. Preliminaries",0,[],0,[]),
        (2,"Design & permits",10,[],100,[("pm",100)]),
        (2,"Site clearing",3,[(2,"FS",0)],100,[("hel",200)]),
        (2,"Layout & levels",2,[(3,"FS",0)],100,[("mas",100),("hel",100)]),
        (1,"2. Foundation",0,[],0,[]),
        (2,"Excavation",4,[(4,"FS",0)],80,[("exc",100),("hel",200)]),
        (2,"Footing concrete",3,[(6,"FS",0)],40,[("mas",200),("hel",400),("con",12),("reb",800)]),
        (2,"Foundation walls",5,[(7,"FS",0)],0,[("mas",200),("hel",200),("blo",600)]),
        (2,"Backfill & compact",2,[(8,"FS",0)],0,[("hel",200)]),
        (2,"Slab on grade",4,[(9,"FS",0)],0,[("mas",200),("hel",300),("con",18),("reb",1200)]),
        (1,"3. Structure & roof",0,[],0,[]),
        (2,"Tie columns",4,[(10,"FS",0)],0,[("car",100),("mas",100),("reb",450),("con",6)]),
        (2,"Masonry walls",10,[(12,"FS",0)],0,[("mas",300),("hel",300),("blo",2200)]),
        (2,"Boundary wall",6,[(12,"FS",0)],0,[("mas",200),("hel",100),("blo",800)]),
        (2,"Ring beam",3,[(13,"FS",0)],0,[("car",100),("reb",350),("con",5)]),
        (2,"Roof structure",5,[(15,"FS",0)],0,[("car",200)]),
        (2,"Roofing sheets",4,[(16,"FS",0)],0,[("car",100),("hel",100)]),
        (1,"4. MEP rough-in",0,[],0,[]),
        (2,"Electrical rough-in",6,[(13,"SS",3)],0,[("ele",100)]),
        (2,"Plumbing rough-in",5,[(13,"SS",4)],0,[("plo",100)]),
        (1,"5. Finishes",0,[],0,[]),
        (2,"Plaster walls",8,[(15,"FS",0),(19,"FS",0),(20,"FS",0)],0,[("mas",200),("hel",200)]),
        (2,"Floor tile",6,[(22,"FS",0)],0,[("mas",100),("hel",100)]),
        (2,"Paint",5,[(22,"SS",5)],0,[("pai",200)]),
        (2,"Doors & windows",3,[(24,"FS",0)],0,[("car",100)]),
        (2,"Fixtures & devices",2,[(25,"FS",0)],0,[("ele",100),("plo",100)]),
        (1,"6. Closeout",0,[],0,[]),
        (2,"Final cleaning",2,[(26,"FS",0)],0,[("hel",200)]),
        (2,"Handover",0,[(27,"FS",0)],0,[("pm",100)]),
    ]
    id_uid = {}
    for i, (lv, name, dur, preds, pct, asg) in enumerate(rows, 1):
        pl = [{"uid": id_uid[p[0]], "type": p[1], "lag": p[2]} for p in preds]
        t = mk_task(P, name, dur, lv, pl, pct); id_uid[i] = t["uid"]
        P["tasks"].append(t)
        for key, units in asg:
            P["assignments"].append(mk_asg(P, t["uid"], R[key], units))
    s0 = schedule(P)
    for t in P["tasks"]:
        r = s0["tasks"].get(t["uid"])
        if r and t["pct"] > 0:
            t["actual_start"] = r["es"].isoformat()
            if t["pct"] >= 100: t["actual_finish"] = r["ef"].isoformat()
    set_baseline(P, s0)
    P["tasks"][12]["duration"] = 12.0   # re-estimates after baseline -> variance
    P["tasks"][21]["duration"] = 9.0
    P["tasks"][12]["notes"] = "Re-estimated after soil report: extra block course."
    P["tasks"][21]["deadline"] = (date.today() + timedelta(days=45)).isoformat()
    return P

def seed_software():
    P = blank_project(); P["name"] = "Software release v2.0"
    P["start"] = TODAY(); P["currency"] = "USD"
    R = {}
    for k, n, rate in [("pm","Product manager",85),("dev","Developer",70),
                       ("qa","QA engineer",55),("des","Designer",60)]:
        r = mk_res(P, n, "work", rate, 200 if k == "dev" else 100, "Team"); R[k] = r["uid"]
        P["resources"].append(r)
    rows = [(1,"Discovery",5,[],[("pm",100),("des",50)]),
            (1,"Architecture",4,[(1,"FS",0)],[("dev",100)]),
            (1,"UI design",6,[(1,"SS",2)],[("des",100)]),
            (1,"Sprint 1 — core",10,[(2,"FS",0)],[("dev",200)]),
            (1,"Sprint 2 — features",10,[(4,"FS",0)],[("dev",200)]),
            (1,"Sprint 3 — polish",5,[(5,"FS",0)],[("dev",100),("des",50)]),
            (1,"QA & hardening",8,[(5,"SS",5)],[("qa",100)]),
            (1,"Beta",0,[(6,"FS",0),(7,"FS",0)],[]),
            (1,"Bug fixing",5,[(8,"FS",0)],[("dev",100),("qa",50)]),
            (1,"Launch",0,[(9,"FS",0)],[])]
    idu = {}
    for i, (lv, n, d, pr, asg) in enumerate(rows, 1):
        t = mk_task(P, n, d, lv, [{"uid": idu[p[0]], "type": p[1], "lag": p[2]} for p in pr])
        idu[i] = t["uid"]; P["tasks"].append(t)
        for k, u in asg: P["assignments"].append(mk_asg(P, t["uid"], R[k], u))
    return P

def seed_event():
    P = blank_project(); P["name"] = "Corporate event plan"
    ev = date.today() + timedelta(days=60); P["start"] = TODAY()
    r1 = mk_res(P, "Coordinator", "work", 60, 100, "Staff")
    r2 = mk_res(P, "Catering", "cost", 0, 0, "Vendors", "", 45000)
    P["resources"] += [r1, r2]
    rows = [(1,"Venue booking",3,[]),(1,"Invitations",4,[(1,"FS",0)]),
            (1,"Catering contract",2,[(1,"FS",0)]),(1,"AV & staging",3,[(1,"FS",0)]),
            (1,"Program & speakers",5,[(2,"SS",1)]),(1,"Rehearsal",1,[(4,"FS",0),(5,"FS",0)]),
            (1,"Event day",0,[(6,"FS",1)])]
    idu = {}
    for i, (lv, n, d, pr) in enumerate(rows, 1):
        t = mk_task(P, n, d, lv, [{"uid": idu[p[0]], "type": p[1], "lag": p[2]} for p in pr])
        if i == 7: t["deadline"] = ev.isoformat()
        idu[i] = t["uid"]; P["tasks"].append(t)
        P["assignments"].append(mk_asg(P, t["uid"], r1["uid"], 100))
    P["assignments"].append(mk_asg(P, idu[3], r2["uid"], 0, cost=45000))
    return P

TEMPLATES = {"House construction (demo)": seed_house,
             "Software release": seed_software,
             "Event plan": seed_event,
             "Blank project": blank_project}

# ---------------------------------------------------------------- calendar
class Calendar:
    def __init__(self, days): self.days = days
    def idx_next(self, d): return bisect_left(self.days, d)
    def idx_prev(self, d): return bisect_right(self.days, d) - 1
    def date(self, i): return self.days[min(max(i, 0), len(self.days) - 1)]
    def count(self, a, b):
        if b < a: return 0
        return max(0, self.idx_prev(b) - self.idx_next(a) + 1)

def build_calendar(P):
    ww = set(P.get("workweek", [0,1,2,3,4]))
    hol = {h["date"] for h in P.get("holidays", [])}
    pstart = dparse(P["start"]) or date.today()
    extra = [pstart, date.today()]
    for t in P["tasks"]:
        for k in ("manual_start", "deadline", "actual_start", "actual_finish", "level_floor"):
            d = dparse(t.get(k) or "")
            if d: extra.append(d)
        d = dparse((t.get("constraint") or {}).get("date") or "")
        if d: extra.append(d)
    for v in ((P.get("baseline") or {}).get("tasks") or {}).values():
        for k in ("start", "finish"):
            d = dparse(v.get(k) or "")
            if d: extra.append(d)
    anchor = min(extra)
    end = max(extra + [anchor + timedelta(days=365 * 15)]) + timedelta(days=730)
    days = []; d = anchor - timedelta(days=370)
    while d <= end:
        if d.weekday() in ww and d.isoformat() not in hol: days.append(d)
        d += timedelta(days=1)
    return Calendar(days), ww, hol, pstart

# ---------------------------------------------------------------- scheduler
def hierarchy(P):
    by = {t["uid"]: t for t in P["tasks"]}
    children = {}; parent = {}; stack = []
    for t in P["tasks"]:
        lv = t["level"]
        while stack and by[stack[-1]]["level"] >= lv: stack.pop()
        p = stack[-1] if stack else None
        parent[t["uid"]] = p
        if p is not None: children.setdefault(p, []).append(t["uid"])
        stack.append(t["uid"])
    return by, children, parent

def descendants(P, uid):
    _, ch, _ = hierarchy(P)
    out = []; stack = list(ch.get(uid, []))
    while stack:
        u = stack.pop(); out.append(u); stack.extend(ch.get(u, []))
    return out

def wbs_map(P):
    counters = {}; out = {}
    for t in P["tasks"]:
        lv = t["level"]
        counters[lv] = counters.get(lv, 0) + 1
        for k in list(counters):
            if k > lv: del counters[k]
        out[t["uid"]] = ".".join(str(counters.get(i, 1)) for i in range(1, lv + 1))
    return out

def schedule(P):
    tasks = P["tasks"]
    by, children, parent = hierarchy(P)
    summary = set(children)
    cal, ww, hol, pstart = build_calendar(P)
    hpd = float(P["hours_per_day"]); thr = float(SETTINGS.get("critical_slack", 0))
    warns = []
    id_map = {t["uid"]: i + 1 for i, t in enumerate(tasks)}
    wbs = wbs_map(P)
    pi = cal.idx_next(pstart)
    valid_preds = {}; edges = set()
    for u, p in parent.items():
        if p is not None: edges.add((u, p))
    for t in tasks:
        u = t["uid"]; vp = []
        if u in summary and t["preds"]:
            warns.append((u, "Links on summary tasks are ignored."))
        for pr in t["preds"]:
            pu = pr["uid"]
            if pu not in by or pu == u:
                warns.append((u, "Invalid predecessor removed from calculation.")); continue
            if u in summary: continue
            vp.append(pr); edges.add((pu, u))
        valid_preds[u] = vp
    order = []
    for _ in range(12):
        indeg = {t["uid"]: 0 for t in tasks}; adj = {}
        for a, b in edges:
            adj.setdefault(a, []).append(b); indeg[b] = indeg.get(b, 0) + 1
        q = deque(u for u in (t["uid"] for t in tasks) if indeg.get(u, 0) == 0)
        order = []
        while q:
            u = q.popleft(); order.append(u)
            for v in adj.get(u, []):
                indeg[v] -= 1
                if indeg[v] == 0: q.append(v)
        done = set(order)
        left = [u for u in (t["uid"] for t in tasks) if u not in done]
        if not left: break
        broke = False
        for u in left:
            for pr in list(valid_preds[u]):
                if pr["uid"] in left:
                    warns.append((u, f"Dependency cycle: link {id_map.get(pr['uid'],'?')}→{id_map[u]} removed."))
                    by[u]["preds"] = [p for p in by[u]["preds"] if p is not pr]
                    valid_preds[u].remove(pr); edges.discard((pr["uid"], u)); broke = True
                    break
            if broke: break
        if not broke:
            order.extend(left); break
    # ---- forward pass
    res = {}
    for u in order:
        t = by[u]
        if u in summary:
            ch = [res[c] for c in children[u] if c in res]
            if ch:
                es = min(c["es_i"] for c in ch); ef = max(c["ef_i"] for c in ch)
                span = ef - es + 1; dur_f = float(span)
            else:
                es = ef = pi; span = 1; dur_f = 1.0
        else:
            dur_f = float(t["duration"]); span = max(1, math.ceil(dur_f)) if dur_f > 0 else 0
            es = pi
            for pr in valid_preds[u]:
                r = res.get(pr["uid"])
                if not r: continue
                lag = int(round(pr["lag"])); typ = pr["type"]
                back = (span - 1) if span else 0
                if typ == "FS": cand = r["ef_i"] + (1 if r["span"] > 0 else 0) + lag
                elif typ == "SS": cand = r["es_i"] + lag
                elif typ == "FF": cand = r["ef_i"] + lag - back
                else: cand = r["es_i"] + lag - back
                es = max(es, cand)
            c = t.get("constraint") or {}; ct = c.get("type", "ASAP")
            cd = dparse(c.get("date") or "")
            if cd and ct != "ASAP":
                cn = cal.idx_next(cd); cp = cal.idx_prev(cd)
                back = (span - 1) if span else 0
                if ct == "SNET": es = max(es, cn)
                elif ct == "MSO":
                    if es > cn: warns.append((u, "Must-Start-On conflicts with dependencies; constraint honored."))
                    es = cn
                elif ct == "FNET": es = max(es, cp - back)
                elif ct == "MFO":
                    req = cp - back
                    if es > req: warns.append((u, "Must-Finish-On conflicts with dependencies; constraint honored."))
                    es = req
            if t.get("manual"):
                es = cal.idx_next(dparse(t.get("manual_start") or "") or pstart)
                if valid_preds[u]: warns.append((u, "Manually scheduled: predecessors do not move this task."))
            if t["pct"] > 0 and t.get("actual_start"):
                d = dparse(t["actual_start"])
                if d: es = cal.idx_next(d)
            if t.get("level_floor") and not t.get("manual"):
                d = dparse(t["level_floor"])
                if d: es = max(es, cal.idx_next(d))
            ef = es + span - 1 if span else es
            if t["pct"] >= 100 and t.get("actual_finish"):
                d = dparse(t["actual_finish"])
                if d: ef = cal.idx_prev(d)
            if cd and ct == "SNLT" and es > cal.idx_prev(cd):
                warns.append((u, "Start-No-Later-Than constraint violated."))
            if cd and ct == "FNLT" and ef > cal.idx_prev(cd):
                warns.append((u, "Finish-No-Later-Than constraint violated."))
            if es < pi: warns.append((u, "Scheduled before project start date."))
        res[u] = {"es_i": es, "ef_i": ef, "span": span, "dur_f": dur_f,
                  "summary": u in summary, "manual": bool(t.get("manual"))}
    pend = max((r["ef_i"] for r in res.values()), default=pi)
    # ---- backward pass
    succ_links = {}
    for t in tasks:
        for pr in valid_preds[t["uid"]]:
            succ_links.setdefault(pr["uid"], []).append((t["uid"], pr["type"], int(round(pr["lag"]))))
    status_d = dparse(P.get("status_date") or "") or date.today()
    status_i = cal.idx_prev(status_d)
    for u in reversed(order):
        t = by[u]; r = res[u]; span = r["span"]; back = (span - 1) if span else 0
        lf = pend
        for s, typ, lag in succ_links.get(u, []):
            sr = res[s]
            if typ == "FS": cand = sr["ls_i"] - (1 if span > 0 else 0) - lag
            elif typ == "SS": cand = sr["ls_i"] - lag + back
            elif typ == "FF": cand = sr["lf_i"] - lag
            else: cand = sr["lf_i"] - lag + back
            lf = min(lf, cand)
        dl = dparse(t.get("deadline") or "")
        if dl:
            lfi = cal.idx_prev(dl)
            if r["ef_i"] > lfi and not r["summary"]:
                warns.append((u, f"Deadline missed ({dstr(dl)})."))
            lf = min(lf, lfi)
        c = t.get("constraint") or {}; ct = c.get("type", "ASAP")
        cd = dparse(c.get("date") or "")
        if cd and ct == "FNLT": lf = min(lf, cal.idx_prev(cd))
        if cd and ct == "SNLT": lf = min(lf, cal.idx_prev(cd) + back)
        if ct in ("MSO", "MFO") or r["manual"] or (t["pct"] > 0 and t.get("actual_start")):
            lf = r["ef_i"]
        p = parent.get(u)
        if p is not None and p in res and "lf_i" in res[p]:
            lf = min(lf, res[p]["lf_i"])
        ls = lf - back
        r["ls_i"] = ls; r["lf_i"] = lf; r["float"] = ls - r["es_i"]
        if not r["summary"]:
            ff = r["float"]
            for s, typ, lag in succ_links.get(u, []):
                sr = res[s]
                if typ == "FS": v = sr["es_i"] - r["ef_i"] - (1 if span > 0 else 0) - lag
                elif typ == "SS": v = sr["es_i"] - r["es_i"] - lag
                elif typ == "FF": v = sr["ef_i"] - r["ef_i"] - lag
                else: v = sr["ef_i"] - r["es_i"] - lag
                ff = min(ff, v)
            r["free_float"] = ff
            if r["float"] < 0:
                warns.append((u, "Negative float: constraint/deadline conflict."))
        r["crit"] = r["float"] <= thr
    for u in order:
        if u in summary:
            res[u]["crit"] = any(res[c]["crit"] for c in children[u])
            res[u]["float"] = min((res[c]["float"] for c in children[u]), default=0)
    for u, r in res.items():
        r["es"] = cal.date(r["es_i"]); r["ef"] = cal.date(r["ef_i"])
        r["ls"] = cal.date(r["ls_i"]); r["lf"] = cal.date(r["lf_i"])
    # ---- costs / work / progress
    byres = {r["uid"]: r for r in P["resources"]}
    asg_by = {}
    for a in P["assignments"]: asg_by.setdefault(a["task"], []).append(a)
    def own_cost(u):
        t = by[u]; r = res[u]; cost = float(t.get("fixed_cost") or 0); work = 0.0
        for a in asg_by.get(u, []):
            rr = byres.get(a["res"])
            if not rr: continue
            if rr["type"] == "work":
                units = a["units"] / 100.0
                hours = float(a["work"]) if a.get("work") is not None else r["dur_f"] * hpd * units
                work += hours
                cost += hours * float(rr["std_rate"]) + (float(rr["cost_use"]) if hours > 0 else 0)
            elif rr["type"] == "material":
                cost += a["units"] * float(rr["std_rate"]) + float(rr["cost_use"])
            else:
                cost += float(a.get("cost") if a.get("cost") is not None else rr["cost_use"])
        return cost, work
    for u in order:
        c, w = own_cost(u)
        if u in summary:
            c += sum(res[k]["cost"] for k in children[u])
            w += sum(res[k]["work"] for k in children[u])
        res[u]["cost"] = c; res[u]["work"] = w
    for u in order:
        t = by[u]
        if u in summary:
            ch = children[u]; tot = sum(res[k]["span"] for k in ch)
            res[u]["pct"] = (sum(res[k]["span"] * by[k]["pct"] for k in ch) / tot) if tot else \
                            (sum(by[k]["pct"] for k in ch) / len(ch) if ch else 0)
        else:
            res[u]["pct"] = t["pct"]
    # ---- baseline / earned value
    base = (P.get("baseline") or {}).get("tasks") or {}
    pv = ev = ac = 0.0
    curve_daily = {}
    def addc(i, k, v):
        d = curve_daily.setdefault(i, [0.0, 0.0, 0.0]); d[k] += v
    for t in tasks:
        u = t["uid"]
        if u in summary: continue
        r = res[u]; b = base.get(str(u))
        bc = float(b.get("cost", 0)) if b else 0.0
        r["base_cost"] = bc
        r["ev"] = bc * t["pct"] / 100.0
        r["ac"] = float(t["actual_cost"]) if t.get("actual_cost") is not None else r["cost"] * t["pct"] / 100.0
        r["pv"] = 0.0
        if b:
            bs = dparse(b.get("start")); bf = dparse(b.get("finish"))
            if bs and bf:
                bi0 = cal.idx_next(bs); bi1 = max(bi0, cal.idx_prev(bf))
                n = bi1 - bi0 + 1; per = bc / n
                r["pv"] = per * max(0, min(bi1, status_i) - bi0 + 1)
                for i in range(bi0, bi1 + 1): addc(i, 0, per)
        if t["pct"] > 0:
            aend = min(r["ef_i"], status_i)
            if aend >= r["es_i"]:
                n = aend - r["es_i"] + 1
                for i in range(r["es_i"], aend + 1):
                    addc(i, 1, r["ev"] / n); addc(i, 2, r["ac"] / n)
        pv += r["pv"]; ev += r["ev"]; ac += r["ac"]
    leaves = [t["uid"] for t in tasks if t["uid"] not in summary]
    total_cost = sum(res[u]["cost"] for u in leaves)
    total_work = sum(res[u]["work"] for u in leaves)
    base_cost = sum(res[u]["base_cost"] for u in leaves)
    tot_span = sum(res[u]["span"] for u in leaves)
    pct = (sum(res[u]["span"] * by[u]["pct"] for u in leaves) / tot_span) if tot_span else \
          (sum(by[u]["pct"] for u in leaves) / len(leaves) if leaves else 0)
    sv = ev - pv; cv = ev - ac
    spi = ev / pv if pv else None; cpi = ev / ac if ac else None
    eac = base_cost / cpi if cpi and cpi > 0 else total_cost
    # ---- overallocation
    over = {}; over_tasks = {}
    for u in leaves:
        r = res[u]
        if r["span"] <= 0: continue
        for a in asg_by.get(u, []):
            rr = byres.get(a["res"])
            if not rr or rr["type"] != "work": continue
            units = a["units"] / 100.0
            od = over.setdefault(a["res"], {})
            for i in range(r["es_i"], r["ef_i"] + 1):
                od[i] = od.get(i, 0.0) + units
                over_tasks.setdefault(a["res"], set()).add(u)
    over_info = {}
    for ru, od in over.items():
        mx = float(byres[ru]["max_units"]) / 100.0
        days = [i for i, v in od.items() if v > mx + 1e-9]
        if days:
            over_info[ru] = {"days": sorted(days), "peak": max(od[i] for i in days),
                             "max": mx, "tasks": sorted(over_tasks.get(ru, []))}
    curve = []
    if curve_daily:
        i0 = min(curve_daily); i1 = max(curve_daily)
        cp = ce = ca = 0.0
        step = max(1, (i1 - i0) // 500)
        for i in range(i0, i1 + 1):
            d = curve_daily.get(i, [0, 0, 0]); cp += d[0]; ce += d[1]; ca += d[2]
            if (i - i0) % step == 0 or i == i1:
                curve.append((i, cp, ce, ca))
    return {"tasks": res, "order": order, "children": children, "parent": parent,
            "summary": summary, "by": by, "byres": byres, "asg_by": asg_by,
            "id_map": id_map, "wbs": wbs, "cal": cal, "ww": ww, "hol": hol,
            "pstart": pstart, "pi": pi, "finish": cal.date(pend), "pend": pend,
            "status_i": status_i, "status_d": status_d,
            "cost": total_cost, "work": total_work, "base_cost": base_cost,
            "pv": pv, "ev": ev, "ac": ac, "sv": sv, "cv": cv, "spi": spi,
            "cpi": cpi, "eac": eac, "pct": pct, "curve": curve,
            "over": over, "over_info": over_info, "warns": warns,
            "crit_count": sum(1 for u in leaves if res[u]["crit"]),
            "valid_preds": valid_preds, "succ_links": succ_links}

def set_baseline(P, sched):
    P["baseline"] = {"set": NOW_ISO(), "tasks": {
        str(u): {"start": r["es"].isoformat(), "finish": r["ef"].isoformat(),
                 "duration": r["dur_f"], "cost": r["cost"]}
        for u, r in sched["tasks"].items()}}

def level_resources(P, within_float=True):
    moved = {}; unresolved = []; skipped = set()
    for _ in range(400):
        s = schedule(P)
        conflict = None
        for ru, info in s["over_info"].items():
            if ru in skipped: continue
            conflict = (ru, info["days"][0]); break
        if not conflict: break
        ru, day = conflict
        active = []
        for u in s["order"]:
            if u in s["summary"]: continue
            r = s["tasks"][u]
            if r["span"] <= 0 or not (r["es_i"] <= day <= r["ef_i"]): continue
            if any(a["res"] == ru for a in s["asg_by"].get(u, [])): active.append(u)
        if len(active) < 2:
            skipped.add(ru); continue
        by = s["by"]
        cands = sorted(active, key=lambda u: (
            1 if (within_float and s["tasks"][u]["crit"]) else 0,
            by[u].get("priority", 500), -s["tasks"][u]["es_i"]))
        victim = None
        for u in cands:
            if within_float and s["tasks"][u]["crit"]: continue
            if by[u].get("manual"): continue
            victim = u; break
        if victim is None:
            skipped.add(ru); unresolved.append(ru); continue
        keepers = [u for u in active if u != victim]
        keeper = max(keepers, key=lambda u: (by[u].get("priority", 500), s["tasks"][u]["ef_i"]))
        floor_i = s["tasks"][keeper]["ef_i"] + 1
        cur = by[victim].get("level_floor")
        cur_i = s["cal"].idx_next(dparse(cur)) if cur else -10**9
        if floor_i <= max(cur_i, s["tasks"][victim]["es_i"]):
            skipped.add(ru); unresolved.append(ru); continue
        by[victim]["level_floor"] = s["cal"].date(floor_i).isoformat()
        moved[victim] = by[victim]["level_floor"]
    return moved, unresolved

# ---------------------------------------------------------------- MSPDI XML
def _pt_dur(days, hpd):
    h = float(days) * hpd
    return f"PT{int(h)}H{int(round((h - int(h)) * 60))}M0S"

def _parse_pt(s, hpd):
    if not s: return 0.0
    m = re.match(r"PT(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?", s)
    if not m: return 0.0
    h = float(m.group(1) or 0) + float(m.group(2) or 0) / 60 + float(m.group(3) or 0) / 3600
    return h / hpd

def export_xml(P, path):
    s = schedule(P); hpd = P["hours_per_day"]
    root = ET.Element("Project", xmlns="http://schemas.microsoft.com/project")
    def sub(parent, tag, text=None):
        e = ET.SubElement(parent, tag)
        if text is not None: e.text = str(text)
        return e
    sub(root, "Name", P["name"]); sub(root, "Title", P["name"])
    sub(root, "Manager", P.get("manager", ""))
    sub(root, "StartDate", P["start"] + "T08:00:00")
    sub(root, "FinishDate", s["finish"].isoformat() + "T17:00:00")
    sub(root, "ScheduleFromStart", 1)
    sub(root, "MinutesPerDay", int(hpd * 60))
    sub(root, "MinutesPerWeek", int(hpd * 60 * len(P["workweek"])))
    sub(root, "CurrencySymbol", {"HNL": "L", "USD": "$", "EUR": "€"}.get(P["currency"], P["currency"]))
    cal = sub(root, "Calendars"); c = sub(cal, "Calendar")
    sub(c, "UID", 1); sub(c, "Name", "Standard"); sub(c, "IsBaseCalendar", 1)
    wds = sub(c, "WeekDays")
    for i in range(7):
        wd = sub(wds, "WeekDay"); sub(wd, "DayType", i + 1)
        sub(wd, "DayWorking", 1 if i in P["workweek"] else 0)
    sub(root, "CalendarUID", 1)
    ts = sub(root, "Tasks")
    ctmap = {"ASAP": 0, "MSO": 2, "MFO": 3, "SNET": 4, "SNLT": 5, "FNET": 6, "FNLT": 7}
    ltmap = {"FF": 0, "FS": 1, "SF": 2, "SS": 3}
    for i, t in enumerate(P["tasks"], 1):
        r = s["tasks"][t["uid"]]; e = sub(ts, "Task")
        sub(e, "UID", t["uid"]); sub(e, "ID", i); sub(e, "Name", t["name"])
        sub(e, "OutlineLevel", t["level"]); sub(e, "OutlineNumber", s["wbs"][t["uid"]])
        sub(e, "Summary", 1 if t["uid"] in s["summary"] else 0)
        sub(e, "Milestone", 1 if r["span"] == 0 else 0)
        sub(e, "Manual", 1 if t.get("manual") else 0)
        sub(e, "Start", r["es"].isoformat() + "T08:00:00")
        sub(e, "Finish", r["ef"].isoformat() + "T17:00:00")
        sub(e, "Duration", _pt_dur(r["dur_f"], hpd))
        sub(e, "PercentComplete", int(round(t["pct"])))
        sub(e, "Priority", t.get("priority", 500))
        sub(e, "Critical", 1 if r["crit"] else 0)
        sub(e, "TotalSlack", int(r["float"] * hpd * 60))
        sub(e, "FixedCost", t.get("fixed_cost", 0))
        if t.get("notes"): sub(e, "Notes", t["notes"])
        if t.get("deadline"): sub(e, "Deadline", t["deadline"] + "T17:00:00")
        ct = (t.get("constraint") or {}).get("type", "ASAP")
        sub(e, "ConstraintType", ctmap.get(ct, 0))
        if ct != "ASAP" and (t.get("constraint") or {}).get("date"):
            sub(e, "ConstraintDate", t["constraint"]["date"] + "T08:00:00")
        if t.get("actual_start"): sub(e, "ActualStart", t["actual_start"] + "T08:00:00")
        if t.get("actual_finish"): sub(e, "ActualFinish", t["actual_finish"] + "T17:00:00")
        for pr in t["preds"]:
            pl = sub(e, "PredecessorLink")
            sub(pl, "PredecessorUID", pr["uid"]); sub(pl, "Type", ltmap[pr["type"]])
            sub(pl, "LinkLag", int(round(pr["lag"] * hpd * 60 * 10)))
        b = (P.get("baseline") or {}).get("tasks", {}).get(str(t["uid"]))
        if b:
            bl = sub(e, "Baseline"); sub(bl, "Number", 0)
            sub(bl, "Start", b["start"] + "T08:00:00"); sub(bl, "Finish", b["finish"] + "T17:00:00")
            sub(bl, "Duration", _pt_dur(b.get("duration", 0), hpd)); sub(bl, "Cost", b.get("cost", 0))
    rs = sub(root, "Resources"); rtmap = {"material": 0, "work": 1, "cost": 2}
    for i, r in enumerate(P["resources"], 1):
        e = sub(rs, "Resource")
        sub(e, "UID", r["uid"]); sub(e, "ID", i); sub(e, "Name", r["name"])
        sub(e, "Type", rtmap.get(r["type"], 1)); sub(e, "Group", r.get("group", ""))
        sub(e, "StandardRate", r["std_rate"]); sub(e, "OvertimeRate", r.get("ovt_rate", 0))
        sub(e, "CostPerUse", r.get("cost_use", 0)); sub(e, "MaxUnits", r["max_units"] / 100.0)
        if r["type"] == "material": sub(e, "MaterialLabel", r.get("label", ""))
    as_ = sub(root, "Assignments")
    for a in P["assignments"]:
        e = sub(as_, "Assignment")
        sub(e, "UID", a["uid"]); sub(e, "TaskUID", a["task"]); sub(e, "ResourceUID", a["res"])
        sub(e, "Units", a["units"] / 100.0 if s["byres"][a["res"]]["type"] == "work" else a["units"])
        if a.get("work") is not None: sub(e, "Work", _pt_dur(a["work"] / hpd, hpd))
        if a.get("cost") is not None: sub(e, "Cost", a["cost"])
    ET.ElementTree(root).write(path, encoding="utf-8", xml_declaration=True)

def import_xml(text):
    root = ET.fromstring(text)
    ns = root.tag.split("}")[0] + "}" if root.tag.startswith("{") else ""
    def g(e, tag, default=""):
        x = e.find(ns + tag)
        return x.text if x is not None and x.text is not None else default
    P = blank_project()
    P["name"] = g(root, "Name", g(root, "Title", "Imported project"))
    P["manager"] = g(root, "Manager")
    sd = g(root, "StartDate")[:10]
    if dparse(sd): P["start"] = sd
    P["hours_per_day"] = max(1.0, pnum(g(root, "MinutesPerDay"), 480) / 60.0)
    hpd = P["hours_per_day"]
    for c in root.iter(ns + "Calendar"):
        if g(c, "IsBaseCalendar") == "1":
            ww = []
            for wd in c.iter(ns + "WeekDay"):
                dt = int(g(wd, "DayType", "1")); dw = g(wd, "DayWorking", "0")
                if dw == "1" and 1 <= dt <= 7: ww.append(dt - 1)
            if ww: P["workweek"] = sorted(set(ww))
            break
    ctmap = {0: "ASAP", 2: "MSO", 3: "MFO", 4: "SNET", 5: "SNLT", 6: "FNET", 7: "FNLT"}
    ltmap = {0: "FF", 1: "FS", 2: "SF", 3: "SS"}
    for e in root.iter(ns + "Task"):
        uid = int(g(e, "UID", "0") or 0)
        if uid == 0: continue
        t = mk_task(P, g(e, "Name", "Task"), _parse_pt(g(e, "Duration"), hpd),
                    int(g(e, "OutlineLevel", "1") or 1), [], pnum(g(e, "PercentComplete"), 0))
        t["uid"] = uid; P["seq"] = max(P["seq"], uid)
        t["manual"] = g(e, "Manual") == "1"
        if t["manual"]: t["manual_start"] = g(e, "Start")[:10] or None
        t["priority"] = int(pnum(g(e, "Priority"), 500))
        t["fixed_cost"] = pnum(g(e, "FixedCost"), 0)
        t["notes"] = g(e, "Notes")
        dl = g(e, "Deadline")[:10]
        if dparse(dl): t["deadline"] = dl
        ct = ctmap.get(int(g(e, "ConstraintType", "0") or 0), "ASAP")
        cd = g(e, "ConstraintDate")[:10]
        t["constraint"] = {"type": ct, "date": cd if dparse(cd) else None}
        a_s = g(e, "ActualStart")[:10]; a_f = g(e, "ActualFinish")[:10]
        if dparse(a_s): t["actual_start"] = a_s
        if dparse(a_f): t["actual_finish"] = a_f
        for pl in e.findall(ns + "PredecessorLink"):
            pu = int(g(pl, "PredecessorUID", "0") or 0)
            if pu:
                t["preds"].append({"uid": pu,
                                   "type": ltmap.get(int(g(pl, "Type", "1") or 1), "FS"),
                                   "lag": pnum(g(pl, "LinkLag"), 0) / (10 * 60 * hpd)})
        P["tasks"].append(t)
    rtmap = {0: "material", 1: "work", 2: "cost"}
    for e in root.iter(ns + "Resource"):
        uid = int(g(e, "UID", "0") or 0)
        if uid == 0 or not g(e, "Name"): continue
        r = mk_res(P, g(e, "Name"), rtmap.get(int(g(e, "Type", "1") or 1), "work"),
                   pnum(g(e, "StandardRate"), 0), pnum(g(e, "MaxUnits"), 1) * 100,
                   g(e, "Group"), g(e, "MaterialLabel"), pnum(g(e, "CostPerUse"), 0))
        r["uid"] = uid; r["ovt_rate"] = pnum(g(e, "OvertimeRate"), 0)
        P["seq"] = max(P["seq"], uid); P["resources"].append(r)
    for e in root.iter(ns + "Assignment"):
        tu = int(g(e, "TaskUID", "0") or 0); ru = int(g(e, "ResourceUID", "0") or 0)
        if not tu or ru <= 0: continue
        rtype = next((r["type"] for r in P["resources"] if r["uid"] == ru), "work")
        units = pnum(g(e, "Units"), 1)
        a = mk_asg(P, tu, ru, units * 100 if rtype == "work" else units)
        w = g(e, "Work")
        if w: a["work"] = _parse_pt(w, hpd) * hpd
        cst = g(e, "Cost")
        if cst: a["cost"] = pnum(cst, 0)
        P["assignments"].append(a)
    bl = {}
    for e in root.iter(ns + "Task"):
        uid = int(g(e, "UID", "0") or 0)
        for b in e.findall(ns + "Baseline"):
            if g(b, "Number", "0") == "0":
                bs = g(b, "Start")[:10]; bf = g(b, "Finish")[:10]
                if dparse(bs) and dparse(bf):
                    bl[str(uid)] = {"start": bs, "finish": bf,
                                    "duration": _parse_pt(g(b, "Duration"), hpd),
                                    "cost": pnum(g(b, "Cost"), 0)}
    if bl: P["baseline"] = {"set": NOW_ISO(), "tasks": bl}
    return normalize_project(P)

# ---------------------------------------------------------------- CSV
CSV_COLS = ["ID","WBS","Name","Level","Duration","Start","Finish","Predecessors",
            "PercentComplete","Resources","Cost","Float","Critical","Deadline","Notes"]

def export_csv(P, path):
    s = schedule(P)
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(CSV_COLS)
        for i, t in enumerate(P["tasks"], 1):
            r = s["tasks"][t["uid"]]
            names = []
            for a in s["asg_by"].get(t["uid"], []):
                rr = s["byres"].get(a["res"])
                if not rr: continue
                if rr["type"] == "work" and a["units"] != 100:
                    names.append(f"{rr['name']} [{a['units']:g}%]")
                elif rr["type"] == "material":
                    names.append(f"{rr['name']} [{a['units']:g} {rr.get('label','')}]")
                else:
                    names.append(rr["name"])
            w.writerow([i, s["wbs"][t["uid"]], t["name"], t["level"], dur_str(r["dur_f"]),
                        r["es"].isoformat(), r["ef"].isoformat(),
                        ";".join(pred_str(p, s["id_map"]) for p in t["preds"]),
                        f"{t['pct']:g}", ";".join(names), f"{r['cost']:.2f}",
                        r["float"], "yes" if r["crit"] else "no",
                        t.get("deadline") or "", t.get("notes", "")])

def import_csv(text):
    text = text.lstrip("\ufeff")
    lines = [l for l in text.splitlines() if l.strip()]
    if not lines: raise ValueError("Empty file")
    delim = ";" if lines[0].count(";") >= lines[0].count(",") else ","
    rows = list(csv.reader(lines, delimiter=delim))
    hdr = [h.strip().lower() for h in rows[0]]
    def col(*names):
        for n in names:
            for i, h in enumerate(hdr):
                if h == n: return i
        for n in names:
            for i, h in enumerate(hdr):
                if n in h: return i
        return None
    ci_n = col("name", "task", "task name", "descripcion", "description", "concepto")
    ci_d = col("duration", "dur", "duracion")
    ci_l = col("level", "outline level", "nivel")
    ci_w = col("wbs", "outline number", "edt")
    ci_p = col("predecessors", "pred", "predecesoras")
    ci_pc = col("percentcomplete", "percent complete", "% complete", "percent", "avance")
    ci_dl = col("deadline", "fecha limite")
    ci_no = col("notes", "notas")
    ci_fc = col("fixed cost", "costo fijo")
    start = 1 if ci_n is not None else 0
    if ci_n is None: ci_n = 0
    P = blank_project(); P["name"] = "Imported CSV"
    week = len(P["workweek"]); raw = []
    for r in rows[start:]:
        if not r or not r[ci_n].strip(): continue
        def cell(i): return r[i].strip() if i is not None and i < len(r) else ""
        lv = int(pnum(cell(ci_l), 1) or 1)
        w = cell(ci_w)
        if w and "." in w: lv = len(w.split("."))
        dur = dur_parse(cell(ci_d), week)
        if dur is None: dur = 1.0
        t = mk_task(P, cell(ci_n), dur, lv, [], pnum(cell(ci_pc), 0) or 0)
        dl = dparse(cell(ci_dl))
        if dl: t["deadline"] = dl.isoformat()
        t["notes"] = cell(ci_no); t["fixed_cost"] = pnum(cell(ci_fc), 0) or 0
        raw.append((t, cell(ci_p))); P["tasks"].append(t)
    idu = {i + 1: t["uid"] for i, (t, _) in enumerate(raw)}
    for t, ps in raw:
        for tok in re.split(r"[;,]", ps):
            pr = parse_pred_token(tok, idu)
            if pr: t["preds"].append(pr)
    return normalize_project(P)

# ---------------------------------------------------------------- PDF engines
def _lat(s):
    return str(s).encode("latin-1", "replace").decode("latin-1")

class MiniPDF:
    """Zero-dependency fallback PDF writer (Helvetica, latin-1)."""
    def __init__(self, w=842, h=595):
        self.W, self.H = w, h; self.pages = []; self.cur = None
        self.add_page()
    def add_page(self):
        self.cur = []; self.pages.append(self.cur)
    def page_no(self): return len(self.pages)
    def page_size(self): return self.W, self.H
    def _esc(self, s):
        return _lat(s).replace("\\", r"\\").replace("(", r"\(").replace(")", r"\)")
    def text(self, x, y, s, size=9, bold=False, color=(0, 0, 0)):
        r, g, b = [c / 255 for c in color]
        self.cur.append(f"BT /F{'2' if bold else '1'} {size} Tf {r:.3f} {g:.3f} {b:.3f} rg "
                        f"{x:.2f} {self.H - y - size * 0.82:.2f} Td ({self._esc(s)}) Tj ET")
    def rect(self, x, y, w, h, fill=None, draw=None, width=0.5):
        ops = []
        if fill: ops.append("%.3f %.3f %.3f rg" % tuple(c / 255 for c in fill))
        if draw: ops.append("%.3f %.3f %.3f RG" % tuple(c / 255 for c in draw))
        ops.append(f"{width} w {x:.2f} {self.H - y - h:.2f} {w:.2f} {h:.2f} re "
                   + ("B" if fill and draw else "f" if fill else "S"))
        self.cur.append(" ".join(ops))
    def line(self, x1, y1, x2, y2, color=(0, 0, 0), width=0.5):
        r, g, b = [c / 255 for c in color]
        self.cur.append(f"{r:.3f} {g:.3f} {b:.3f} RG {width} w {x1:.2f} {self.H - y1:.2f} m "
                        f"{x2:.2f} {self.H - y2:.2f} l S")
    def poly(self, pts, fill=None, draw=None):
        ops = []
        if fill: ops.append("%.3f %.3f %.3f rg" % tuple(c / 255 for c in fill))
        if draw: ops.append("%.3f %.3f %.3f RG" % tuple(c / 255 for c in draw))
        for i, (x, y) in enumerate(pts):
            ops.append(f"{x:.2f} {self.H - y:.2f} " + ("m" if i == 0 else "l"))
        ops.append("B" if fill and draw else "f" if fill else "s")
        self.cur.append(" ".join(ops))
    def width(self, s, size=9, bold=False):
        return len(_lat(s)) * size * (0.55 if bold else 0.5)
    def save(self, path):
        objs = []; n_pages = len(self.pages)
        def add(body): objs.append(body); return len(objs)
        add("<< /Type /Catalog /Pages 2 0 R >>")
        kids = " ".join(f"{5 + i * 2} 0 R" for i in range(n_pages))
        add(f"<< /Type /Pages /Kids [{kids}] /Count {n_pages} >>")
        add("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
        add("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>")
        for i, content in enumerate(self.pages):
            stream = "\n".join(content).encode("latin-1", "replace")
            add(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {self.W} {self.H}] "
                f"/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents {6 + i * 2} 0 R >>")
            objs.append(b"<< /Length " + str(len(stream)).encode() + b" >>\nstream\n" + stream + b"\nendstream")
        out = io.BytesIO(); out.write(b"%PDF-1.4\n")
        offsets = []
        for i, body in enumerate(objs, 1):
            offsets.append(out.tell())
            if isinstance(body, str): body = body.encode("latin-1", "replace")
            out.write(f"{i} 0 obj\n".encode() + body + b"\nendobj\n")
        xref = out.tell()
        out.write(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode())
        for off in offsets: out.write(f"{off:010d} 00000 n \n".encode())
        out.write(f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF".encode())
        with open(path, "wb") as f: f.write(out.getvalue())

class FpdfAdapter:
    def __init__(self, paper="A4"):
        from fpdf import FPDF
        self.pdf = FPDF(orientation="L", unit="pt", format=paper)
        self.pdf.set_auto_page_break(False)
        self.pdf.set_margins(0, 0)
        self.add_page()
    def add_page(self): self.pdf.add_page()
    def page_no(self): return self.pdf.page_no()
    def page_size(self): return self.pdf.w, self.pdf.h
    def text(self, x, y, s, size=9, bold=False, color=(0, 0, 0)):
        self.pdf.set_font("Helvetica", "B" if bold else "", size)
        self.pdf.set_text_color(*color)
        self.pdf.text(x, y + size * 0.82, _lat(s))
    def rect(self, x, y, w, h, fill=None, draw=None, width=0.5):
        self.pdf.set_line_width(width)
        if fill: self.pdf.set_fill_color(*fill)
        if draw: self.pdf.set_draw_color(*draw)
        self.pdf.rect(x, y, w, h, "DF" if fill and draw else "F" if fill else "D")
    def line(self, x1, y1, x2, y2, color=(0, 0, 0), width=0.5):
        self.pdf.set_draw_color(*color); self.pdf.set_line_width(width)
        self.pdf.line(x1, y1, x2, y2)
    def poly(self, pts, fill=None, draw=None):
        if fill: self.pdf.set_fill_color(*fill)
        if draw: self.pdf.set_draw_color(*draw)
        self.pdf.polygon(pts, "DF" if fill and draw else "F" if fill else "D")
    def width(self, s, size=9, bold=False):
        self.pdf.set_font("Helvetica", "B" if bold else "", size)
        return self.pdf.get_string_width(_lat(s))
    def save(self, path): self.pdf.output(path)

def make_pdf_engine(paper):
    try:
        return FpdfAdapter(paper), "fpdf2"
    except Exception:
        w, h = (1191, 842) if paper == "A3" else (842, 595)
        return MiniPDF(w, h), "built-in"

def _trunc(pdf, s, maxw, size, bold=False):
    s = str(s)
    if pdf.width(s, size, bold) <= maxw: return s
    while s and pdf.width(s + "..", size, bold) > maxw: s = s[:-1]
    return s + ".."

def build_pdf(P, path, opts, money):
    s = schedule(P)
    pdf, engine = make_pdf_engine(opts.get("paper", "A4"))
    W, H = pdf.page_size(); M = 36; UW = W - 2 * M
    y = M
    def footer():
        pdf.text(W - M - 90, H - 20, f"Page {pdf.page_no()}", 8, color=(120, 120, 120))
        pdf.text(M, H - 20, f"{APP_NAME} {VERSION} — {P['name']}", 8, color=(120, 120, 120))
    def new_page():
        footer(); pdf.add_page(); return M
    def ensure(h):
        nonlocal y
        if y + h > H - 34: y = new_page()
    pdf.text(M, y, P["name"], 16, True); y += 22
    pdf.text(M, y, f"Manager: {P.get('manager') or '—'}   Start: {dstr(s['pstart'])}   "
                   f"Finish: {dstr(s['finish'])}   Status: {dstr(s['status_d'])}   "
                   f"Currency: {P['currency']}   Generated: {NOW_ISO()}", 9); y += 14
    pdf.text(M, y, f"Tasks: {len(P['tasks'])}   Critical: {s['crit_count']}   "
                   f"Complete: {s['pct']:.1f}%   Cost: {money(s['cost'])}   "
                   f"Baseline: {money(s['base_cost']) if P.get('baseline') else '—'}", 9); y += 18
    if opts.get("ev") and P.get("baseline"):
        pdf.text(M, y, "Earned value", 11, True); y += 14
        spi = f"{s['spi']:.2f}" if s["spi"] is not None else "—"
        cpi = f"{s['cpi']:.2f}" if s["cpi"] is not None else "—"
        pdf.text(M, y, f"PV {money(s['pv'])}   EV {money(s['ev'])}   AC {money(s['ac'])}   "
                       f"SV {money(s['sv'])}   CV {money(s['cv'])}   SPI {spi}   CPI {cpi}   "
                       f"EAC {money(s['eac'])}", 9); y += 16
    if opts.get("table"):
        cols = [("ID", 26), ("WBS", 42), ("Task", 236), ("Dur", 36), ("Start", 60),
                ("Finish", 60), ("%", 30), ("Cost", 76), ("Resources", UW - 566)]
        def thead():
            nonlocal y
            ensure(16)
            pdf.rect(M, y, UW, 13, fill=(230, 230, 230))
            x = M
            for name, w in cols:
                pdf.text(x + 3, y + 2.5, name, 8, True); x += w
            y += 14
        thead()
        for i, t in enumerate(P["tasks"], 1):
            if y + 12 > H - 34: y = new_page(); thead()
            r = s["tasks"][t["uid"]]
            summ = t["uid"] in s["summary"]
            names = ", ".join(s["byres"][a["res"]]["name"] for a in s["asg_by"].get(t["uid"], [])
                              if a["res"] in s["byres"])
            vals = [str(i), s["wbs"][t["uid"]], "  " * (t["level"] - 1) + t["name"],
                    dur_str(r["dur_f"]), dstr(r["es"]), dstr(r["ef"]),
                    f"{r['pct']:.0f}", money(r["cost"]), names]
            x = M
            for (name, w), v in zip(cols, vals):
                bold = summ and name in ("Task", "WBS")
                col = (180, 40, 40) if (name == "Task" and r["crit"] and not summ) else (0, 0, 0)
                pdf.text(x + 3, y + 1.5, _trunc(pdf, v, w - 6, 8, bold), 8, bold, col)
                x += w
            pdf.line(M, y + 11.5, M + UW, y + 11.5, (225, 225, 225), 0.4)
            y += 12
        y += 8
    if opts.get("gantt") and P["tasks"]:
        origin = min(s["pstart"], min(r["es"] for r in s["tasks"].values())) - timedelta(days=2)
        end = max(s["finish"], s["status_d"]) + timedelta(days=4)
        span = (end - origin).days + 1
        per_page = 84 if W < 1000 else 120
        rowh = 13; header_h = 40
        rows_per = max(5, int((H - M - header_h - 40) / rowh))
        chunks = [(origin + timedelta(days=i), min(per_page, span - i))
                  for i in range(0, span, per_page)]
        vis = list(P["tasks"])
        for d0, nd in chunks:
            for r0 in range(0, len(vis), rows_per):
                y = new_page()
                pdf.text(M, y, f"Gantt — {dstr(d0)} to {dstr(d0 + timedelta(days=nd - 1))}", 11, True)
                y += 16
                px = UW / nd; top = y
                d = d0.replace(day=1)
                while d <= d0 + timedelta(days=nd):
                    nxt = (d.replace(day=28) + timedelta(days=4)).replace(day=1)
                    x0 = max(0, (d - d0).days) * px; x1 = min(nd, (nxt - d0).days) * px
                    if x1 > x0:
                        pdf.rect(M + x0, top, x1 - x0, 12, draw=(200, 200, 200))
                        pdf.text(M + x0 + 3, top + 1.5, d.strftime("%b %Y"), 8, True)
                    d = nxt
                for k in range(0, nd, 7):
                    dd = d0 + timedelta(days=k)
                    pdf.text(M + k * px + 1, top + 14, dd.strftime("%d"), 7, color=(110, 110, 110))
                y = top + header_h - 12
                block = vis[r0:r0 + rows_per]
                for j, t in enumerate(block):
                    ry = y + j * rowh
                    pdf.line(M, ry + rowh - 1, M + UW, ry + rowh - 1, (235, 235, 235), 0.3)
                    pdf.text(M + 2, ry + 2, _trunc(pdf, f"{r0 + j + 1}. {t['name']}", 150, 7), 7)
                gx0 = M + 160; gw = UW - 160; px = gw / nd
                for j, t in enumerate(block):
                    r = s["tasks"][t["uid"]]; ry = y + j * rowh + 3
                    bx0 = (r["es"] - d0).days * px; bx1 = ((r["ef"] - d0).days + 1) * px
                    if bx1 < 0 or bx0 > gw: continue
                    bx0 = max(0, bx0); bx1 = min(gw, bx1)
                    if t["uid"] in s["summary"]:
                        pdf.rect(gx0 + bx0, ry + 2, max(2, bx1 - bx0), 3, fill=(43, 43, 43))
                    elif r["span"] == 0:
                        cx = gx0 + bx0 + px / 2; cy = ry + 4
                        pdf.poly([(cx, cy - 4), (cx + 4, cy), (cx, cy + 4), (cx - 4, cy)],
                                 fill=(201, 59, 59) if r["crit"] else (43, 43, 43))
                    else:
                        col = (201, 59, 59) if r["crit"] else (63, 111, 181)
                        pdf.rect(gx0 + bx0, ry, max(2, bx1 - bx0), 7, fill=col)
                        if r["pct"] > 0:
                            pdf.rect(gx0 + bx0, ry + 2, max(1, (bx1 - bx0) * r["pct"] / 100), 3,
                                     fill=(29, 63, 110))
                ti = (s["status_d"] - d0).days
                if 0 <= ti < nd:
                    pdf.line(gx0 + ti * px + px / 2, y - 4, gx0 + ti * px + px / 2,
                             y + len(block) * rowh, (30, 125, 50), 0.8)
                y += len(block) * rowh + 6
                pdf.text(M, y, "Blue: normal   Red: critical   Black band: summary   Diamond: milestone   "
                               "Dark inner bar: progress   Green line: status date", 7, color=(110, 110, 110))
    if opts.get("resources") and P["resources"]:
        y = new_page()
        pdf.text(M, y, "Resources", 12, True); y += 18
        cols = [("Name", 200), ("Type", 60), ("Group", 90), ("Std rate", 70),
                ("Max units", 64), ("Work (h)", 70), ("Cost", 90), ("Overallocated", UW - 644)]
        pdf.rect(M, y, UW, 13, fill=(230, 230, 230)); x = M
        for n, w in cols: pdf.text(x + 3, y + 2.5, n, 8, True); x += w
        y += 14
        rw = {}; rc = {}
        for a in P["assignments"]:
            rr = s["byres"].get(a["res"]); r = s["tasks"].get(a["task"])
            if not rr or not r: continue
            if rr["type"] == "work":
                hrs = float(a["work"]) if a.get("work") is not None else r["dur_f"] * P["hours_per_day"] * a["units"] / 100
                rw[a["res"]] = rw.get(a["res"], 0) + hrs
                rc[a["res"]] = rc.get(a["res"], 0) + hrs * rr["std_rate"]
            elif rr["type"] == "material":
                rc[a["res"]] = rc.get(a["res"], 0) + a["units"] * rr["std_rate"]
            else:
                rc[a["res"]] = rc.get(a["res"], 0) + float(a.get("cost") if a.get("cost") is not None else rr["cost_use"])
        for r in P["resources"]:
            if y + 12 > H - 34: y = new_page()
            ov = "YES" if r["uid"] in s["over_info"] else ""
            vals = [r["name"], r["type"], r.get("group", ""), money(r["std_rate"]),
                    f"{r['max_units']:g}%" if r["type"] == "work" else "—",
                    f"{rw.get(r['uid'], 0):.1f}" if r["type"] == "work" else "—",
                    money(rc.get(r["uid"], 0)), ov]
            x = M
            for (n, w), v in zip(cols, vals):
                col = (180, 40, 40) if n == "Overallocated" and v else (0, 0, 0)
                pdf.text(x + 3, y + 1.5, _trunc(pdf, v, w - 6, 8), 8, False, col); x += w
            pdf.line(M, y + 11.5, M + UW, y + 11.5, (225, 225, 225), 0.4); y += 12
    if opts.get("warns") and s["warns"]:
        y = new_page() if y > H - 120 else y + 10
        pdf.text(M, y, "Warnings & diagnostics", 12, True); y += 16
        for u, msg in s["warns"][:120]:
            if y + 11 > H - 34: y = new_page()
            name = s["by"].get(u, {}).get("name", "?")
            pdf.text(M, y, _trunc(pdf, f"[{s['id_map'].get(u,'?')}] {name}: {msg}", UW, 8), 8)
            y += 11
    footer()
    pdf.save(path)
    return engine

# ---------------------------------------------------------------- network
def http_get(url, timeout=10, max_bytes=2_000_000, data=None, ctype=None):
    headers = {"User-Agent": UA, "Accept": "application/json, text/html, */*",
               "Accept-Encoding": "gzip"}
    if ctype: headers["Content-Type"] = ctype
    req = urllib.request.Request(url, headers=headers, data=data)
    with urllib.request.urlopen(req, timeout=timeout, context=SSL_CTX) as r:
        raw = r.read(max_bytes)
        if "gzip" in (r.headers.get("Content-Encoding") or "").lower():
            try: raw = gzip.decompress(raw)
            except Exception:
                try: raw = zlib.decompressobj(16 + zlib.MAX_WBITS).decompress(raw)
                except Exception: pass
        code = r.getcode()
    return raw.decode("utf-8", errors="replace"), code

def cache_get(key, ttl):
    d = load_json(os.path.join(DATA_DIR, "cache", key + ".json"), None)
    if d and time.time() - d.get("ts", 0) < ttl: return d.get("data")
    return None

def cache_set(key, data):
    save_json(os.path.join(DATA_DIR, "cache", key + ".json"), {"ts": time.time(), "data": data})

def sniff_project(text):
    t = text.lstrip("\ufeff \t\r\n")
    if t.startswith("{"):
        P = json.loads(t)
        if "tasks" in P: return normalize_project(P)
        raise ValueError("JSON is not a project file")
    if t.startswith("<"): return import_xml(t)
    return import_csv(t)

# ---------------------------------------------------------------- dialogs
class TaskDialog(tk.Toplevel):
    def __init__(self, app, task):
        super().__init__(app.root)
        self.app = app; self.task = task; self.result = None
        self.title(f"Task — {task['name']}")
        self.transient(app.root); self.grab_set(); self.geometry("680x520")
        nb = ttk.Notebook(self); nb.pack(fill="both", expand=True, padx=8, pady=8)
        g = ttk.Frame(nb, padding=10); nb.add(g, text="General")
        ttk.Label(g, text="Name").grid(row=0, column=0, sticky="w")
        self.name = ttk.Entry(g, width=52); self.name.grid(row=0, column=1, columnspan=3, sticky="we", pady=2)
        self.name.insert(0, task["name"])
        ttk.Label(g, text="Duration").grid(row=1, column=0, sticky="w")
        self.dur = ttk.Entry(g, width=10); self.dur.grid(row=1, column=1, sticky="w")
        self.dur.insert(0, dur_str(task["duration"]))
        self.ms = tk.BooleanVar(value=task["duration"] <= 0)
        ttk.Checkbutton(g, text="Milestone", variable=self.ms,
                        command=lambda: self.dur.configure(state="disabled" if self.ms.get() else "normal")
                        ).grid(row=1, column=2, sticky="w")
        if self.ms.get(): self.dur.configure(state="disabled")
        ttk.Label(g, text="% complete").grid(row=2, column=0, sticky="w")
        self.pct = ttk.Entry(g, width=10); self.pct.grid(row=2, column=1, sticky="w")
        self.pct.insert(0, f"{task['pct']:g}")
        ttk.Label(g, text="Priority").grid(row=2, column=2, sticky="e")
        self.prio = ttk.Entry(g, width=8); self.prio.grid(row=2, column=3, sticky="w")
        self.prio.insert(0, str(task.get("priority", 500)))
        self.manual = tk.BooleanVar(value=bool(task.get("manual")))
        ttk.Checkbutton(g, text="Manually scheduled", variable=self.manual).grid(row=3, column=0, columnspan=2, sticky="w")
        ttk.Label(g, text="Manual start").grid(row=4, column=0, sticky="w")
        self.mstart = ttk.Entry(g, width=14); self.mstart.grid(row=4, column=1, sticky="w")
        self.mstart.insert(0, task.get("manual_start") or "")
        ttk.Label(g, text="Deadline").grid(row=5, column=0, sticky="w")
        self.deadline = ttk.Entry(g, width=14); self.deadline.grid(row=5, column=1, sticky="w")
        self.deadline.insert(0, task.get("deadline") or "")
        ttk.Label(g, text="Fixed cost").grid(row=5, column=2, sticky="e")
        self.fc = ttk.Entry(g, width=10); self.fc.grid(row=5, column=3, sticky="w")
        self.fc.insert(0, f"{task.get('fixed_cost', 0):g}")
        ttk.Label(g, text="Dates: YYYY-MM-DD or DD/MM/YYYY. Durations: 4d, 2w, 0.5").grid(
            row=6, column=0, columnspan=4, sticky="w", pady=(8, 0))
        p = ttk.Frame(nb, padding=8); nb.add(p, text="Predecessors")
        self.preds = [dict(x) for x in task["preds"]]
        self.ptree = ttk.Treeview(p, columns=("id", "name", "type", "lag"), show="headings", height=7)
        for c, w in (("id", 40), ("name", 300), ("type", 60), ("lag", 70)):
            self.ptree.heading(c, text=c.capitalize()); self.ptree.column(c, width=w)
        self.ptree.pack(fill="both", expand=True)
        pf = ttk.Frame(p); pf.pack(fill="x", pady=4)
        ttk.Label(pf, text="Task").pack(side="left")
        excluded = {task["uid"], *descendants(app.P, task["uid"])}
        self.pred_pool = [(t["uid"], f"{app.sched['id_map'][t['uid']]} — {t['name']}")
                          for t in app.P["tasks"] if t["uid"] not in excluded]
        self.pcb = ttk.Combobox(pf, state="readonly", width=34, values=[x[1] for x in self.pred_pool])
        self.pcb.pack(side="left", padx=4)
        if self.pred_pool: self.pcb.current(0)
        self.ptype = ttk.Combobox(pf, state="readonly", width=5, values=list(LINK_TYPES))
        self.ptype.pack(side="left"); self.ptype.set(app.S.get("default_link", "FS"))
        self.plag = ttk.Entry(pf, width=6); self.plag.pack(side="left", padx=4); self.plag.insert(0, "0")
        ttk.Button(pf, text="Add", command=self.add_pred).pack(side="left")
        ttk.Button(pf, text="Remove", command=self.del_pred).pack(side="left", padx=4)
        self.fill_preds()
        r = ttk.Frame(nb, padding=8); nb.add(r, text="Resources")
        self.asgs = [dict(a) for a in app.P["assignments"] if a["task"] == task["uid"]]
        self.atree = ttk.Treeview(r, columns=("res", "units", "work", "cost"), show="headings", height=7)
        for c, w in (("res", 260), ("units", 110), ("work", 90), ("cost", 100)):
            self.atree.heading(c, text={"res": "Resource", "units": "Units / Qty", "work": "Work h", "cost": "Cost"}[c])
            self.atree.column(c, width=w)
        self.atree.pack(fill="both", expand=True)
        rf = ttk.Frame(r); rf.pack(fill="x", pady=4)
        self.rpool = app.P["resources"]
        self.rcb = ttk.Combobox(rf, state="readonly", width=30,
                                values=[f"{x['name']} ({x['type']})" for x in self.rpool])
        self.rcb.pack(side="left")
        if self.rpool: self.rcb.current(0)
        self.runits = ttk.Entry(rf, width=8); self.runits.pack(side="left", padx=4); self.runits.insert(0, "100")
        ttk.Label(rf, text="% / qty / cost").pack(side="left")
        ttk.Button(rf, text="Assign", command=self.add_asg).pack(side="left", padx=4)
        ttk.Button(rf, text="Remove", command=self.del_asg).pack(side="left")
        ttk.Label(r, text="Work: units %. Material: total quantity. Cost: amount.").pack(anchor="w")
        self.fill_asgs()
        a = ttk.Frame(nb, padding=10); nb.add(a, text="Advanced")
        ttk.Label(a, text="Constraint").grid(row=0, column=0, sticky="w")
        self.ct = ttk.Combobox(a, state="readonly", width=8, values=list(CONSTRAINTS))
        self.ct.grid(row=0, column=1, sticky="w"); self.ct.set((task.get("constraint") or {}).get("type", "ASAP"))
        ttk.Label(a, text="Constraint date").grid(row=0, column=2, sticky="e", padx=(10, 2))
        self.cd = ttk.Entry(a, width=14); self.cd.grid(row=0, column=3, sticky="w")
        self.cd.insert(0, (task.get("constraint") or {}).get("date") or "")
        ttk.Label(a, text="Actual start").grid(row=1, column=0, sticky="w", pady=4)
        self.ast = ttk.Entry(a, width=14); self.ast.grid(row=1, column=1, sticky="w")
        self.ast.insert(0, task.get("actual_start") or "")
        ttk.Label(a, text="Actual finish").grid(row=1, column=2, sticky="e", padx=(10, 2))
        self.af = ttk.Entry(a, width=14); self.af.grid(row=1, column=3, sticky="w")
        self.af.insert(0, task.get("actual_finish") or "")
        ttk.Label(a, text="Actual cost (blank = auto)").grid(row=2, column=0, columnspan=2, sticky="w")
        self.ac = ttk.Entry(a, width=12); self.ac.grid(row=2, column=2, sticky="w")
        if task.get("actual_cost") is not None: self.ac.insert(0, f"{task['actual_cost']:g}")
        lf = task.get("level_floor")
        ttk.Label(a, text=f"Leveling delay until: {dstr(lf) if lf else '—'}").grid(
            row=3, column=0, columnspan=3, sticky="w", pady=4)
        ttk.Button(a, text="Clear leveling delay", command=self.clear_floor).grid(row=3, column=3, sticky="w")
        n = ttk.Frame(nb, padding=8); nb.add(n, text="Notes")
        self.notes = tk.Text(n, wrap="word", height=12); self.notes.pack(fill="both", expand=True)
        self.notes.insert("1.0", task.get("notes", ""))
        bf = ttk.Frame(self); bf.pack(fill="x", padx=8, pady=(0, 8))
        ttk.Button(bf, text="OK", command=self.ok).pack(side="right")
        ttk.Button(bf, text="Cancel", command=self.destroy).pack(side="right", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
        self.name.focus_set()
    def clear_floor(self):
        self.task["level_floor"] = None
        self.app.push_undo(); self.app.changed()
    def fill_preds(self):
        self.ptree.delete(*self.ptree.get_children())
        im = self.app.sched["id_map"]
        for i, pr in enumerate(self.preds):
            name = self.app.sched["by"].get(pr["uid"], {}).get("name", "?")
            self.ptree.insert("", "end", iid=str(i),
                              values=(im.get(pr["uid"], "?"), name, pr["type"], lag_str(pr["lag"]) or "0"))
    def add_pred(self):
        i = self.pcb.current()
        if i < 0: return
        uid = self.pred_pool[i][0]
        if any(p["uid"] == uid for p in self.preds): return
        self.preds.append({"uid": uid, "type": self.ptype.get(), "lag": pnum(self.plag.get(), 0)})
        self.fill_preds()
    def del_pred(self):
        s = self.ptree.selection()
        if s: self.preds.pop(int(s[0])); self.fill_preds()
    def fill_asgs(self):
        self.atree.delete(*self.atree.get_children())
        byres = {r["uid"]: r for r in self.app.P["resources"]}
        for i, a in enumerate(self.asgs):
            rr = byres.get(a["res"])
            if not rr: continue
            u = f"{a['units']:g}%" if rr["type"] == "work" else \
                f"{a['units']:g} {rr.get('label','')}" if rr["type"] == "material" else self.app.money(a["units"])
            self.atree.insert("", "end", iid=str(i),
                              values=(rr["name"], u, f"{a['work']:g}" if a.get("work") is not None else "auto",
                                      self.app.money(a["cost"]) if a.get("cost") is not None else "auto"))
    def add_asg(self):
        i = self.rcb.current()
        if i < 0: return
        rr = self.rpool[i]
        units = pnum(self.runits.get(), 100)
        a = mk_asg(self.app.P, self.task["uid"], rr["uid"], units)
        if rr["type"] == "cost": a["cost"] = units; a["units"] = 0
        self.asgs.append(a); self.fill_asgs()
    def del_asg(self):
        s = self.atree.selection()
        if s: self.asgs.pop(int(s[0])); self.fill_asgs()
    def ok(self):
        name = self.name.get().strip()
        if not name: messagebox.showerror("Invalid", "Name is required.", parent=self); return
        week = len(self.app.P["workweek"])
        dur = 0.0 if self.ms.get() else dur_parse(self.dur.get(), week)
        if dur is None or dur < 0: messagebox.showerror("Invalid", "Duration invalid.", parent=self); return
        pct = pnum(self.pct.get(), 0)
        if pct is None or not 0 <= pct <= 100: messagebox.showerror("Invalid", "% must be 0–100.", parent=self); return
        for label, w in (("Manual start", self.mstart), ("Deadline", self.deadline),
                         ("Constraint date", self.cd), ("Actual start", self.ast), ("Actual finish", self.af)):
            v = w.get().strip()
            if v and not dparse(v):
                messagebox.showerror("Invalid", f"{label}: cannot parse date.", parent=self); return
        ct = self.ct.get(); cd = self.cd.get().strip()
        if ct != "ASAP" and not cd:
            messagebox.showerror("Invalid", "Constraint needs a date.", parent=self); return
        t = self.task
        t["name"] = name; t["duration"] = dur; t["pct"] = pct
        t["priority"] = int(pnum(self.prio.get(), 500))
        t["manual"] = bool(self.manual.get())
        t["manual_start"] = dparse(self.mstart.get()).isoformat() if self.mstart.get().strip() else None
        t["deadline"] = dparse(self.deadline.get()).isoformat() if self.deadline.get().strip() else None
        t["fixed_cost"] = pnum(self.fc.get(), 0)
        t["constraint"] = {"type": ct, "date": dparse(cd).isoformat() if cd else None}
        t["actual_start"] = dparse(self.ast.get()).isoformat() if self.ast.get().strip() else None
        t["actual_finish"] = dparse(self.af.get()).isoformat() if self.af.get().strip() else None
        t["actual_cost"] = pnum(self.ac.get(), None) if self.ac.get().strip() else None
        t["notes"] = self.notes.get("1.0", "end").rstrip()
        t["preds"] = self.preds
        self.app.P["assignments"] = [a for a in self.app.P["assignments"] if a["task"] != t["uid"]] + self.asgs
        self.result = True; self.destroy()

class ResourceDialog(tk.Toplevel):
    def __init__(self, app, res=None):
        super().__init__(app.root)
        self.app = app; self.res = res; self.result = None
        self.title("Resource")
        self.transient(app.root); self.grab_set(); self.resizable(False, False)
        f = ttk.Frame(self, padding=12); f.pack(fill="both", expand=True)
        self.w = {}
        rows = [("name", "Name"), ("group", "Group"), ("std_rate", "Standard rate (per h / per unit)"),
                ("ovt_rate", "Overtime rate"), ("cost_use", "Cost per use"),
                ("max_units", "Max units %"), ("label", "Material label (m³, kg, u…)")]
        for i, (k, l) in enumerate(rows):
            ttk.Label(f, text=l).grid(row=i, column=0, sticky="w", pady=2)
            e = ttk.Entry(f, width=22); e.grid(row=i, column=1, sticky="w")
            if res: e.insert(0, str(res.get(k, "")))
            self.w[k] = e
        ttk.Label(f, text="Type").grid(row=7, column=0, sticky="w")
        self.type = ttk.Combobox(f, state="readonly", width=12, values=["work", "material", "cost"])
        self.type.grid(row=7, column=1, sticky="w"); self.type.set(res["type"] if res else "work")
        bf = ttk.Frame(f); bf.grid(row=8, column=0, columnspan=2, pady=(10, 0), sticky="e")
        ttk.Button(bf, text="OK", command=self.ok).pack(side="left")
        ttk.Button(bf, text="Cancel", command=self.destroy).pack(side="left", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
    def ok(self):
        name = self.w["name"].get().strip()
        if not name: messagebox.showerror("Invalid", "Name required.", parent=self); return
        r = self.res or mk_res(self.app.P, name)
        r["name"] = name; r["type"] = self.type.get()
        r["group"] = self.w["group"].get().strip()
        r["std_rate"] = pnum(self.w["std_rate"].get(), 0)
        r["ovt_rate"] = pnum(self.w["ovt_rate"].get(), 0)
        r["cost_use"] = pnum(self.w["cost_use"].get(), 0)
        r["max_units"] = pnum(self.w["max_units"].get(), 100)
        r["label"] = self.w["label"].get().strip()
        self.result = r; self.destroy()

class ProjectInfoDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.app = app; self.result = None
        self.title("Project information")
        self.transient(app.root); self.grab_set(); self.resizable(False, False)
        f = ttk.Frame(self, padding=12); f.pack(fill="both", expand=True)
        P = app.P; self.w = {}
        for i, (k, l, v) in enumerate([("name", "Project name", P["name"]),
                                       ("manager", "Manager", P.get("manager", "")),
                                       ("start", "Start date", P["start"]),
                                       ("status_date", "Status date", P.get("status_date", TODAY())),
                                       ("hours_per_day", "Hours per day", P["hours_per_day"])]):
            ttk.Label(f, text=l).grid(row=i, column=0, sticky="w", pady=2)
            e = ttk.Entry(f, width=30); e.grid(row=i, column=1, sticky="w"); e.insert(0, str(v))
            self.w[k] = e
        ttk.Label(f, text="Currency").grid(row=5, column=0, sticky="w")
        self.cur = ttk.Combobox(f, state="readonly", width=8, values=["HNL", "USD", "EUR"])
        self.cur.grid(row=5, column=1, sticky="w"); self.cur.set(P.get("currency", "HNL"))
        ttk.Label(f, text="Description").grid(row=6, column=0, sticky="nw")
        self.desc = tk.Text(f, width=34, height=4); self.desc.grid(row=6, column=1, pady=2)
        self.desc.insert("1.0", P.get("description", ""))
        bf = ttk.Frame(f); bf.grid(row=7, column=0, columnspan=2, pady=(10, 0), sticky="e")
        ttk.Button(bf, text="OK", command=self.ok).pack(side="left")
        ttk.Button(bf, text="Cancel", command=self.destroy).pack(side="left", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
    def ok(self):
        sd = dparse(self.w["start"].get()); st = dparse(self.w["status_date"].get())
        hpd = pnum(self.w["hours_per_day"].get(), 8)
        if not sd or not st or not 1 <= hpd <= 24:
            messagebox.showerror("Invalid", "Check dates and hours/day (1–24).", parent=self); return
        self.result = {"name": self.w["name"].get().strip() or "Untitled",
                       "manager": self.w["manager"].get().strip(),
                       "start": sd.isoformat(), "status_date": st.isoformat(),
                       "hours_per_day": hpd, "currency": self.cur.get(),
                       "description": self.desc.get("1.0", "end").rstrip()}
        self.destroy()

class ProgressDialog(tk.Toplevel):
    def __init__(self, app, tasks):
        super().__init__(app.root)
        self.app = app; self.tasks = tasks; self.result = None
        self.title(f"Update progress — {len(tasks)} task(s)")
        self.transient(app.root); self.grab_set(); self.resizable(False, False)
        f = ttk.Frame(self, padding=12); f.pack(fill="both", expand=True)
        ttk.Label(f, text="% complete").grid(row=0, column=0, sticky="w")
        self.scale = ttk.Scale(f, from_=0, to=100, orient="horizontal", length=220,
                               command=lambda v: self.lbl.config(text=f"{float(v):.0f}%"))
        self.scale.grid(row=0, column=1, columnspan=4, sticky="we")
        self.scale.set(tasks[0]["pct"])
        self.lbl = ttk.Label(f, text=f"{tasks[0]['pct']:.0f}%"); self.lbl.grid(row=0, column=5, padx=6)
        bf0 = ttk.Frame(f); bf0.grid(row=1, column=0, columnspan=6, sticky="w", pady=4)
        for v in (0, 25, 50, 75, 100):
            ttk.Button(bf0, text=f"{v}%", width=5,
                       command=lambda x=v: (self.scale.set(x), self.lbl.config(text=f"{x}%"))).pack(side="left", padx=2)
        ttk.Label(f, text="Actual start (blank = scheduled)").grid(row=2, column=0, columnspan=3, sticky="w")
        self.ast = ttk.Entry(f, width=14); self.ast.grid(row=2, column=3, sticky="w")
        ttk.Label(f, text="Actual finish (at 100%)").grid(row=3, column=0, columnspan=3, sticky="w")
        self.af = ttk.Entry(f, width=14); self.af.grid(row=3, column=3, sticky="w")
        bf = ttk.Frame(f); bf.grid(row=4, column=0, columnspan=6, pady=(10, 0), sticky="e")
        ttk.Button(bf, text="Apply", command=self.ok).pack(side="left")
        ttk.Button(bf, text="Cancel", command=self.destroy).pack(side="left", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
    def ok(self):
        ast = self.ast.get().strip(); af = self.af.get().strip()
        if ast and not dparse(ast): messagebox.showerror("Invalid", "Actual start date.", parent=self); return
        if af and not dparse(af): messagebox.showerror("Invalid", "Actual finish date.", parent=self); return
        self.result = {"pct": round(float(self.scale.get())),
                       "ast": dparse(ast).isoformat() if ast else None,
                       "af": dparse(af).isoformat() if af else None}
        self.destroy()

class PDFDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.app = app; self.result = None
        self.title("Export PDF")
        self.transient(app.root); self.grab_set(); self.resizable(False, False)
        f = ttk.Frame(self, padding=12); f.pack(fill="both", expand=True)
        opts = app.S.get("pdf", {}); self.vars = {}
        for i, (k, l) in enumerate([("table", "Task table"), ("gantt", "Gantt chart pages"),
                                    ("resources", "Resource table"), ("ev", "Earned value & summary"),
                                    ("warns", "Warnings & diagnostics")]):
            v = tk.BooleanVar(value=bool(opts.get(k, True)))
            ttk.Checkbutton(f, text=l, variable=v).grid(row=i, column=0, columnspan=2, sticky="w")
            self.vars[k] = v
        ttk.Label(f, text="Paper").grid(row=5, column=0, sticky="w", pady=4)
        self.paper = ttk.Combobox(f, state="readonly", width=6, values=["A4", "A3"])
        self.paper.grid(row=5, column=1, sticky="w"); self.paper.set(opts.get("paper", "A4"))
        try:
            import fpdf  # noqa
            eng = "Engine: fpdf2"
        except Exception:
            eng = "Engine: built-in writer (pip install fpdf2 for typographic metrics)"
        ttk.Label(f, text=eng).grid(row=6, column=0, columnspan=2, sticky="w", pady=(6, 0))
        bf = ttk.Frame(f); bf.grid(row=7, column=0, columnspan=2, pady=(10, 0), sticky="e")
        ttk.Button(bf, text="Export…", command=self.ok).pack(side="left")
        ttk.Button(bf, text="Cancel", command=self.destroy).pack(side="left", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
    def ok(self):
        self.result = {k: bool(v.get()) for k, v in self.vars.items()}
        self.result["paper"] = self.paper.get()
        self.destroy()

# ---------------------------------------------------------------- Gantt view
ROW_H = 24
ALL_COLS = ("id", "ind", "wbs", "dur", "start", "finish", "pred", "pct", "res",
            "cost", "work", "float", "ffloat", "constraint", "deadline",
            "act_start", "act_finish", "base_start", "base_finish", "base_cost",
            "var_finish", "var_cost")
COL_META = {
    "id": ("ID", 36, "e"), "ind": ("", 34, "center"), "wbs": ("WBS", 56, "w"),
    "dur": ("Dur", 52, "e"), "start": ("Start", 82, "center"), "finish": ("Finish", 82, "center"),
    "pred": ("Pred", 84, "w"), "pct": ("%", 44, "e"), "res": ("Resources", 150, "w"),
    "cost": ("Cost", 92, "e"), "work": ("Work h", 64, "e"), "float": ("Float", 48, "e"),
    "ffloat": ("FF", 42, "e"), "constraint": ("Constraint", 92, "w"), "deadline": ("Deadline", 82, "center"),
    "act_start": ("Act. start", 82, "center"), "act_finish": ("Act. finish", 82, "center"),
    "base_start": ("Base start", 82, "center"), "base_finish": ("Base finish", 82, "center"),
    "base_cost": ("Base cost", 92, "e"), "var_finish": ("Fin var d", 62, "e"),
    "var_cost": ("Cost var", 92, "e"),
}
VIEWS = {
    "Entry": ["id", "ind", "dur", "start", "finish", "pred", "pct", "res", "cost"],
    "Schedule": ["id", "ind", "wbs", "dur", "start", "finish", "pred", "float", "ffloat", "constraint", "deadline"],
    "Cost": ["id", "ind", "cost", "work", "base_cost", "var_cost", "res"],
    "Tracking": ["id", "ind", "pct", "act_start", "act_finish", "base_start", "base_finish", "var_finish", "dur"],
}
ZOOMS = [("Days", 34), ("Weeks", 14), ("Months", 6), ("Quarter", 3)]

class GanttView(ttk.Frame):
    def __init__(self, app, master):
        super().__init__(master)
        self.app = app
        self.collapsed = set()
        self.day_w = 14
        self.drag = None
        self._sel_uid = None
        self._anchor_date = None
        self._origin = None
        self._width = 1
        self._did_initial = False
        self._row_index = {}
        self._tree_drag = None
        paned = tk.PanedWindow(self, orient="horizontal", sashwidth=6)
        vbar = ttk.Scrollbar(self, orient="vertical")
        vbar.pack(side="right", fill="y")
        paned.pack(side="left", fill="both", expand=True)
        left = ttk.Frame(paned)
        self.tree = ttk.Treeview(left, columns=ALL_COLS, show="tree headings", selectmode="extended")
        self.tree.heading("#0", text="Task name", command=lambda: self.app.sort_by("name"))
        self.tree.column("#0", width=280, anchor="w")
        for c in ALL_COLS:
            t, w, a = COL_META[c]
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a, stretch=(c == "res"))
        self.tree.pack(fill="both", expand=True)
        self.tree.tag_configure("summary", font=self.app.bold_font)
        self.tree.tag_configure("over", foreground="#b02020")
        paned.add(left, minsize=360)
        right = ttk.Frame(paned)
        self.header = tk.Canvas(right, height=42, bg="white", highlightthickness=0)
        self.header.pack(fill="x")
        self.canvas = tk.Canvas(right, bg="white", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)
        self.hbar = ttk.Scrollbar(right, orient="horizontal", command=self._xscroll)
        self.hbar.pack(fill="x")
        paned.add(right, minsize=380)
        self.vbar = vbar
        vbar.configure(command=self._yscroll)
        self.tree.configure(yscrollcommand=self._tree_y)
        self.canvas.configure(yscrollcommand=self._canvas_y, xscrollcommand=self._canvas_x,
                              yscrollincrement=ROW_H, xscrollincrement=1)
        for w in (self.tree, self.canvas, self.header):
            w.bind("<MouseWheel>", self._wheel)
            w.bind("<Shift-MouseWheel>", self._hwheel)
            w.bind("<Button-4>", lambda e: self._wheel(e, 120) or "break")
            w.bind("<Button-5>", lambda e: self._wheel(e, -120) or "break")
        self.canvas.bind("<Control-MouseWheel>", self._ctrl_wheel)
        self.tree.bind("<<TreeviewSelect>>", self._tree_select)
        self.tree.bind("<<TreeviewOpen>>", lambda e: self._toggle(True))
        self.tree.bind("<<TreeviewClose>>", lambda e: self._toggle(False))
        self.tree.bind("<Double-1>", lambda e: self.app.task_info())
        self.tree.bind("<Return>", lambda e: self.app.task_info())
        self.tree.bind("<ButtonPress-1>", self._tree_press, add="+")
        self.tree.bind("<B1-Motion>", self._tree_motion)
        self.tree.bind("<ButtonRelease-1>", self._tree_release, add="+")
        self.canvas.bind("<ButtonPress-1>", self._press)
        self.canvas.bind("<B1-Motion>", self._motion)
        self.canvas.bind("<ButtonRelease-1>", self._release)
        self.canvas.bind("<Motion>", self._hover)
        self.canvas.bind("<Double-Button-1>", lambda e: self.app.task_info())
        self.canvas.bind("<Button-3>", self._context)
        self.set_view(app.S.get("view", "Entry"))
    # ---- scrolling sync
    def _yscroll(self, *args):
        self.tree.yview(*args); self.canvas.yview(*args)
    def _tree_y(self, a, b):
        self.vbar.set(a, b); self.canvas.yview_moveto(a)
    def _canvas_y(self, a, b):
        self.vbar.set(a, b); self.tree.yview_moveto(a)
    def _xscroll(self, *args):
        self.canvas.xview(*args); self.header.xview(*args)
    def _canvas_x(self, a, b):
        self.hbar.set(a, b); self.header.xview_moveto(a)
    def _wheel(self, e, delta=None):
        d = delta if delta is not None else e.delta
        step = -1 if d > 0 else 1
        self.tree.yview_scroll(step * 2, "units"); self.canvas.yview_scroll(step * 2, "units")
        return "break"
    def _hwheel(self, e):
        step = -24 if e.delta > 0 else 24
        self.canvas.xview_scroll(step, "units"); self.header.xview_scroll(step, "units")
        return "break"
    def _ctrl_wheel(self, e):
        self.set_zoom(self.day_w * (1.25 if e.delta > 0 else 0.8), anchor_x=e.x)
        return "break"
    def set_zoom(self, w, anchor_x=None):
        w = max(2.5, min(60, w))
        if self._origin:
            ax = anchor_x if anchor_x is not None else self.canvas.winfo_width() // 2
            date_at = self._origin + timedelta(days=self.canvas.canvasx(ax) / self.day_w)
            self.day_w = w
            self.draw()
            self._move_x((date_at - self._origin).days * self.day_w - ax)
        else:
            self.day_w = w; self.draw()
    def _move_x(self, px):
        total = max(1, self._width)
        self.canvas.xview_moveto(max(0, px) / total)
        self.header.xview_moveto(max(0, px) / total)
    def scroll_to(self, d, frac=0.3):
        if not self._origin: return
        self._move_x((d - self._origin).days * self.day_w - self.canvas.winfo_width() * frac)
    def set_view(self, name):
        self.tree.configure(displaycolumns=VIEWS.get(name, VIEWS["Entry"]))
    # ---- visible rows
    def _filtering(self):
        return self.app.filter_var.get() != "All tasks" or bool(self.app.search_var.get().strip())
    def visible(self):
        s = self.app.sched
        filt = self.app.filter_var.get(); q = self.app.search_var.get().strip().lower()
        filtering = self._filtering()
        out = []; hidden_level = None
        for t in self.app.P["tasks"]:
            u = t["uid"]; r = s["tasks"][u]
            if not filtering:
                if hidden_level is not None:
                    if t["level"] > hidden_level: continue
                    hidden_level = None
                if u in self.collapsed and u in s["summary"]:
                    hidden_level = t["level"]
            if filtering and not self.app.task_passes(t, r, filt, q): continue
            out.append(t)
        return out
    def _toggle(self, opened):
        sel = self.tree.focus()
        if not sel: return
        u = int(sel)
        if opened: self.collapsed.discard(u)
        else: self.collapsed.add(u)
        self.draw()
    # ---- refresh
    def refresh(self):
        s = self.app.sched; app = self.app
        if self.canvas.winfo_width() > 10 and self._origin:
            self._anchor_date = self._origin + timedelta(days=self.canvas.canvasx(0) / self.day_w)
        sel = [int(i) for i in self.tree.selection()]
        self.tree.delete(*self.tree.get_children())
        vis = self.visible()
        filtering = self._filtering()
        base = (app.P.get("baseline") or {}).get("tasks", {})
        over_uids = set()
        for info in s["over_info"].values(): over_uids.update(info["tasks"])
        parent_stack = {}
        for t in vis:
            u = t["uid"]; r = s["tasks"][u]
            names = ", ".join(s["byres"][a["res"]]["name"] for a in s["asg_by"].get(u, []) if a["res"] in s["byres"])
            ind = ""
            if r["crit"] and u not in s["summary"]: ind += "!"
            if t.get("manual"): ind += "M"
            if (t.get("constraint") or {}).get("type", "ASAP") != "ASAP": ind += "C"
            if t.get("deadline"): ind += "D"
            if t.get("notes"): ind += "N"
            b = base.get(str(u))
            varf = (r["ef"] - dparse(b["finish"])).days if b and dparse(b.get("finish")) else ""
            varc = r["cost"] - float(b.get("cost", 0)) if b else None
            vals = {"id": s["id_map"][u], "ind": ind, "wbs": s["wbs"][u],
                    "dur": dur_str(r["dur_f"]), "start": dstr(r["es"]), "finish": dstr(r["ef"]),
                    "pred": ",".join(pred_str(p, s["id_map"]) for p in t["preds"]),
                    "pct": f"{r['pct']:.0f}%", "res": names,
                    "cost": app.money(r["cost"]), "work": f"{r['work']:.1f}",
                    "float": r["float"], "ffloat": r.get("free_float", ""),
                    "constraint": (t.get("constraint") or {}).get("type", "ASAP"),
                    "deadline": dstr(t.get("deadline")),
                    "act_start": dstr(t.get("actual_start")), "act_finish": dstr(t.get("actual_finish")),
                    "base_start": dstr(b.get("start")) if b else "", "base_finish": dstr(b.get("finish")) if b else "",
                    "base_cost": app.money(b.get("cost", 0)) if b else "",
                    "var_finish": varf, "var_cost": app.money(varc) if varc is not None else ""}
            tags = []
            if u in s["summary"]: tags.append("summary")
            if u in over_uids: tags.append("over")
            if filtering:
                pid = ""
                text = "  " * (t["level"] - 1) + t["name"]
            else:
                pid = parent_stack.get(t["level"] - 1, "")
                text = t["name"]
            self.tree.insert(pid, "end", iid=str(u), text=text,
                             values=tuple(vals[c] for c in ALL_COLS), tags=tags,
                             open=u not in self.collapsed)
            parent_stack[t["level"]] = str(u)
            for k in list(parent_stack):
                if k > t["level"]: del parent_stack[k]
        for u in sel:
            if self.tree.exists(str(u)): self.tree.selection_add(str(u))
        self.draw()
    # ---- drawing
    def draw(self):
        s = self.app.sched; app = self.app
        c = self.canvas; h = self.header
        c.delete("all"); h.delete("all")
        vis = self.visible()
        if not s["tasks"]:
            self._origin = None; self._width = 1
            c.configure(scrollregion=(0, 0, 1, 1))
            c.create_text(20, 20, anchor="w", text="No tasks. Use + Task or the quick-add box.")
            return
        dates = [r["es"] for r in s["tasks"].values()] + [r["ef"] for r in s["tasks"].values()]
        origin = min(min(dates), s["pstart"], date.today()) - timedelta(days=4)
        end = max(max(dates), s["status_d"], date.today()) + timedelta(days=21)
        self._origin = origin
        span = (end - origin).days + 1
        W = span * self.day_w; H = max(1, len(vis) * ROW_H)
        self._width = W
        c.configure(scrollregion=(0, 0, W, H))
        h.configure(scrollregion=(0, 0, W, 42))
        x = lambda d: (d - origin).days * self.day_w
        if self.day_w >= 5:
            d = origin
            while d <= end:
                if d.weekday() in s["ww"] and d.isoformat() in s["hol"]:
                    c.create_rectangle(x(d), 0, x(d) + self.day_w, H, fill=HOLIDAY_BG, width=0)
                    h.create_rectangle(x(d), 26, x(d) + self.day_w, 42, fill=HOLIDAY_BG, width=0)
                elif d.weekday() not in s["ww"]:
                    c.create_rectangle(x(d), 0, x(d) + self.day_w, H, fill=WEEKEND_BG, width=0)
                    h.create_rectangle(x(d), 26, x(d) + self.day_w, 42, fill=WEEKEND_BG, width=0)
                d += timedelta(days=1)
        d = origin.replace(day=1)
        while d <= end:
            nxt = (d.replace(day=28) + timedelta(days=4)).replace(day=1)
            x0, x1 = x(d), x(nxt)
            h.create_rectangle(x0, 0, x1, 20, outline=GRID)
            h.create_text((x0 + x1) / 2, 10, text=d.strftime("%B %Y"), font=self.app.small_font)
            d = nxt
        if self.day_w >= 22:
            d = origin
            while d <= end:
                h.create_rectangle(x(d), 20, x(d) + self.day_w, 42, outline=GRID)
                h.create_text(x(d) + self.day_w / 2, 26, text=str(d.day), font=self.app.small_font)
                h.create_text(x(d) + self.day_w / 2, 36, text="MTWTFSS"[d.weekday()],
                              font=self.app.small_font, fill="#777")
                d += timedelta(days=1)
        elif self.day_w >= 6:
            d = origin - timedelta(days=origin.weekday())
            while d <= end:
                h.create_rectangle(x(d), 20, x(d) + 7 * self.day_w, 42, outline=GRID)
                h.create_text(x(d) + 3, 31, anchor="w", text=d.strftime("%d %b"), font=self.app.small_font)
                d += timedelta(days=7)
        for i in range(len(vis) + 1):
            c.create_line(0, i * ROW_H, W, i * ROW_H, fill=GRID)
        if self.day_w >= 12:
            d = origin
            while d <= end:
                c.create_line(x(d), 0, x(d), H, fill="#f0f0f0")
                d += timedelta(days=1)
        self._row_index = {t["uid"]: i for i, t in enumerate(vis)}
        if self._sel_uid in self._row_index:
            i = self._row_index[self._sel_uid]
            c.create_rectangle(0, i * ROW_H, W, (i + 1) * ROW_H, fill=SEL_BG, width=0, tags="rowsel")
        base = (app.P.get("baseline") or {}).get("tasks", {})
        pos = {}
        for i, t in enumerate(vis):
            u = t["uid"]; r = s["tasks"][u]
            y = i * ROW_H + ROW_H / 2
            x0 = x(r["es"]); x1 = x(r["ef"]) + self.day_w
            pos[u] = (x0, x1, y, r)
            tag = f"t{u}"
            b = base.get(str(u))
            if b:
                bs, bf = dparse(b.get("start")), dparse(b.get("finish"))
                if bs and bf:
                    c.create_rectangle(x(bs), y + 6, x(bf) + self.day_w, y + 9,
                                       outline=BAR_BASE, width=1, tags=tag)
            if u in s["summary"]:
                c.create_rectangle(x0, y - 3, x1, y + 1, fill=BAR_SUM, width=0, tags=("bar", tag))
                c.create_polygon(x0, y + 1, x0 + 5, y + 1, x0, y + 6, fill=BAR_SUM, tags=("bar", tag))
                c.create_polygon(x1, y + 1, x1 - 5, y + 1, x1, y + 6, fill=BAR_SUM, tags=("bar", tag))
            elif r["span"] == 0:
                col = BAR_CRIT if r["crit"] else BAR_SUM
                cx = x0 + self.day_w / 2
                c.create_polygon(cx, y - 7, cx + 7, y, cx, y + 7, cx - 7, y,
                                 fill=col, outline="black", tags=("bar", tag))
            else:
                col = BAR_CRIT if r["crit"] else BAR_MANUAL if r["manual"] else BAR_NORMAL
                c.create_rectangle(x0, y - 6, x1, y + 6, fill=col, outline="#22303f", tags=("bar", tag))
                if r["pct"] > 0:
                    c.create_rectangle(x0, y - 2, x0 + (x1 - x0) * r["pct"] / 100, y + 2,
                                       fill=BAR_PROG, width=0, tags=("bar", tag))
            lbl = ", ".join(s["byres"][a["res"]]["name"] for a in s["asg_by"].get(u, [])[:3]
                            if a["res"] in s["byres"])
            if not lbl: lbl = f"{r['pct']:.0f}%" if r["pct"] else ""
            if lbl:
                c.create_text(x1 + 6, y, anchor="w", text=lbl, font=self.app.small_font, fill="#333", tags=tag)
            dl = dparse(t.get("deadline") or "")
            if dl:
                dx = x(dl) + self.day_w / 2
                missed = r["ef"] > dl
                c.create_polygon(dx - 5, y - 11, dx + 5, y - 11, dx, y - 5,
                                 fill=BAR_CRIT if missed else "#e8a020", outline="", tags=tag)
        for t in vis:
            u = t["uid"]
            if u not in pos: continue
            x0s, x1s, ys, rs = pos[u]
            for pr in s["valid_preds"].get(u, []):
                pu = pr["uid"]
                if pu not in pos: continue
                x0p, x1p, yp, rp = pos[pu]
                typ = pr["type"]
                sx = x1p if typ in ("FS", "FF") else x0p
                ex = x0s if typ in ("FS", "SS") else x1s
                out = 7 if typ in ("FS", "FF") else -7
                arr = 1 if typ in ("FS", "SS") else -1
                midx = sx + out
                if (arr == 1 and ex - 4 < midx) or (arr == -1 and ex + 4 > midx):
                    midy = yp + ROW_H / 2
                    pts = [(sx, yp), (midx, yp), (midx, midy), (ex - 7 * arr, midy),
                           (ex - 7 * arr, ys), (ex - 3 * arr, ys)]
                else:
                    pts = [(sx, yp), (midx, yp), (midx, ys), (ex - 3 * arr, ys)]
                col = LINK_CRIT if (rp["crit"] and rs["crit"]) else LINK_COLOR
                c.create_line(*[v for p in pts for v in p], fill=col, width=1)
                c.create_polygon(ex, ys, ex - 5 * arr, ys - 3, ex - 5 * arr, ys + 3, fill=col)
                if pr["lag"]:
                    c.create_text(midx + 3, (yp + ys) / 2, anchor="w", text=lag_str(pr["lag"]),
                                  font=self.app.small_font, fill=col)
        tx = x(date.today()) + self.day_w / 2
        c.create_line(tx, 0, tx, H, fill=TODAY_LINE, width=1.5)
        h.create_line(tx, 20, tx, 42, fill=TODAY_LINE, width=1.5)
        sx = x(s["status_d"]) + self.day_w / 2
        c.create_line(sx, 0, sx, H, fill=STATUS_LINE, dash=(4, 3))
        h.create_line(sx, 20, sx, 42, fill=STATUS_LINE, dash=(4, 3))
        if self._anchor_date:
            self._move_x((self._anchor_date - origin).days * self.day_w)
            self._anchor_date = None
        elif not self._did_initial:
            self.scroll_to(s["pstart"], 0.02); self._did_initial = True
    # ---- selection
    def _tree_select(self, e=None):
        sel = self.tree.selection()
        self._sel_uid = int(sel[0]) if sel else None
        self.draw()
    def select(self, uid):
        p = self.app.sched["parent"].get(uid)
        changed = False
        while p is not None:
            if p in self.collapsed: self.collapsed.discard(p); changed = True
            p = self.app.sched["parent"].get(p)
        if changed: self.refresh()
        iid = str(uid)
        if self.tree.exists(iid):
            self.tree.selection_set(iid); self.tree.see(iid); self.tree.focus(iid)
            self._sel_uid = uid; self.draw()
    def selected_uids(self):
        return [int(i) for i in self.tree.selection()]
    # ---- tree drag reorder
    def _tree_press(self, e):
        row = self.tree.identify_row(e.y)
        self._tree_drag = (int(row), e.y) if row and self.tree.identify_region(e.x, e.y) in ("tree", "cell") else None
    def _tree_motion(self, e):
        if not self._tree_drag: return
        row = self.tree.identify_row(e.y)
        if row and int(row) != self._tree_drag[0]:
            t = self.app.sched["by"].get(int(row))
            if t: self.app.status(f"Release to move after: {t['name']} (level {t['level']})")
    def _tree_release(self, e):
        if not self._tree_drag: return
        src, y0 = self._tree_drag; self._tree_drag = None
        if abs(e.y - y0) < 8: return
        row = self.tree.identify_row(e.y)
        if not row: return
        dst = int(row)
        if dst != src: self.app.move_task_block(src, dst, below=e.y > y0)
    # ---- canvas interactions
    def _uid_at(self, x, y):
        for item in self.canvas.find_overlapping(x - 2, y - 2, x + 2, y + 2):
            for tag in self.canvas.gettags(item):
                if tag.startswith("t") and tag[1:].isdigit():
                    return int(tag[1:])
        return None
    def _press(self, e):
        x = self.canvas.canvasx(e.x); y = self.canvas.canvasy(e.y)
        uid = self._uid_at(x, y)
        if uid is None:
            i = int(y // ROW_H); vis = self.visible()
            if 0 <= i < len(vis): self.select(vis[i]["uid"])
            return
        self.select(uid)
        r = self.app.sched["tasks"][uid]
        if e.state & 0x0001:  # Shift: link mode
            self.drag = {"mode": "link", "uid": uid, "x0": x, "y0": y,
                         "line": self.canvas.create_line(x, y, x, y, fill=LINK_CRIT, width=2, dash=(3, 2))}
            return
        if r["summary"]:
            return
        x0 = (r["es"] - self._origin).days * self.day_w
        x1 = (r["ef"] - self._origin).days * self.day_w + self.day_w
        mode = "move"
        if r["span"] > 0:
            if abs(x - x1) <= 6: mode = "resize_r"
            elif abs(x - x0) <= 6: mode = "resize_l"
        self.drag = {"mode": mode, "uid": uid, "x0": x, "dx": 0,
                     "es": r["es"], "ef": r["ef"], "dur": r["dur_f"],
                     "info": self.canvas.create_text(x, y - 16, text="", font=self.app.small_font,
                                                     fill="#000", anchor="w")}
    def _motion(self, e):
        if not self.drag: return
        x = self.canvas.canvasx(e.x); y = self.canvas.canvasy(e.y)
        d = self.drag
        if d["mode"] == "link":
            self.canvas.coords(d["line"], d["x0"], d["y0"], x, y)
            return
        dx = x - d["x0"]; step = dx - d["dx"]
        self.canvas.move(f"t{d['uid']}", step, 0)
        d["dx"] = dx
        k = round(dx / self.day_w)
        if d["mode"] == "move":
            txt = f"{dstr(d['es'] + timedelta(days=k))} → {dstr(d['ef'] + timedelta(days=k))}"
        elif d["mode"] == "resize_r":
            ne = d["ef"] + timedelta(days=k)
            txt = f"finish {dstr(ne)} · {self.app.sched['cal'].count(d['es'], ne)}d"
        else:
            ns = d["es"] + timedelta(days=k)
            txt = f"start {dstr(ns)} · {self.app.sched['cal'].count(ns, d['ef'])}d"
        self.canvas.itemconfigure(d["info"], text=txt)
        self.canvas.coords(d["info"], x + 10, y - 16)
    def _release(self, e):
        if not self.drag: return
        d = self.drag; self.drag = None
        x = self.canvas.canvasx(e.x); y = self.canvas.canvasy(e.y)
        app = self.app; t = app.sched["by"].get(d["uid"])
        if not t: self.draw(); return
        if d["mode"] == "link":
            self.canvas.delete(d["line"])
            target = self._uid_at(x, y)
            if target and target != d["uid"]:
                if any(p["uid"] == target for p in t["preds"]):
                    app.status("Link already exists."); self.draw(); return
                app.push_undo()
                t["preds"].append({"uid": target, "type": app.S.get("default_link", "FS"), "lag": 0})
                app.changed(); app.status(f"Linked {app.sched['id_map'][target]} → {app.sched['id_map'][t['uid']]}")
            else:
                self.draw()
            return
        self.canvas.delete(d["info"])
        k = round(d["dx"] / self.day_w)
        if k == 0: self.draw(); return
        cal = app.sched["cal"]
        app.push_undo()
        if d["mode"] == "move":
            ns = (d["es"] + timedelta(days=k)).isoformat()
            if t.get("manual"): t["manual_start"] = ns
            else: t["constraint"] = {"type": "SNET", "date": ns}
            if t["pct"] > 0 and t.get("actual_start"): t["actual_start"] = ns
        elif d["mode"] == "resize_r":
            ne = d["ef"] + timedelta(days=k)
            t["duration"] = max(0, cal.count(d["es"], ne))
        else:
            ns = d["es"] + timedelta(days=k)
            t["duration"] = max(0, cal.count(ns, d["ef"]))
            if t.get("manual"): t["manual_start"] = ns.isoformat()
            else: t["constraint"] = {"type": "SNET", "date": ns.isoformat()}
        app.changed()
    def _hover(self, e):
        if self.drag: return
        x = self.canvas.canvasx(e.x); y = self.canvas.canvasy(e.y)
        uid = self._uid_at(x, y); cur = ""
        if uid is not None:
            r = self.app.sched["tasks"][uid]
            if r["span"] > 0 and not r["summary"]:
                x1 = (r["ef"] - self._origin).days * self.day_w + self.day_w
                x0 = (r["es"] - self._origin).days * self.day_w
                cur = "sb_h_double_arrow" if (abs(x - x1) <= 6 or abs(x - x0) <= 6) else "hand2"
        self.canvas.configure(cursor=cur)
    def _context(self, e):
        x = self.canvas.canvasx(e.x); y = self.canvas.canvasy(e.y)
        uid = self._uid_at(x, y)
        if uid is None:
            i = int(y // ROW_H); vis = self.visible()
            if 0 <= i < len(vis): uid = vis[i]["uid"]
        if uid is None: return
        self.select(uid)
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Task information…", command=self.app.task_info)
        pm = tk.Menu(m, tearoff=0)
        for v in (0, 25, 50, 75, 100):
            pm.add_command(label=f"{v}%", command=lambda x=v: self.app.quick_pct(x))
        m.add_cascade(label="Set % complete", menu=pm)
        m.add_command(label="Duplicate", command=self.app.dup_task)
        m.add_separator()
        m.add_command(label="Delete", command=self.app.del_task)
        m.tk_popup(e.x_root, e.y_root)

# ---------------------------------------------------------------- Resources view
class ResourcesView(ttk.Frame):
    def __init__(self, app, master):
        super().__init__(master)
        self.app = app
        bar = ttk.Frame(self, padding=6); bar.pack(fill="x")
        ttk.Button(bar, text="Add resource", command=self.add).pack(side="left")
        ttk.Button(bar, text="Edit", command=self.edit).pack(side="left", padx=4)
        ttk.Button(bar, text="Delete", command=self.delete).pack(side="left")
        self.info = ttk.Label(bar, text=""); self.info.pack(side="left", padx=12)
        paned = tk.PanedWindow(self, orient="vertical", sashwidth=6)
        paned.pack(fill="both", expand=True, padx=6, pady=6)
        top = ttk.Frame(paned)
        cols = ("type", "group", "rate", "max", "work", "cost", "over")
        self.tree = ttk.Treeview(top, columns=cols, show="tree headings", selectmode="browse")
        self.tree.heading("#0", text="Resource"); self.tree.column("#0", width=220)
        for c, t, w in (("type", "Type", 70), ("group", "Group", 110), ("rate", "Std rate", 90),
                        ("max", "Max units", 80), ("work", "Work h", 80), ("cost", "Cost", 110),
                        ("over", "Overallocated", 110)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor="w" if c in ("type", "group") else "e")
        self.tree.tag_configure("over", foreground="#b02020")
        sb = ttk.Scrollbar(top, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True); sb.pack(side="left", fill="y")
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.draw_hist())
        self.tree.bind("<Double-1>", lambda e: self.edit())
        paned.add(top, minsize=160)
        bot = ttk.Frame(paned)
        ttk.Label(bot, text="Daily allocation (selected work resource) — red = over capacity").pack(anchor="w")
        self.hist = tk.Canvas(bot, bg="white", height=200, highlightthickness=0)
        hb = ttk.Scrollbar(bot, orient="horizontal", command=self.hist.xview)
        self.hist.configure(xscrollcommand=hb.set)
        self.hist.pack(fill="both", expand=True); hb.pack(fill="x")
        paned.add(bot, minsize=140)
    def refresh(self):
        s = self.app.sched; app = self.app
        sel = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        rw = {}; rc = {}
        for a in app.P["assignments"]:
            rr = s["byres"].get(a["res"]); r = s["tasks"].get(a["task"])
            if not rr or not r: continue
            if rr["type"] == "work":
                hrs = float(a["work"]) if a.get("work") is not None else r["dur_f"] * app.P["hours_per_day"] * a["units"] / 100
                rw[a["res"]] = rw.get(a["res"], 0) + hrs
                rc[a["res"]] = rc.get(a["res"], 0) + hrs * rr["std_rate"] + (rr["cost_use"] if hrs > 0 else 0)
            elif rr["type"] == "material":
                rc[a["res"]] = rc.get(a["res"], 0) + a["units"] * rr["std_rate"] + rr["cost_use"]
            else:
                rc[a["res"]] = rc.get(a["res"], 0) + float(a.get("cost") if a.get("cost") is not None else rr["cost_use"])
        for r in app.P["resources"]:
            ov = r["uid"] in s["over_info"]
            self.tree.insert("", "end", iid=str(r["uid"]), text=r["name"],
                             values=(r["type"], r.get("group", ""), app.money(r["std_rate"]),
                                     f"{r['max_units']:g}%" if r["type"] == "work" else "—",
                                     f"{rw.get(r['uid'], 0):.1f}" if r["type"] == "work" else "—",
                                     app.money(rc.get(r["uid"], 0)),
                                     f"{len(s['over_info'][r['uid']]['days'])} d" if ov else ""),
                             tags=("over",) if ov else ())
        if sel and self.tree.exists(sel[0]): self.tree.selection_set(sel[0])
        self.info.config(text=f"{len(app.P['resources'])} resources · {len(s['over_info'])} overallocated")
        self.draw_hist()
    def draw_hist(self):
        s = self.app.sched; c = self.hist
        c.delete("all")
        sel = self.tree.selection()
        if not sel: return
        ru = int(sel[0]); rr = s["byres"].get(ru)
        if not rr or rr["type"] != "work": return
        od = s["over"].get(ru, {})
        i0, i1 = s["pi"], s["pend"]; n = i1 - i0 + 1
        if n <= 0: return
        bw = 8; W = n * bw + 40; H = 190
        c.configure(scrollregion=(0, 0, W, H))
        mx = max([rr["max_units"] / 100.0] + list(od.values()) + [1])
        scale = (H - 40) / mx
        cap_y = H - 20 - (rr["max_units"] / 100.0) * scale
        for i in range(i0, i1 + 1):
            v = od.get(i, 0)
            if v <= 0: continue
            x = (i - i0) * bw + 20; hgt = v * scale
            over = v > rr["max_units"] / 100.0 + 1e-9
            c.create_rectangle(x, H - 20 - hgt, x + bw - 1, H - 20,
                               fill=BAR_CRIT if over else BAR_NORMAL, width=0)
            if (i - i0) % 10 == 0:
                c.create_text(x, H - 8, text=dstr(s["cal"].date(i))[:5], font=self.app.small_font, fill="#555")
        c.create_line(20, cap_y, W - 10, cap_y, fill=STATUS_LINE, dash=(4, 3))
        c.create_text(24, cap_y - 8, anchor="w", font=self.app.small_font,
                      text=f"capacity {rr['max_units']:g}%", fill=STATUS_LINE)
        c.create_text(24, 10, anchor="w", text=f"{rr['name']} — peak {max(od.values(), default=0)*100:.0f}%",
                      font=self.app.bold_font)
    def add(self):
        d = ResourceDialog(self.app); self.app.root.wait_window(d)
        if d.result:
            self.app.push_undo(); self.app.P["resources"].append(d.result); self.app.changed()
    def edit(self):
        sel = self.tree.selection()
        if not sel: return
        r = next((x for x in self.app.P["resources"] if x["uid"] == int(sel[0])), None)
        if not r: return
        d = ResourceDialog(self.app, r); self.app.root.wait_window(d)
        if d.result: self.app.push_undo(); self.app.changed()
    def delete(self):
        sel = self.tree.selection()
        if not sel: return
        ru = int(sel[0])
        n = sum(1 for a in self.app.P["assignments"] if a["res"] == ru)
        if not messagebox.askyesno("Delete resource", f"Delete resource and its {n} assignment(s)?"): return
        self.app.push_undo()
        self.app.P["resources"] = [r for r in self.app.P["resources"] if r["uid"] != ru]
        self.app.P["assignments"] = [a for a in self.app.P["assignments"] if a["res"] != ru]
        self.app.changed()

# ---------------------------------------------------------------- Reports view
class ReportsView(ttk.Frame):
    def __init__(self, app, master):
        super().__init__(master)
        self.app = app
        self.stats = ttk.Frame(self, padding=8); self.stats.pack(fill="x")
        self.stat_lbls = {}
        keys = ["Tasks", "Milestones", "Critical", "Complete", "Start", "Finish",
                "Cost", "Baseline cost", "PV", "EV", "AC", "SV", "CV", "SPI", "CPI", "EAC"]
        for i, k in enumerate(keys):
            r, c = divmod(i, 4)
            ttk.Label(self.stats, text=k + ":").grid(row=r, column=c * 2, sticky="e", padx=(8, 2), pady=1)
            l = ttk.Label(self.stats, text="—"); l.grid(row=r, column=c * 2 + 1, sticky="w")
            self.stat_lbls[k] = l
        ttk.Label(self, text="S-curve — cumulative PV (blue) · EV (green) · AC (red)").pack(anchor="w", padx=8)
        self.curve = tk.Canvas(self, bg="white", height=210, highlightthickness=0)
        self.curve.pack(fill="x", padx=8)
        self.curve.bind("<Configure>", lambda e: self.draw_curve())
        nb = ttk.Notebook(self); nb.pack(fill="both", expand=True, padx=8, pady=8)
        wf = ttk.Frame(nb); nb.add(wf, text="Warnings")
        self.warn_lb = tk.Listbox(wf); self.warn_lb.pack(fill="both", expand=True)
        self.warn_lb.bind("<Double-1>", self.jump)
        self._warn_uids = []
        cf = ttk.Frame(nb); nb.add(cf, text="Critical path")
        self.crit = ttk.Treeview(cf, columns=("id", "start", "finish", "float"), show="tree headings")
        self.crit.heading("#0", text="Task"); self.crit.column("#0", width=340)
        for c, t, w in (("id", "ID", 44), ("start", "Start", 90), ("finish", "Finish", 90), ("float", "Float d", 60)):
            self.crit.heading(c, text=t); self.crit.column(c, width=w, anchor="e")
        self.crit.pack(fill="both", expand=True)
        self.crit.bind("<Double-1>", lambda e: self.jump_tree(self.crit))
        of = ttk.Frame(nb); nb.add(of, text="Overallocations")
        self.over = ttk.Treeview(of, columns=("days", "peak", "max", "tasks"), show="tree headings")
        self.over.heading("#0", text="Resource"); self.over.column("#0", width=220)
        for c, t, w in (("days", "Days over", 80), ("peak", "Peak", 80), ("max", "Capacity", 80), ("tasks", "Tasks", 320)):
            self.over.heading(c, text=t); self.over.column(c, width=w)
        self.over.pack(fill="both", expand=True)
        cof = ttk.Frame(nb); nb.add(cof, text="Costs")
        self.costs = ttk.Treeview(cof, columns=("group", "work", "cost"), show="tree headings")
        self.costs.heading("#0", text="Resource"); self.costs.column("#0", width=240)
        for c, t, w in (("group", "Group", 130), ("work", "Work h", 90), ("cost", "Cost", 120)):
            self.costs.heading(c, text=t); self.costs.column(c, width=w, anchor="e")
        self.costs.pack(fill="both", expand=True)
    def refresh(self):
        s = self.app.sched; app = self.app
        ms = sum(1 for u, r in s["tasks"].items() if r["span"] == 0 and u not in s["summary"])
        vals = {"Tasks": str(len(app.P["tasks"])), "Milestones": str(ms),
                "Critical": str(s["crit_count"]), "Complete": f"{s['pct']:.1f}%",
                "Start": dstr(s["pstart"]), "Finish": dstr(s["finish"]),
                "Cost": app.money(s["cost"]),
                "Baseline cost": app.money(s["base_cost"]) if app.P.get("baseline") else "—",
                "PV": app.money(s["pv"]), "EV": app.money(s["ev"]), "AC": app.money(s["ac"]),
                "SV": app.money(s["sv"]), "CV": app.money(s["cv"]),
                "SPI": f"{s['spi']:.2f}" if s["spi"] is not None else "—",
                "CPI": f"{s['cpi']:.2f}" if s["cpi"] is not None else "—",
                "EAC": app.money(s["eac"])}
        for k, l in self.stat_lbls.items(): l.config(text=vals[k])
        self.warn_lb.delete(0, "end"); self._warn_uids = []
        for u, msg in s["warns"]:
            name = s["by"].get(u, {}).get("name", "?")
            self.warn_lb.insert("end", f"[{s['id_map'].get(u,'?')}] {name}: {msg}")
            self._warn_uids.append(u)
        if not s["warns"]: self.warn_lb.insert("end", "No warnings.")
        self.crit.delete(*self.crit.get_children())
        for t in app.P["tasks"]:
            r = s["tasks"][t["uid"]]
            if r["crit"] and t["uid"] not in s["summary"]:
                self.crit.insert("", "end", iid=str(t["uid"]), text=t["name"],
                                 values=(s["id_map"][t["uid"]], dstr(r["es"]), dstr(r["ef"]), r["float"]))
        self.over.delete(*self.over.get_children())
        for ru, info in s["over_info"].items():
            rr = s["byres"][ru]
            names = ", ".join(s["by"][u]["name"] for u in info["tasks"] if u in s["by"])
            self.over.insert("", "end", text=rr["name"],
                             values=(len(info["days"]), f"{info['peak']*100:.0f}%",
                                     f"{info['max']*100:.0f}%", names))
        self.costs.delete(*self.costs.get_children())
        rc = {}; rw = {}
        for a in app.P["assignments"]:
            rr = s["byres"].get(a["res"]); r = s["tasks"].get(a["task"])
            if not rr or not r: continue
            if rr["type"] == "work":
                hrs = float(a["work"]) if a.get("work") is not None else r["dur_f"] * app.P["hours_per_day"] * a["units"] / 100
                rw[a["res"]] = rw.get(a["res"], 0) + hrs
                rc[a["res"]] = rc.get(a["res"], 0) + hrs * rr["std_rate"]
            elif rr["type"] == "material":
                rc[a["res"]] = rc.get(a["res"], 0) + a["units"] * rr["std_rate"]
            else:
                rc[a["res"]] = rc.get(a["res"], 0) + float(a.get("cost") if a.get("cost") is not None else rr["cost_use"])
        for r in app.P["resources"]:
            self.costs.insert("", "end", text=r["name"],
                              values=(r.get("group", ""), f"{rw.get(r['uid'],0):.1f}", app.money(rc.get(r["uid"], 0))))
        fc = sum(t.get("fixed_cost", 0) for t in app.P["tasks"])
        if fc: self.costs.insert("", "end", text="Task fixed costs", values=("", "", app.money(fc)))
        self.draw_curve()
    def draw_curve(self):
        c = self.curve; c.delete("all")
        s = self.app.sched
        W = max(50, c.winfo_width()); H = 210
        data = s["curve"]
        if len(data) < 2:
            c.create_text(12, 12, anchor="w", text="Set a baseline and record progress to see the S-curve.")
            return
        i0 = data[0][0]; i1 = data[-1][0]
        vmax = max(max(p, e, a) for _, p, e, a in data) or 1
        x = lambda i: 50 + (i - i0) / max(1, i1 - i0) * (W - 90)
        y = lambda v: H - 26 - v / vmax * (H - 46)
        for k in range(5):
            v = vmax * k / 4
            c.create_line(50, y(v), W - 30, y(v), fill="#ececec")
            c.create_text(46, y(v), anchor="e", text=self.app.money(v).split(".")[0], font=self.app.small_font)
        for idx, col, lab in ((1, CURVE_PV, "PV"), (2, CURVE_EV, "EV"), (3, CURVE_AC, "AC")):
            pts = [(x(row[0]), y(row[idx])) for row in data]
            c.create_line(*[v for p in pts for v in p], fill=col, width=2)
            c.create_text(pts[-1][0] + 4, pts[-1][1], anchor="w", text=lab, fill=col, font=self.app.small_font)
        c.create_text(50, H - 10, anchor="w", text=dstr(s["cal"].date(i0)), font=self.app.small_font)
        c.create_text(W - 30, H - 10, anchor="e", text=dstr(s["cal"].date(i1)), font=self.app.small_font)
        if i0 <= s["status_i"] <= i1:
            c.create_line(x(s["status_i"]), 12, x(s["status_i"]), H - 26, fill=STATUS_LINE, dash=(4, 3))
    def jump(self, e):
        sel = self.warn_lb.curselection()
        if sel and sel[0] < len(self._warn_uids):
            self.app.nb.select(self.app.tab_gantt)
            self.app.gantt.select(self._warn_uids[sel[0]])
    def jump_tree(self, tree):
        sel = tree.selection()
        if sel:
            self.app.nb.select(self.app.tab_gantt)
            self.app.gantt.select(int(sel[0]))

# ---------------------------------------------------------------- Calendar view
class CalendarView(ttk.Frame):
    def __init__(self, app, master):
        super().__init__(master)
        self.app = app
        top = ttk.Frame(self, padding=8); top.pack(fill="x")
        wf = ttk.LabelFrame(top, text="Working week", padding=8); wf.pack(side="left", fill="y")
        self.day_vars = []
        for i, name in enumerate(["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]):
            v = tk.BooleanVar(value=i in app.P["workweek"])
            ttk.Checkbutton(wf, text=name, variable=v).grid(row=i // 4, column=i % 4, sticky="w")
            self.day_vars.append(v)
        hf = ttk.LabelFrame(top, text="Hours per day", padding=8); hf.pack(side="left", fill="y", padx=8)
        self.hpd = ttk.Entry(hf, width=6); self.hpd.pack()
        ttk.Button(hf, text="Apply", command=self.apply).pack(pady=4)
        nf = ttk.LabelFrame(top, text="Holidays from the internet (date.nager.at)", padding=8)
        nf.pack(side="left", fill="both", expand=True)
        row = ttk.Frame(nf); row.pack(fill="x")
        ttk.Label(row, text="Country").pack(side="left")
        self.country = ttk.Combobox(row, state="readonly", width=24)
        self.country.pack(side="left", padx=4)
        ttk.Label(row, text="Year").pack(side="left")
        self.year = ttk.Spinbox(row, from_=2020, to=2035, width=6)
        self.year.pack(side="left", padx=4); self.year.set(date.today().year)
        ttk.Button(row, text="Fetch year", command=self.fetch_year).pack(side="left", padx=4)
        ttk.Button(row, text="Fetch project years", command=self.fetch_project).pack(side="left")
        ttk.Button(row, text="Refresh countries", command=lambda: app.start_job("countries")).pack(side="left", padx=4)
        ttk.Label(nf, text="Cached 30 days. Offline: built-in country list and HN holidays keep working.").pack(anchor="w", pady=(4, 0))
        mid = ttk.Frame(self, padding=(8, 0)); mid.pack(fill="both", expand=True)
        hf2 = ttk.LabelFrame(mid, text="Project holidays", padding=6); hf2.pack(side="left", fill="both", expand=True)
        self.htree = ttk.Treeview(hf2, columns=("date", "src"), show="tree headings", height=10)
        self.htree.heading("#0", text="Name"); self.htree.column("#0", width=200)
        self.htree.heading("date", text="Date"); self.htree.column("date", width=100)
        self.htree.heading("src", text="Source"); self.htree.column("src", width=140)
        self.htree.pack(fill="both", expand=True)
        bf = ttk.Frame(hf2); bf.pack(fill="x", pady=4)
        ttk.Button(bf, text="Add…", command=self.add_hol).pack(side="left")
        ttk.Button(bf, text="Remove", command=self.del_hol).pack(side="left", padx=4)
        ttk.Button(bf, text="Clear all", command=self.clear_hol).pack(side="left")
        lf = ttk.LabelFrame(mid, text="Network log", padding=6); lf.pack(side="left", fill="both", expand=True, padx=(8, 0))
        self.netlog = tk.Text(lf, height=10, wrap="word", state="disabled")
        self.netlog.pack(fill="both", expand=True)
        self._countries = list(COUNTRIES_FALLBACK)
        self.set_countries(COUNTRIES_FALLBACK)
    def set_countries(self, items):
        self._countries = items
        self.country["values"] = [f"{c} — {n}" for c, n in items]
        cur = self.app.S.get("country", "HN")
        for i, (c, n) in enumerate(items):
            if c == cur: self.country.current(i); break
        else:
            if items: self.country.current(0)
    def country_code(self):
        i = self.country.current()
        return self._countries[i][0] if i >= 0 else "HN"
    def refresh(self):
        P = self.app.P
        for i, v in enumerate(self.day_vars): v.set(i in P["workweek"])
        self.hpd.delete(0, "end"); self.hpd.insert(0, f"{P['hours_per_day']:g}")
        self.htree.delete(*self.htree.get_children())
        for i, h in enumerate(sorted(P["holidays"], key=lambda x: x["date"])):
            self.htree.insert("", "end", iid=str(i), text=h["name"],
                              values=(dstr(h["date"]), h.get("src", "Manual")))
    def apply(self):
        ww = [i for i, v in enumerate(self.day_vars) if v.get()]
        hpd = pnum(self.hpd.get(), 8)
        if not ww: messagebox.showerror("Invalid", "Select at least one working day."); return
        if not 1 <= hpd <= 24: messagebox.showerror("Invalid", "Hours/day must be 1–24."); return
        self.app.push_undo()
        self.app.P["workweek"] = ww; self.app.P["hours_per_day"] = hpd
        self.app.changed()
    def add_hol(self):
        d = simpledialog.askstring("Holiday", "Date (YYYY-MM-DD or DD/MM/YYYY):", parent=self)
        if not d: return
        dd = dparse(d)
        if not dd: messagebox.showerror("Invalid", "Cannot parse date."); return
        n = simpledialog.askstring("Holiday", "Name:", parent=self) or "Holiday"
        self.app.push_undo()
        self.app.P["holidays"] = [h for h in self.app.P["holidays"] if h["date"] != dd.isoformat()]
        self.app.P["holidays"].append({"date": dd.isoformat(), "name": n, "src": "Manual"})
        self.app.changed()
    def del_hol(self):
        sel = self.htree.selection()
        if not sel: return
        hs = sorted(self.app.P["holidays"], key=lambda x: x["date"])
        drop = {hs[int(i)]["date"] for i in sel if int(i) < len(hs)}
        self.app.push_undo()
        self.app.P["holidays"] = [h for h in self.app.P["holidays"] if h["date"] not in drop]
        self.app.changed()
    def clear_hol(self):
        if not self.app.P["holidays"]: return
        if not messagebox.askyesno("Clear holidays", "Remove all holidays from the project calendar?"): return
        self.app.push_undo(); self.app.P["holidays"] = []; self.app.changed()
    def fetch_year(self):
        try: y = int(self.year.get())
        except Exception: return
        self.app.start_job("holidays", country=self.country_code(), years=[y])
    def fetch_project(self):
        s = self.app.sched
        self.app.start_job("holidays", country=self.country_code(),
                           years=sorted({s["pstart"].year, s["finish"].year}))

# ---------------------------------------------------------------- Settings view
class SettingsView(ttk.Frame):
    def __init__(self, app, master):
        super().__init__(master)
        self.app = app
        g = ttk.LabelFrame(self, text="Display & scheduling", padding=8); g.pack(fill="x", padx=8, pady=6)
        self.w = {}
        rows = [("display_currency", "Display currency"), ("date_fmt", "Date format"),
                ("autosave_sec", "Autosave interval (s)"), ("critical_slack", "Critical if float ≤ (days)"),
                ("default_duration", "Default duration (days)")]
        for i, (k, l) in enumerate(rows):
            ttk.Label(g, text=l).grid(row=i, column=0, sticky="w", pady=2)
            if k == "display_currency":
                w = ttk.Combobox(g, state="readonly", width=10, values=["HNL", "USD", "EUR"])
            elif k == "date_fmt":
                w = ttk.Combobox(g, state="readonly", width=10, values=["%d/%m/%Y", "%Y-%m-%d", "%m/%d/%Y"])
            else:
                w = ttk.Entry(g, width=12)
            w.grid(row=i, column=1, sticky="w"); self.w[k] = w
        ttk.Label(g, text="Default link type").grid(row=5, column=0, sticky="w")
        self.dlink = ttk.Combobox(g, state="readonly", width=6, values=list(LINK_TYPES))
        self.dlink.grid(row=5, column=1, sticky="w")
        self.lvf = tk.BooleanVar()
        ttk.Checkbutton(g, text="Leveling: only delay tasks with float", variable=self.lvf).grid(
            row=6, column=0, columnspan=2, sticky="w", pady=4)
        ttk.Button(g, text="Save settings", command=self.save).grid(row=7, column=0, sticky="w", pady=4)
        f = ttk.LabelFrame(self, text="Exchange rates (network)", padding=8); f.pack(fill="x", padx=8, pady=6)
        self.fx_lbl = ttk.Label(f, text=""); self.fx_lbl.pack(anchor="w")
        fr = ttk.Frame(f); fr.pack(fill="x", pady=4)
        ttk.Button(fr, text="Fetch live rates", command=lambda: self.app.start_job("fx")).pack(side="left")
        ttk.Label(fr, text="Manual USD→HNL:").pack(side="left", padx=(12, 2))
        self.fx_manual = ttk.Entry(fr, width=8); self.fx_manual.pack(side="left")
        ttk.Button(fr, text="Set", command=self.set_fx).pack(side="left", padx=4)
        d = ttk.LabelFrame(self, text="Data", padding=8); d.pack(fill="x", padx=8, pady=6)
        ttk.Label(d, text=f"Data folder: {DATA_DIR}").pack(anchor="w")
        dr = ttk.Frame(d); dr.pack(fill="x", pady=4)
        ttk.Button(dr, text="Open folder", command=app.open_data_folder).pack(side="left")
        ttk.Button(dr, text="Backup .zip…", command=app.backup).pack(side="left", padx=6)
        ttk.Button(dr, text="Restore backup…", command=app.restore).pack(side="left")
        ttk.Button(dr, text="Reset settings", command=self.reset).pack(side="left", padx=6)
        self.refresh()
    def refresh(self):
        S = self.app.S
        for k, w in self.w.items():
            if isinstance(w, ttk.Combobox): w.set(str(S.get(k, "")))
            else: w.delete(0, "end"); w.insert(0, str(S.get(k, "")))
        self.dlink.set(S.get("default_link", "FS"))
        self.lvf.set(bool(S.get("level_within_float", True)))
        fx = S.get("fx", DEFAULT_SETTINGS["fx"])
        self.fx_lbl.config(text=f"1 USD = {fx['rates'].get('HNL', 26.3):.4f} HNL · "
                                f"{fx['rates'].get('EUR', 0.92):.4f} EUR — {fx.get('source','')} ({fx.get('date','')})")
        self.fx_manual.delete(0, "end"); self.fx_manual.insert(0, f"{fx['rates'].get('HNL', 26.3):g}")
    def save(self):
        S = self.app.S
        for k, w in self.w.items():
            v = w.get().strip()
            if k in ("display_currency", "date_fmt"): S[k] = v
            else:
                n = pnum(v, None)
                if n is not None: S[k] = n
        S["default_link"] = self.dlink.get()
        S["level_within_float"] = bool(self.lvf.get())
        persist_settings(); self.app.changed()
        messagebox.showinfo("Settings", "Settings saved.")
    def set_fx(self):
        v = pnum(self.fx_manual.get(), None)
        if not v or v <= 0: return
        fx = self.app.S.setdefault("fx", copy.deepcopy(DEFAULT_SETTINGS["fx"]))
        fx["rates"]["HNL"] = v; fx["rates"]["USD"] = 1.0
        fx["date"] = TODAY(); fx["source"] = "Manual"
        persist_settings(); self.refresh(); self.app.changed()
    def reset(self):
        if not messagebox.askyesno("Reset", "Restore default settings?"): return
        keep = self.app.S.get("recent", [])
        self.app.S.clear(); self.app.S.update(copy.deepcopy(DEFAULT_SETTINGS))
        self.app.S["recent"] = keep
        persist_settings(); self.refresh(); self.app.changed()

# ---------------------------------------------------------------- main app
FILTERS = ["All tasks", "Critical", "Milestones", "Summary tasks", "Incomplete", "Complete",
           "Overdue", "Due in 7 days", "Overallocated", "Manual", "Has notes", "Has deadline"]

class App:
    def __init__(self, root):
        self.root = root
        root.title(APP_NAME)
        root.geometry("1480x900"); root.minsize(1100, 660)
        self.S = SETTINGS
        self.P = blank_project()
        self.sched = schedule(self.P)
        self.path = None
        self.undo_stack = []; self.redo_stack = []
        self.dirty = False
        self._autosave_id = None
        self._closing = False
        self.netq = queue.Queue()
        self.job_kind = None
        fam = tkfont.nametofont("TkDefaultFont")
        self.bold_font = (fam.actual("family"), fam.actual("size"), "bold")
        self.small_font = (fam.actual("family"), max(7, fam.actual("size") - 1))
        ttk.Style().configure("Treeview", rowheight=ROW_H)
        self.filter_var = tk.StringVar(value="All tasks")
        self.search_var = tk.StringVar()
        self.view_var = tk.StringVar(value=self.S.get("view", "Entry"))
        self._build_menu(); self._build_toolbar(); self._build_status(); self._build_views()
        self.load_last_or_seed()
        root.bind("<Control-z>", lambda e: self.undo())
        root.bind("<Control-y>", lambda e: self.redo())
        root.bind("<Control-s>", lambda e: self.save_project())
        root.bind("<Control-n>", lambda e: self.new_project("Blank project"))
        root.bind("<Control-o>", lambda e: self.open_project())
        root.bind("<Control-f>", lambda e: self.search_entry.focus_set())
        root.bind("<Control-d>", lambda e: self._kb(self.dup_task))
        root.bind("<Control-l>", lambda e: self._kb(self.link_sel))
        root.bind("<Control-u>", lambda e: self._kb(self.unlink_sel))
        root.bind("<Control-c>", lambda e: self._kb(self.copy_sel))
        root.bind("<Control-v>", lambda e: self._kb(self.paste_clip))
        root.bind("<Insert>", lambda e: self._kb(self.add_task))
        root.bind("<Delete>", lambda e: self._kb(self.del_task))
        root.bind("<F2>", lambda e: self._kb(self.task_info))
        root.bind("<Alt-Right>", lambda e: self._kb(self.indent))
        root.bind("<Alt-Left>", lambda e: self._kb(self.outdent))
        root.bind("<Alt-Up>", lambda e: self._kb(lambda: self.move_dir(-1)))
        root.bind("<Alt-Down>", lambda e: self._kb(lambda: self.move_dir(1)))
        root.bind("<F5>", lambda e: self.changed(recalc=True))
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.report_callback_exception = self.tk_error
        self.root.after(150, self.net_poll)
        self.schedule_autosave()
        self.root.after(400, lambda: self.start_job("fx", silent=True))
    def _kb(self, fn, *a):
        w = self.root.focus_get()
        if isinstance(w, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox, ttk.Spinbox, tk.Listbox)):
            return None
        fn(*a)
        return "break"
    # ---------- money
    def money(self, v):
        if v is None: return "—"
        try: v = float(v)
        except Exception: return "—"
        cur = self.P.get("currency", "HNL"); disp = self.S.get("display_currency", cur)
        rates = self.S.get("fx", {}).get("rates", {})
        if cur != disp and rates.get(cur) and rates.get(disp):
            v = v / rates[cur] * rates[disp]
        sym = {"HNL": "L", "USD": "$", "EUR": "€"}.get(disp, disp + " ")
        return f"{sym} {v:,.2f}"
    # ---------- menus / toolbar / status
    def _build_menu(self):
        m = tk.Menu(self.root); self.root.config(menu=m)
        fm = tk.Menu(m, tearoff=0)
        tm = tk.Menu(fm, tearoff=0)
        for name in TEMPLATES:
            tm.add_command(label=name, command=lambda n=name: self.new_project(n))
        fm.add_cascade(label="New from template", menu=tm)
        fm.add_command(label="Open…\tCtrl+O", command=self.open_project)
        self.recent_menu = tk.Menu(fm, tearoff=0)
        fm.add_cascade(label="Open recent", menu=self.recent_menu)
        fm.add_separator()
        fm.add_command(label="Save\tCtrl+S", command=self.save_project)
        fm.add_command(label="Save as…", command=self.save_as)
        fm.add_separator()
        im = tk.Menu(fm, tearoff=0)
        im.add_command(label="CSV…", command=self.import_csv_file)
        im.add_command(label="MS Project XML…", command=self.import_xml_file)
        im.add_command(label="From URL…", command=self.import_url)
        fm.add_cascade(label="Import", menu=im)
        ex = tk.Menu(fm, tearoff=0)
        ex.add_command(label="PDF report…", command=self.export_pdf)
        ex.add_command(label="CSV…", command=self.export_csv_file)
        ex.add_command(label="MS Project XML…", command=self.export_xml_file)
        ex.add_command(label="POST JSON to webhook…", command=self.post_webhook)
        fm.add_cascade(label="Export", menu=ex)
        fm.add_separator()
        fm.add_command(label="Backup .zip…", command=self.backup)
        fm.add_command(label="Restore backup…", command=self.restore)
        fm.add_separator()
        fm.add_command(label="Exit", command=self.on_close)
        m.add_cascade(label="File", menu=fm)
        em = tk.Menu(m, tearoff=0)
        em.add_command(label="Undo\tCtrl+Z", command=self.undo)
        em.add_command(label="Redo\tCtrl+Y", command=self.redo)
        em.add_separator()
        em.add_command(label="Copy tasks\tCtrl+C", command=self.copy_sel)
        em.add_command(label="Paste tasks\tCtrl+V", command=self.paste_clip)
        em.add_command(label="Delete\tDel", command=self.del_task)
        em.add_command(label="Select all", command=lambda: self.gantt.tree.selection_set(
            [str(t["uid"]) for t in self.gantt.visible()]))
        m.add_cascade(label="Edit", menu=em)
        tm2 = tk.Menu(m, tearoff=0)
        tm2.add_command(label="New task\tIns", command=self.add_task)
        tm2.add_command(label="New milestone", command=self.add_milestone)
        tm2.add_command(label="Duplicate\tCtrl+D", command=self.dup_task)
        tm2.add_separator()
        tm2.add_command(label="Indent\tAlt+→", command=self.indent)
        tm2.add_command(label="Outdent\tAlt+←", command=self.outdent)
        tm2.add_command(label="Move up\tAlt+↑", command=lambda: self.move_dir(-1))
        tm2.add_command(label="Move down\tAlt+↓", command=lambda: self.move_dir(1))
        tm2.add_separator()
        tm2.add_command(label="Link selected\tCtrl+L", command=self.link_sel)
        tm2.add_command(label="Unlink\tCtrl+U", command=self.unlink_sel)
        tm2.add_separator()
        tm2.add_command(label="Task information…\tEnter", command=self.task_info)
        tm2.add_command(label="Update progress…", command=self.update_progress)
        tm2.add_separator()
        tm2.add_command(label="Set baseline…", command=self.set_baseline_cmd)
        tm2.add_command(label="Clear baseline", command=self.clear_baseline)
        tm2.add_command(label="Level resources…", command=self.level)
        tm2.add_command(label="Clear leveling", command=self.clear_level)
        m.add_cascade(label="Task", menu=tm2)
        pm = tk.Menu(m, tearoff=0)
        pm.add_command(label="Project information…", command=self.project_info)
        pm.add_command(label="Status date…", command=self.set_status_date)
        pm.add_command(label="Working time & holidays", command=lambda: self.nb.select(self.tab_cal))
        pm.add_separator()
        pm.add_command(label="Fetch exchange rates", command=lambda: self.start_job("fx"))
        m.add_cascade(label="Project", menu=pm)
        vm = tk.Menu(m, tearoff=0)
        for name in VIEWS:
            vm.add_radiobutton(label=name + " table", variable=self.view_var, value=name, command=self.apply_view)
        vm.add_separator()
        for label, w in ZOOMS:
            vm.add_command(label=f"Zoom: {label}", command=lambda x=w: self.gantt.set_zoom(x))
        vm.add_command(label="Scroll to today", command=lambda: self.gantt.scroll_to(date.today()))
        vm.add_separator()
        vm.add_command(label="Expand all", command=self.expand_all)
        vm.add_command(label="Collapse all", command=self.collapse_all)
        sm = tk.Menu(vm, tearoff=0)
        for label, key in (("Name", "name"), ("Start date", "start"), ("Duration", "duration"),
                           ("Cost", "cost"), ("% complete", "pct")):
            sm.add_command(label=label, command=lambda k=key: self.sort_by(k))
        vm.add_cascade(label="Sort siblings by", menu=sm)
        m.add_cascade(label="View", menu=vm)
        hm = tk.Menu(m, tearoff=0)
        hm.add_command(label="Quick-add syntax", command=self.help_quick)
        hm.add_command(label="Shortcuts & calculation notes", command=self.help_keys)
        hm.add_command(label="About", command=self.about)
        m.add_cascade(label="Help", menu=hm)
        self.rebuild_recent()
    def rebuild_recent(self):
        self.recent_menu.delete(0, "end")
        for p in self.S.get("recent", [])[:8]:
            self.recent_menu.add_command(label=os.path.basename(p), command=lambda x=p: self.open_path(x))
        if not self.S.get("recent"): self.recent_menu.add_command(label="(empty)", state="disabled")
    def _build_toolbar(self):
        f1 = ttk.Frame(self.root, padding=(6, 4)); f1.pack(fill="x")
        for label, cmd in (("New", lambda: self.new_project("Blank project")),
                           ("Open", self.open_project), ("Save", self.save_project),
                           ("|", None), ("Undo", self.undo), ("Redo", self.redo),
                           ("|", None), ("+ Task", self.add_task), ("+ Milestone", self.add_milestone),
                           ("Indent", self.indent), ("Outdent", self.outdent),
                           ("Up", lambda: self.move_dir(-1)), ("Down", lambda: self.move_dir(1)),
                           ("|", None), ("Link", self.link_sel), ("Unlink", self.unlink_sel),
                           ("Info", self.task_info), ("Progress", self.update_progress),
                           ("|", None), ("Baseline", self.set_baseline_cmd), ("Level", self.level)):
            if label == "|": ttk.Separator(f1, orient="vertical").pack(side="left", fill="y", padx=6)
            else: ttk.Button(f1, text=label, command=cmd, width=max(4, len(label) + 1)).pack(side="left", padx=1)
        f2 = ttk.Frame(self.root, padding=(6, 0)); f2.pack(fill="x")
        ttk.Label(f2, text="View").pack(side="left")
        vb = ttk.Combobox(f2, state="readonly", width=9, values=list(VIEWS), textvariable=self.view_var)
        vb.pack(side="left", padx=4); vb.bind("<<ComboboxSelected>>", lambda e: self.apply_view())
        ttk.Label(f2, text="Filter").pack(side="left")
        fb = ttk.Combobox(f2, state="readonly", width=15, values=FILTERS, textvariable=self.filter_var)
        fb.pack(side="left", padx=4); fb.bind("<<ComboboxSelected>>", lambda e: self.gantt.refresh())
        ttk.Label(f2, text="Search").pack(side="left")
        self.search_entry = ttk.Entry(f2, width=18, textvariable=self.search_var)
        self.search_entry.pack(side="left", padx=4)
        self.search_var.trace_add("write", lambda *a: self.gantt.refresh())
        ttk.Button(f2, text="Zoom −", width=7, command=lambda: self.gantt.set_zoom(self.gantt.day_w * 0.8)).pack(side="left", padx=(8, 1))
        ttk.Button(f2, text="Zoom +", width=7, command=lambda: self.gantt.set_zoom(self.gantt.day_w * 1.25)).pack(side="left", padx=1)
        ttk.Button(f2, text="Today", width=6, command=lambda: self.gantt.scroll_to(date.today())).pack(side="left", padx=1)
        ttk.Label(f2, text="Quick add").pack(side="left", padx=(10, 2))
        self.quick_entry = ttk.Entry(f2, width=40)
        self.quick_entry.pack(side="left")
        self.quick_entry.bind("<Return>", lambda e: self.quick_add())
        ttk.Button(f2, text="Add", width=4, command=self.quick_add).pack(side="left", padx=2)
        ttk.Button(f2, text="?", width=2, command=self.help_quick).pack(side="left")
    def _build_status(self):
        f = ttk.Frame(self.root); f.pack(fill="x", side="bottom")
        self.status_l = ttk.Label(f, text="Ready", anchor="w", padding=(8, 3))
        self.status_l.pack(side="left", fill="x", expand=True)
        self.net_l = ttk.Label(f, text="", anchor="e", padding=(8, 3))
        self.net_l.pack(side="right")
    def status(self, msg): self.status_l.config(text=msg)
    def _build_views(self):
        self.nb = ttk.Notebook(self.root); self.nb.pack(fill="both", expand=True, padx=6, pady=6)
        self.tab_gantt = ttk.Frame(self.nb); self.nb.add(self.tab_gantt, text="Gantt")
        self.gantt = GanttView(self, self.tab_gantt); self.gantt.pack(fill="both", expand=True)
        self.tab_res = ttk.Frame(self.nb); self.nb.add(self.tab_res, text="Resources")
        self.resview = ResourcesView(self, self.tab_res); self.resview.pack(fill="both", expand=True)
        self.tab_rep = ttk.Frame(self.nb); self.nb.add(self.tab_rep, text="Reports")
        self.repview = ReportsView(self, self.tab_rep); self.repview.pack(fill="both", expand=True)
        self.tab_cal = ttk.Frame(self.nb); self.nb.add(self.tab_cal, text="Calendar")
        self.calview = CalendarView(self, self.tab_cal); self.calview.pack(fill="both", expand=True)
        self.tab_set = ttk.Frame(self.nb); self.nb.add(self.tab_set, text="Settings")
        self.setview = SettingsView(self, self.tab_set); self.setview.pack(fill="both", expand=True)
    def apply_view(self):
        self.S["view"] = self.view_var.get()
        self.gantt.set_view(self.view_var.get())
        persist_settings()
    # ---------- state / undo / refresh
    def push_undo(self):
        self.undo_stack.append(json.dumps(self.P))
        self.undo_stack = self.undo_stack[-80:]
        self.redo_stack.clear()
    def undo(self):
        if not self.undo_stack: self.status("Nothing to undo."); return
        self.redo_stack.append(json.dumps(self.P))
        self.P = normalize_project(json.loads(self.undo_stack.pop()))
        self.changed(); self.status("Undo.")
    def redo(self):
        if not self.redo_stack: self.status("Nothing to redo."); return
        self.undo_stack.append(json.dumps(self.P))
        self.P = normalize_project(json.loads(self.redo_stack.pop()))
        self.changed(); self.status("Redo.")
    def changed(self, recalc=True):
        if recalc: self.sched = schedule(self.P)
        self.dirty = True
        self.refresh_all()
    def refresh_all(self):
        s = self.sched
        self.root.title(f"{APP_NAME} — {self.P['name']}{' *' if self.dirty else ''}")
        self.gantt.refresh()
        self.resview.refresh()
        self.repview.refresh()
        self.calview.refresh()
        self.status(f"{len(self.gantt.visible())}/{len(self.P['tasks'])} tasks · "
                    f"finish {dstr(s['finish'])} · {s['crit_count']} critical · "
                    f"{self.money(s['cost'])} · {s['pct']:.0f}% complete · "
                    f"{len(s['over_info'])} overallocated · {len(s['warns'])} warnings")
    def schedule_autosave(self):
        if self._closing: return
        sec = max(10, int(self.S.get("autosave_sec", 45)))
        self._autosave_id = self.root.after(sec * 1000, self.autosave_tick)
    def autosave_tick(self):
        try:
            if self.dirty:
                self.save_project(quiet=True)
                self.net_l.config(text="Autosaved " + datetime.now().strftime("%H:%M:%S"))
        except Exception as ex:
            log("autosave failed", ex)
        self.schedule_autosave()
    # ---------- project lifecycle
    def load_last_or_seed(self):
        p = self.S.get("last_project")
        if p and os.path.exists(p):
            try:
                self.open_path(p, push=False); return
            except Exception as ex:
                log("load last failed", ex)
        self.P = normalize_project(seed_house())
        self.path = None
        self.sched = schedule(self.P)
        self.refresh_all()
        self.status("Demo project loaded. File → New from template to start your own.")
    def load_project(self, P, path=None):
        self.P = normalize_project(P)
        self.path = path
        self.sched = schedule(self.P)
        self.gantt.collapsed.clear(); self.gantt._did_initial = False
        self.dirty = False
        self.refresh_all()
    def new_project(self, template):
        if self.dirty and not messagebox.askyesno("New project", "Discard unsaved changes?"): return
        self.push_undo()
        self.load_project(TEMPLATES[template]())
        self.status(f"New project: {template}")
    def open_project(self):
        fp = filedialog.askopenfilename(filetypes=[
            ("Project files", "*.pdesk *.json *.xml *.csv"), ("All files", "*.*")])
        if fp: self.open_path(fp)
    def open_path(self, fp, push=True):
        try:
            with open(fp, "r", encoding="utf-8-sig", errors="replace") as f:
                text = f.read()
            P = sniff_project(text)
        except Exception as ex:
            messagebox.showerror("Open", f"Cannot open {os.path.basename(fp)}:\n{ex}")
            return
        if push: self.push_undo()
        self.load_project(P, fp if fp.endswith((".pdesk", ".json")) else None)
        rec = self.S.setdefault("recent", [])
        if fp in rec: rec.remove(fp)
        rec.insert(0, fp); self.S["recent"] = rec[:8]
        persist_settings(); self.rebuild_recent()
        self.status(f"Opened {os.path.basename(fp)} — {len(P['tasks'])} tasks")
    def default_path(self):
        return os.path.join(DATA_DIR, "projects", f"{self.P['id']}.pdesk")
    def save_project(self, quiet=False):
        if not self.path: self.path = self.default_path()
        save_json(self.path, self.P)
        self.S["last_project"] = self.path
        rec = self.S.setdefault("recent", [])
        if self.path not in rec: rec.insert(0, self.path); self.S["recent"] = rec[:8]
        persist_settings(); self.rebuild_recent()
        self.dirty = False
        self.root.title(f"{APP_NAME} — {self.P['name']}")
        if not quiet:
            self.status("Saved " + datetime.now().strftime("%H:%M:%S"))
            self.net_l.config(text="Saved " + datetime.now().strftime("%H:%M:%S"))
    def save_as(self):
        fp = filedialog.asksaveasfilename(defaultextension=".pdesk",
                                          initialfile=self.P["name"].replace(" ", "_") + ".pdesk",
                                          filetypes=[("ProjectDesk project", "*.pdesk"), ("JSON", "*.json")])
        if not fp: return
        self.path = fp; self.save_project()
    # ---------- task operations
    def sel_tasks(self):
        return [self.sched["by"][u] for u in self.gantt.selected_uids() if u in self.sched["by"]]
    def task_passes(self, t, r, filt, q):
        s = self.sched
        if q:
            names = " ".join(s["byres"][a["res"]]["name"] for a in s["asg_by"].get(t["uid"], []) if a["res"] in s["byres"])
            if q not in (t["name"] + " " + t.get("notes", "") + " " + names).lower(): return False
        if filt == "Critical": return r["crit"] and t["uid"] not in s["summary"]
        if filt == "Milestones": return r["span"] == 0 and t["uid"] not in s["summary"]
        if filt == "Summary tasks": return t["uid"] in s["summary"]
        if filt == "Incomplete": return t["pct"] < 100
        if filt == "Complete": return t["pct"] >= 100
        if filt == "Overdue": return r["ef"] < s["status_d"] and t["pct"] < 100
        if filt == "Due in 7 days": return s["status_d"] <= r["ef"] <= s["status_d"] + timedelta(days=7)
        if filt == "Overallocated":
            over = set()
            for info in s["over_info"].values(): over.update(info["tasks"])
            return t["uid"] in over
        if filt == "Manual": return bool(t.get("manual"))
        if filt == "Has notes": return bool(t.get("notes"))
        if filt == "Has deadline": return bool(t.get("deadline"))
        return True
    def insert_index(self):
        sel = self.sel_tasks()
        if not sel: return len(self.P["tasks"]), 1
        t = sel[-1]
        idx = self.P["tasks"].index(t)
        return idx + 1 + len(descendants(self.P, t["uid"])), t["level"]
    def add_task(self):
        idx, lv = self.insert_index()
        self.push_undo()
        t = mk_task(self.P, "New task", self.S.get("default_duration", 1), lv)
        self.P["tasks"].insert(idx, t)
        self.changed(); self.gantt.select(t["uid"])
    def add_milestone(self):
        idx, lv = self.insert_index()
        self.push_undo()
        t = mk_task(self.P, "Milestone", 0, lv)
        self.P["tasks"].insert(idx, t)
        self.changed(); self.gantt.select(t["uid"])
    def quick_add(self):
        s = self.quick_entry.get().strip()
        if not s: return
        self.push_undo()
        week = len(self.P["workweek"])
        idx, lv = self.insert_index()
        dur = self.S.get("default_duration", 1)
        m = re.search(r"\b(\d+(?:\.\d+)?)\s*(d|w|days?|weeks?)\b", s, re.I)
        if m:
            dur = float(m.group(1)) * (week if m.group(2).lower().startswith("w") else 1)
            s = s.replace(m.group(0), " ")
        pct = 0
        m = re.search(r"\bp:(\d+)%?", s)
        if m: pct = min(100, float(m.group(1))); s = s.replace(m.group(0), " ")
        preds = []
        m = re.search(r"\bafter\s+([\d,;\s]+(?:FS|SS|FF|SF|[+-]\d+(?:\.\d+)?d?)*)", s, re.I)
        if m:
            idu = {i: u for u, i in self.sched["id_map"].items()}
            for tok in re.split(r"[;,]", m.group(1)):
                pr = parse_pred_token(tok, idu)
                if pr: preds.append(pr)
            s = s.replace(m.group(0), " ")
        asg = []
        for seg in re.findall(r"@([^@]+)", s):
            um = re.search(r"(\d+(?:\.\d+)?)\s*%?", seg)
            units = float(um.group(1)) if um else 100
            name = (seg.replace(um.group(0), " ") if um else seg).strip()
            if not name: continue
            rr = next((r for r in self.P["resources"] if name.lower() in r["name"].lower()), None)
            if rr is None:
                rr = mk_res(self.P, name.title(), "work", 0, 100, "Auto")
                self.P["resources"].append(rr)
            asg.append((rr, units))
            s = s.replace("@" + seg, " ")
        milestone = "!" in s
        s = s.replace("!", " ")
        name = re.sub(r"\s+", " ", s).strip(" ,;") or "New task"
        if milestone: dur = 0
        t = mk_task(self.P, name, dur, lv, preds, pct)
        self.P["tasks"].insert(idx, t)
        for rr, units in asg:
            a = mk_asg(self.P, t["uid"], rr["uid"], units)
            if rr["type"] == "cost": a["cost"] = units; a["units"] = 0
            self.P["assignments"].append(a)
        self.quick_entry.delete(0, "end")
        self.changed(); self.gantt.select(t["uid"])
        self.status(f"Added: {name} ({dur_str(dur)}, {len(preds)} links, {len(asg)} resources)")
    def dup_task(self):
        sel = self.sel_tasks()
        if not sel: return
        self.push_undo()
        for t in sel:
            block = [t] + [self.sched["by"][u] for u in descendants(self.P, t["uid"])]
            idx = self.P["tasks"].index(t) + len(block)
            remap = {}; copies = []
            for x in block:
                cp = json.loads(json.dumps(x)); cp["uid"] = new_uid(self.P)
                remap[x["uid"]] = cp["uid"]; copies.append(cp)
            for cp in copies:
                cp["preds"] = [dict(p, uid=remap[p["uid"]]) for p in cp["preds"] if p["uid"] in remap]
            self.P["tasks"][idx:idx] = copies
            for x, cp in zip(block, copies):
                for a in [a for a in self.P["assignments"] if a["task"] == x["uid"]]:
                    self.P["assignments"].append(mk_asg(self.P, cp["uid"], a["res"], a["units"], a.get("work"), a.get("cost")))
        self.changed()
    def del_task(self):
        sel = self.sel_tasks()
        if not sel: return
        drop = set()
        for t in sel:
            drop.add(t["uid"]); drop.update(descendants(self.P, t["uid"]))
        if not messagebox.askyesno("Delete", f"Delete {len(drop)} task(s)? Undo is available."): return
        self.push_undo()
        self.P["tasks"] = [t for t in self.P["tasks"] if t["uid"] not in drop]
        for t in self.P["tasks"]:
            t["preds"] = [p for p in t["preds"] if p["uid"] not in drop]
        self.P["assignments"] = [a for a in self.P["assignments"] if a["task"] not in drop]
        if self.P.get("baseline"):
            self.P["baseline"]["tasks"] = {k: v for k, v in self.P["baseline"]["tasks"].items()
                                           if int(k) not in drop}
        self.changed()
    def _shift_levels(self, tasks, delta):
        for t in tasks: t["level"] = max(1, t["level"] + delta)
    def indent(self):
        sel = self.sel_tasks()
        if not sel: return
        self.push_undo()
        for t in sel:
            idx = self.P["tasks"].index(t)
            if idx == 0: continue
            prev = self.P["tasks"][idx - 1]
            if t["level"] > prev["level"]: continue
            self._shift_levels([t] + [self.sched["by"][u] for u in descendants(self.P, t["uid"])], 1)
        self.changed()
    def outdent(self):
        sel = self.sel_tasks()
        if not sel: return
        self.push_undo()
        for t in sel:
            if t["level"] <= 1: continue
            self._shift_levels([t] + [self.sched["by"][u] for u in descendants(self.P, t["uid"])], -1)
        self.changed()
    def task_block(self, t):
        return [t] + [self.sched["by"][u] for u in descendants(self.P, t["uid"])]
    def move_task_block(self, src_uid, dst_uid, below=True):
        by = {t["uid"]: t for t in self.P["tasks"]}
        src, dst = by.get(src_uid), by.get(dst_uid)
        if not src or not dst: return
        sblock = self.task_block(src)
        if dst in sblock: self.status("Cannot drop into its own subtasks."); return
        dblock = self.task_block(dst)
        self.push_undo()
        tasks = [t for t in self.P["tasks"] if t not in sblock]
        di = tasks.index(dst)
        insert_at = di + len(dblock) if below else di
        self._shift_levels(sblock, dst["level"] - src["level"])
        tasks[insert_at:insert_at] = sblock
        self.P["tasks"] = tasks
        self.changed(); self.gantt.select(src_uid)
        self.status(f"Moved '{src['name']}' to level {src['level']}.")
    def move_dir(self, direction):
        sel = self.sel_tasks()
        if not sel: return
        t = sel[0]; tasks = self.P["tasks"]; idx = tasks.index(t)
        block = self.task_block(t)
        if direction < 0:
            if idx == 0: return
            prev = tasks[idx - 1]
            if prev["level"] != t["level"]: self.status("Move within sibling tasks."); return
            pblock = self.task_block(prev); start = idx - len(pblock)
            self.push_undo()
            self.P["tasks"] = tasks[:start] + block + pblock + tasks[idx + len(block):]
        else:
            after = idx + len(block)
            if after >= len(tasks): return
            nxt = tasks[after]
            if nxt["level"] != t["level"]: self.status("Move within sibling tasks."); return
            nblock = self.task_block(nxt)
            self.push_undo()
            self.P["tasks"] = tasks[:idx] + nblock + block + tasks[after + len(nblock):]
        self.changed(); self.gantt.select(t["uid"])
    def link_sel(self):
        uids = self.gantt.selected_uids()
        if len(uids) < 2: self.status("Select two or more tasks to link (Ctrl+L)."); return
        order = [t["uid"] for t in self.P["tasks"] if t["uid"] in uids]
        self.push_undo()
        by = self.sched["by"]; lt = self.S.get("default_link", "FS")
        for a, b in zip(order, order[1:]):
            if not any(p["uid"] == a for p in by[b]["preds"]):
                by[b]["preds"].append({"uid": a, "type": lt, "lag": 0})
        self.changed(); self.status(f"Linked {len(order)} tasks ({lt}).")
    def unlink_sel(self):
        uids = set(self.gantt.selected_uids())
        if not uids: return
        self.push_undo()
        for t in self.P["tasks"]:
            if t["uid"] in uids:
                if len(uids) == 1: t["preds"] = []
                else: t["preds"] = [p for p in t["preds"] if p["uid"] not in uids]
        self.changed(); self.status("Links removed.")
    def task_info(self):
        sel = self.sel_tasks()
        if not sel: self.status("Select a task first."); return
        d = TaskDialog(self, sel[0]); self.root.wait_window(d)
        if d.result: self.push_undo(); self.changed()
    def quick_pct(self, v):
        sel = self.sel_tasks()
        if not sel: return
        self.push_undo()
        for t in sel:
            t["pct"] = float(v)
            r = self.sched["tasks"][t["uid"]]
            if v > 0 and not t.get("actual_start"): t["actual_start"] = r["es"].isoformat()
            if v >= 100 and not t.get("actual_finish"): t["actual_finish"] = TODAY()
            if v == 0: t["actual_start"] = t["actual_finish"] = None
        self.changed()
    def update_progress(self):
        sel = self.sel_tasks()
        if not sel: self.status("Select tasks to update."); return
        d = ProgressDialog(self, sel); self.root.wait_window(d)
        if not d.result: return
        self.push_undo()
        for t in sel:
            r = self.sched["tasks"][t["uid"]]
            t["pct"] = float(d.result["pct"])
            if t["pct"] > 0:
                t["actual_start"] = d.result["ast"] or t.get("actual_start") or r["es"].isoformat()
            else:
                t["actual_start"] = t["actual_finish"] = None
            if t["pct"] >= 100:
                t["actual_finish"] = d.result["af"] or t.get("actual_finish") or TODAY()
            else:
                t["actual_finish"] = None
        self.changed()
    def set_baseline_cmd(self):
        if self.P.get("baseline"):
            if not messagebox.askyesno("Set baseline", "A baseline exists. Overwrite it with the current schedule?"):
                return
        self.push_undo()
        set_baseline(self.P, self.sched)
        self.changed(); self.status("Baseline set for the entire project.")
    def clear_baseline(self):
        if not self.P.get("baseline"): return
        if not messagebox.askyesno("Clear baseline", "Remove the saved baseline?"): return
        self.push_undo(); self.P["baseline"] = None; self.changed()
    def level(self):
        within = bool(self.S.get("level_within_float", True))
        if not messagebox.askyesno("Level resources",
                                   f"Delay lower-priority tasks to resolve overallocations.\n"
                                   f"Only tasks with float: {'yes' if within else 'no'}.\n\nProceed? (Undo available)"):
            return
        self.push_undo()
        moved, unresolved = level_resources(self.P, within)
        self.changed()
        msg = f"Leveling finished: {len(moved)} task(s) delayed."
        if unresolved:
            names = ", ".join(self.sched["byres"][u]["name"] for u in unresolved if u in self.sched["byres"])
            msg += f"\nUnresolved: {names} (all conflicting tasks are critical/manual)."
        messagebox.showinfo("Level resources", msg)
    def clear_level(self):
        self.push_undo(); n = 0
        for t in self.P["tasks"]:
            if t.get("level_floor"): t["level_floor"] = None; n += 1
        self.changed(); self.status(f"Leveling cleared on {n} task(s).")
    def project_info(self):
        d = ProjectInfoDialog(self); self.root.wait_window(d)
        if d.result: self.push_undo(); self.P.update(d.result); self.changed()
    def set_status_date(self):
        v = simpledialog.askstring("Status date", "Date (YYYY-MM-DD or DD/MM/YYYY):",
                                   initialvalue=self.P.get("status_date", TODAY()), parent=self.root)
        d = dparse(v or "")
        if d: self.push_undo(); self.P["status_date"] = d.isoformat(); self.changed()
    def expand_all(self):
        self.gantt.collapsed.clear(); self.gantt.refresh()
    def collapse_all(self):
        self.gantt.collapsed = set(self.sched["summary"]); self.gantt.refresh()
    def sort_by(self, key):
        s = self.sched
        def keyf(t):
            r = s["tasks"][t["uid"]]
            if key == "name": return t["name"].lower()
            if key == "start": return r["es_i"]
            if key == "duration": return -r["dur_f"]
            if key == "cost": return -r["cost"]
            if key == "pct": return -t["pct"]
            return 0
        self.push_undo()
        def rec(items):
            groups = []; i = 0
            while i < len(items):
                t = items[i]; j = i + 1
                while j < len(items) and items[j]["level"] > t["level"]: j += 1
                groups.append((t, rec(items[i + 1:j]))); i = j
            groups.sort(key=lambda g: keyf(g[0]))
            out = []
            for t, ch in groups:
                out.append(t); out.extend(ch)
            return out
        self.P["tasks"] = rec(self.P["tasks"])
        self.changed(); self.status(f"Sorted by {key} (within outline).")
    def copy_sel(self):
        sel = self.sel_tasks()
        if not sel: return
        uids = {t["uid"] for t in sel}
        tops = [t for t in sel if self.sched["parent"].get(t["uid"]) not in uids]
        blocks = []; covered = set()
        for t in tops:
            block = self.task_block(t)
            if any(x["uid"] in covered for x in block): continue
            covered.update(x["uid"] for x in block)
            buids = {x["uid"] for x in block}
            res_uids = {a["res"] for a in self.P["assignments"] if a["task"] in buids}
            blocks.append({"tasks": block,
                           "assignments": [a for a in self.P["assignments"] if a["task"] in buids],
                           "resources": [r for r in self.P["resources"] if r["uid"] in res_uids]})
        self.root.clipboard_clear()
        self.root.clipboard_append("PDESK1:" + json.dumps(blocks))
        self.status(f"Copied {len(covered)} task(s).")
    def paste_clip(self):
        try: txt = self.root.clipboard_get()
        except Exception: return
        if not txt.startswith("PDESK1:"):
            try:
                P = import_csv(txt)
                self.push_undo()
                idx, lv = self.insert_index()
                for t in P["tasks"]: t["uid"] = new_uid(self.P)
                self.P["tasks"][idx:idx] = P["tasks"]
                self.changed(); self.status(f"Pasted {len(P['tasks'])} tasks from text.")
            except Exception:
                self.status("Clipboard has no tasks.")
            return
        try: blocks = json.loads(txt[7:])
        except Exception: self.status("Clipboard data invalid."); return
        self.push_undo()
        idx, lv = self.insert_index()
        base_level = blocks[0]["tasks"][0]["level"] if blocks and blocks[0]["tasks"] else 1
        delta = lv - base_level
        new_tasks = []
        for b in blocks:
            remap = {}; rremap = {}
            for r in b["resources"]:
                existing = next((x for x in self.P["resources"] if x["name"] == r["name"] and x["type"] == r["type"]), None)
                if existing: rremap[r["uid"]] = existing["uid"]
                else:
                    cp = dict(r); cp["uid"] = new_uid(self.P); rremap[r["uid"]] = cp["uid"]
                    self.P["resources"].append(cp)
            start = len(new_tasks)
            for t in b["tasks"]:
                cp = json.loads(json.dumps(t)); cp["uid"] = new_uid(self.P)
                cp["level"] = max(1, cp["level"] + delta)
                remap[t["uid"]] = cp["uid"]; new_tasks.append(cp)
            for cp, orig in zip(new_tasks[start:], b["tasks"]):
                cp["preds"] = [dict(p, uid=remap[p["uid"]]) for p in cp["preds"] if p["uid"] in remap]
            for a in b["assignments"]:
                if a["task"] in remap and a["res"] in rremap:
                    self.P["assignments"].append(mk_asg(self.P, remap[a["task"]], rremap[a["res"]],
                                                        a["units"], a.get("work"), a.get("cost")))
        self.P["tasks"][idx:idx] = new_tasks
        self.changed(); self.status(f"Pasted {len(new_tasks)} task(s).")
    # ---------- import / export
    def import_csv_file(self):
        fp = filedialog.askopenfilename(filetypes=[("CSV", "*.csv *.txt"), ("All", "*.*")])
        if not fp: return
        try:
            with open(fp, "r", encoding="utf-8-sig", errors="replace") as f:
                P = import_csv(f.read())
            self.push_undo(); self.load_project(P)
            self.status(f"Imported {len(P['tasks'])} tasks from CSV.")
        except Exception as ex:
            messagebox.showerror("Import CSV", str(ex))
    def import_xml_file(self):
        fp = filedialog.askopenfilename(filetypes=[("MS Project XML", "*.xml"), ("All", "*.*")])
        if not fp: return
        try:
            with open(fp, "r", encoding="utf-8-sig", errors="replace") as f:
                P = import_xml(f.read())
            self.push_undo(); self.load_project(P)
            self.status(f"Imported {len(P['tasks'])} tasks from MS Project XML.")
        except Exception as ex:
            messagebox.showerror("Import XML", str(ex))
    def import_url(self):
        url = simpledialog.askstring("Import from URL",
                                     "URL of a project file (JSON, MS Project XML or CSV):",
                                     initialvalue="https://", parent=self.root)
        if url and url.startswith("http"): self.start_job("url_import", url=url)
    def export_csv_file(self):
        fp = filedialog.asksaveasfilename(defaultextension=".csv", initialfile="tasks.csv",
                                          filetypes=[("CSV", "*.csv")])
        if not fp: return
        try:
            export_csv(self.P, fp); self.status("CSV exported: " + fp)
        except Exception as ex:
            messagebox.showerror("Export CSV", str(ex))
    def export_xml_file(self):
        fp = filedialog.asksaveasfilename(defaultextension=".xml", initialfile="project.xml",
                                          filetypes=[("MS Project XML", "*.xml")])
        if not fp: return
        try:
            export_xml(self.P, fp); self.status("MS Project XML exported: " + fp)
        except Exception as ex:
            messagebox.showerror("Export XML", str(ex))
    def export_pdf(self):
        d = PDFDialog(self); self.root.wait_window(d)
        if not d.result: return
        self.S["pdf"] = d.result; persist_settings()
        fp = filedialog.asksaveasfilename(defaultextension=".pdf",
                                          initialfile=self.P["name"].replace(" ", "_") + ".pdf",
                                          filetypes=[("PDF", "*.pdf")])
        if not fp: return
        try:
            engine = build_pdf(self.P, fp, d.result, self.money)
            self.status(f"PDF exported ({engine}): {fp}")
            messagebox.showinfo("PDF", f"PDF written with {engine} engine:\n{fp}")
        except Exception as ex:
            log("pdf error", traceback.format_exc())
            messagebox.showerror("Export PDF", str(ex))
    def post_webhook(self):
        url = simpledialog.askstring("POST to webhook",
                                     "The full project JSON will be POSTed to this URL:",
                                     initialvalue="https://", parent=self.root)
        if url and url.startswith("http"): self.start_job("post", url=url)
    # ---------- backup
    def backup(self):
        fp = filedialog.asksaveasfilename(defaultextension=".zip",
                                          initialfile=f"projectdesk_backup_{datetime.now():%Y%m%d_%H%M%S}.zip",
                                          filetypes=[("ZIP", "*.zip")])
        if not fp: return
        try:
            self.save_project(quiet=True)
            with zipfile.ZipFile(fp, "w", zipfile.ZIP_DEFLATED) as z:
                sp = os.path.join(DATA_DIR, "settings.json")
                if os.path.exists(sp): z.write(sp, "settings.json")
                pd = os.path.join(DATA_DIR, "projects")
                for fn in os.listdir(pd):
                    if fn.endswith((".pdesk", ".json")): z.write(os.path.join(pd, fn), "projects/" + fn)
            self.status("Backup created: " + fp)
        except Exception as ex:
            messagebox.showerror("Backup", str(ex))
    def restore(self):
        fp = filedialog.askopenfilename(filetypes=[("ZIP", "*.zip")])
        if not fp: return
        if not messagebox.askyesno("Restore", "Replace settings and projects from this backup?"): return
        try:
            with zipfile.ZipFile(fp) as z:
                for n in z.namelist():
                    if ".." in n or n.startswith(("/", "\\")): continue
                    if n == "settings.json" or (n.startswith("projects/") and n.endswith((".pdesk", ".json"))):
                        dest = os.path.join(DATA_DIR, n.replace("/", os.sep))
                        os.makedirs(os.path.dirname(dest), exist_ok=True)
                        with open(dest, "wb") as f: f.write(z.read(n))
            load_settings()
            self.S = SETTINGS
            self.setview.refresh()
            self.undo_stack.clear(); self.redo_stack.clear()
            self.load_last_or_seed()
            self.status("Backup restored.")
        except Exception as ex:
            messagebox.showerror("Restore", str(ex))
    def open_data_folder(self):
        try:
            if sys.platform.startswith("win"): os.startfile(DATA_DIR)
            elif sys.platform == "darwin":
                import subprocess; subprocess.Popen(["open", DATA_DIR])
            else:
                import subprocess; subprocess.Popen(["xdg-open", DATA_DIR])
        except Exception:
            messagebox.showinfo("Data folder", DATA_DIR)
    # ---------- network
    def net_log(self, msg):
        line = f"[{datetime.now():%H:%M:%S}] {msg}"
        log(line)
        try:
            w = self.calview.netlog
            w.configure(state="normal"); w.insert("end", line + "\n")
            w.see("end"); w.configure(state="disabled")
        except Exception: pass
    def start_job(self, kind, silent=False, **kw):
        if self.job_kind:
            if not silent: messagebox.showinfo("Network", "A network job is already running.")
            return
        if kind == "post":
            kw["payload"] = json.dumps(self.P)
        self.job_kind = kind
        self.net_l.config(text=f"Network: {kind}…")
        if not silent: self.net_log(f"Starting {kind}…")
        def work():
            q = self.netq
            try:
                if kind == "fx":
                    cached = cache_get("fx", 6 * 3600)
                    if cached:
                        q.put(("fx", cached, "cache")); return
                    rates = None; src = None
                    try:
                        txt, _ = http_get("https://open.er-api.com/v6/latest/USD")
                        d = json.loads(txt)
                        if d.get("result") == "success":
                            rates = {k: float(v) for k, v in d["rates"].items()}
                            src = "open.er-api.com"
                    except Exception as ex:
                        q.put(("log", f"er-api failed: {type(ex).__name__}"))
                    if rates is None:
                        txt, _ = http_get("https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@latest/v1/currencies/usd.json")
                        d = json.loads(txt)
                        rates = {k.upper(): float(v) for k, v in d["usd"].items()}
                        src = "currency-api (jsDelivr)"
                    data = {"rates": rates, "date": TODAY(), "source": src}
                    cache_set("fx", data)
                    q.put(("fx", data, src))
                elif kind == "countries":
                    cached = cache_get("countries", 30 * 86400)
                    if cached:
                        q.put(("countries", cached, "cache")); return
                    txt, _ = http_get("https://date.nager.at/api/v3/AvailableCountries")
                    items = sorted([(c["countryCode"], c["name"]) for c in json.loads(txt)], key=lambda x: x[1])
                    cache_set("countries", items)
                    q.put(("countries", items, "date.nager.at"))
                elif kind == "holidays":
                    country = kw["country"]; out = []
                    for y in kw["years"]:
                        key = f"hol_{country}_{y}"
                        cached = cache_get(key, 30 * 86400)
                        if cached is None:
                            txt, _ = http_get(f"https://date.nager.at/api/v3/PublicHolidays/{y}/{country}")
                            cached = [{"date": h["date"], "name": h.get("localName") or h.get("name", ""),
                                       "src": f"date.nager.at ({country})"} for h in json.loads(txt)]
                            cache_set(key, cached)
                            q.put(("log", f"Fetched {len(cached)} holidays for {country} {y}"))
                        else:
                            q.put(("log", f"Holidays {country} {y}: cache ({len(cached)})"))
                        out.extend(cached)
                    q.put(("holidays", out))
                elif kind == "url_import":
                    txt, _ = http_get(kw["url"], timeout=15)
                    q.put(("import", txt, kw["url"]))
                elif kind == "post":
                    _, code = http_get(kw["url"], timeout=15,
                                       data=kw["payload"].encode("utf-8"), ctype="application/json")
                    q.put(("posted", code, kw["url"]))
            except Exception as ex:
                q.put(("error", kind, f"{type(ex).__name__}: {ex}"))
            finally:
                q.put(("done", kind))
        threading.Thread(target=work, daemon=True).start()
    def net_poll(self):
        if self._closing: return
        try:
            while True:
                msg = self.netq.get_nowait()
                try:
                    self._handle_net(msg)
                except Exception as ex:
                    log("net handler error", traceback.format_exc())
        except queue.Empty:
            pass
        self.root.after(150, self.net_poll)
    def _handle_net(self, msg):
        kind = msg[0]
        if kind == "log":
            self.net_log(msg[1])
        elif kind == "done":
            self.job_kind = None
            self.net_l.config(text="")
        elif kind == "error":
            self.net_log(f"{msg[1]} failed — {msg[2]}")
            if msg[1] != "fx":
                messagebox.showwarning("Network", f"{msg[1]} failed:\n{msg[2]}\nCached/built-in data remains in use.")
        elif kind == "fx":
            self.S["fx"] = msg[1]
            persist_settings(); self.setview.refresh(); self.changed(recalc=False)
            self.net_log(f"FX updated from {msg[2]}: 1 USD = {msg[1]['rates'].get('HNL', 0):.4f} HNL")
        elif kind == "countries":
            self.calview.set_countries(msg[1])
            self.net_log(f"Country list: {len(msg[1])} entries ({msg[2]})")
        elif kind == "holidays":
            items = msg[1]
            self.push_undo()
            hol = {h["date"]: h for h in self.P["holidays"]}
            added = 0
            for h in items:
                if h["date"] not in hol: added += 1
                hol[h["date"]] = h
            self.P["holidays"] = sorted(hol.values(), key=lambda x: x["date"])
            self.changed()
            self.net_log(f"Holidays applied: {added} new, {len(items)} total fetched.")
            self.status(f"{added} holidays added to the calendar.")
        elif kind == "import":
            try:
                P = sniff_project(msg[1])
                if messagebox.askyesno("Import from URL",
                                       f"Replace current project with '{P['name']}' ({len(P['tasks'])} tasks)?"):
                    self.push_undo(); self.load_project(P)
                    self.net_log(f"Imported project from {msg[2]}")
            except Exception as ex:
                messagebox.showerror("Import from URL", f"Not a recognized project file:\n{ex}")
        elif kind == "posted":
            self.net_log(f"POST {msg[2]} → HTTP {msg[1]}")
            self.status(f"Project POSTed (HTTP {msg[1]}).")
    # ---------- help / errors / close
    def help_quick(self):
        messagebox.showinfo("Quick-add syntax",
            "Type a task in the Quick add box and press Enter:\n\n"
            "  Excavate footings 4d after 3,5FS+2d @Mason 200% @Excavator p:30\n\n"
            "  4d / 2w        duration (days / working weeks)\n"
            "  after 3,5SS+2  predecessors by row ID, type FS/SS/FF/SF, lag ±days\n"
            "  @Name 150%     assign a resource (created if missing); % = units,\n"
            "                 material quantity, or cost amount\n"
            "  p:30           percent complete\n"
            "  !              milestone (zero duration)\n\n"
            "Everything else becomes the task name.")
    def help_keys(self):
        messagebox.showinfo("Shortcuts & notes",
            "Ctrl+N/O/S  new/open/save      Ctrl+Z/Y  undo/redo\n"
            "Ins  new task    Del  delete    Enter/F2  task information\n"
            "Alt+←/→  outdent/indent        Alt+↑/↓  move task\n"
            "Ctrl+L/U  link/unlink selection  Ctrl+C/V  copy/paste tasks\n"
            "Ctrl+F  search   F5  recalculate  Ctrl+wheel  zoom Gantt\n"
            "Drag bar = move (sets start constraint); drag edges = duration;\n"
            "Shift-drag bar to bar = create dependency; drag table rows = reorder/reparent.\n\n"
            "Scheduling: forward/backward CPM over the working calendar (weekends,\n"
            "holidays, hours/day). Finish dates are inclusive. FS successors of\n"
            "milestones start the same day. Lag is in working days. Critical = total\n"
            "float ≤ threshold. EV/AC default to cost × % complete unless actuals\n"
            "are entered. Leveling is a priority-based heuristic; undo restores.")
    def about(self):
        messagebox.showinfo("About",
            f"{APP_NAME} {VERSION}\n\n"
            "Gantt scheduling · resources · baselines · earned value\n"
            "MS Project XML / CSV interop · PDF reports · network calendars & FX\n\n"
            f"Data: {DATA_DIR}\n"
            "Build: pyinstaller --onefile --noconsole --name ProjectDesk projectdesk.py")
    def tk_error(self, exc, val, tb):
        log("Tk error:", "".join(traceback.format_exception(exc, val, tb)))
        try:
            if self.dirty: self.save_project(quiet=True)
        except Exception: pass
        messagebox.showerror("Unexpected error",
                             f"{exc.__name__}: {val}\n\nThe event was logged to projectdesk.log. "
                             "Your work has been autosaved.")
    def on_close(self):
        self._closing = True
        try:
            if self._autosave_id: self.root.after_cancel(self._autosave_id)
            self.save_project(quiet=True)
            persist_settings()
        except Exception: pass
        self.root.destroy()

# ---------------------------------------------------------------- entry
def main():
    global DATA_DIR, LOG
    ap = argparse.ArgumentParser(description=f"{APP_NAME} {VERSION}")
    ap.add_argument("--data-dir", default=None)
    ap.add_argument("--version", action="store_true")
    ap.add_argument("file", nargs="?", default=None)
    args = ap.parse_args()
    if args.version:
        print(f"{APP_NAME} {VERSION}"); return
    DATA_DIR = resolve_data_dir(args.data_dir)
    try:
        LOG = logging.getLogger("projectdesk"); LOG.setLevel(logging.INFO)
        fh = logging.FileHandler(os.path.join(DATA_DIR, "projectdesk.log"), encoding="utf-8")
        fh.setFormatter(logging.Formatter("%(asctime)s %(message)s")); LOG.addHandler(fh)
    except Exception:
        LOG = None
    load_settings()
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception: pass
    def hook(t, v, tb):
        log("fatal:", "".join(traceback.format_exception(t, v, tb)))
        sys.__excepthook__(t, v, tb)
    sys.excepthook = hook
    root = tk.Tk()
    app = App(root)
    if args.file and os.path.exists(args.file):
        app.open_path(os.path.abspath(args.file))
    root.mainloop()

if __name__ == "__main__":
    main()
