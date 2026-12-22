# -*- coding: utf-8 -*-
"""
ProjectDesk — Construction scheduling: Gantt / CPM, crews, materials, baselines, EV.
Native Tkinter desktop app. Standard library only; fpdf2 optional (better PDF).

RUN:      python projectdesk.py
BUILD:    pip install pyinstaller fpdf2
          pyinstaller --onefile --noconsole --name ProjectDesk projectdesk.py
FLAGS:    --data-dir PATH  --lang en|es  --version  [file.pdesk|.json|.xml|.csv]
DATA:     ProjectDesk_data beside the exe/script (portable), else %APPDATA%.
NETWORK:  holidays (date.nager.at), FX (er-api / jsDelivr), import from URL,
          POST project to webhook. All cached, threaded, offline-safe.
INTEROP:  MS Project XML (MSPDI), CSV, QTO Honduras project JSON, PDF.
TEMPLATES: construction only — buildings, structure, site works, roofing,
           finishes, MEP. Crews and material rates follow Honduran practice
           (jornal/8 h, saco 42.5 kg, quintal, pie tablar, bloque 15/10).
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

APP_NAME = "ProjectDesk"; VERSION = "1.3.0"
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) ProjectDesk/1.3"
SSL_CTX = ssl.create_default_context()
TODAY = lambda: date.today().isoformat()
NOW_ISO = lambda: datetime.now().strftime("%Y-%m-%d %H:%M")
BAR_N = "#3f6fb5"; BAR_C = "#c93b3b"; BAR_S = "#2b2b2b"; BAR_B = "#9a9a9a"
BAR_P = "#1d3f6e"; BAR_M = "#6b5b95"; LNK = "#7a7a7a"; LNKC = "#c93b3b"
WEND = "#efefef"; HOLB = "#fdf3d0"; GRID = "#dcdcdc"; TODAY_L = "#d0342c"
STAT_L = "#1e7d32"; SEL = "#dbe7f5"; C_PV = "#3f6fb5"; C_EV = "#1e7d32"; C_AC = "#c93b3b"
LINK_TYPES = ("FS", "SS", "FF", "SF")
CONSTRAINTS = ("ASAP", "SNET", "SNLT", "FNET", "FNLT", "MSO", "MFO")

# ------------------------------------------------------------------ i18n
LANG = "en"
ES = {
 "File": "Archivo", "Edit": "Editar", "Task": "Tarea", "Project": "Proyecto", "View": "Vista",
 "Help": "Ayuda", "Language": "Idioma", "English": "Inglés", "Spanish": "Español",
 "New from template": "Nuevo desde plantilla", "Open…": "Abrir…", "Open recent": "Abrir reciente",
 "Save": "Guardar", "Save as…": "Guardar como…", "Import": "Importar", "Export": "Exportar",
 "CSV…": "CSV…", "MS Project XML…": "XML de MS Project…", "From URL…": "Desde URL…",
 "QTO Honduras project…": "Proyecto QTO Honduras…", "PDF report…": "Reporte PDF…",
 "POST JSON to webhook…": "Enviar JSON a webhook…", "Backup .zip…": "Respaldo .zip…",
 "Restore backup…": "Restaurar respaldo…", "Exit": "Salir", "Undo": "Deshacer", "Redo": "Rehacer",
 "Copy tasks": "Copiar tareas", "Paste tasks": "Pegar tareas", "Delete": "Eliminar",
 "Select all": "Seleccionar todo", "New task": "Nueva tarea", "New milestone": "Nuevo hito",
 "Duplicate": "Duplicar", "Indent": "Sangrar", "Outdent": "Quitar sangría", "Move up": "Subir",
 "Move down": "Bajar", "Link selected": "Vincular selección", "Unlink": "Desvincular",
 "Task information…": "Información de tarea…", "Update progress…": "Actualizar avance…",
 "Set baseline…": "Fijar línea base…", "Clear baseline": "Borrar línea base",
 "Level resources…": "Nivelar recursos…", "Clear leveling": "Quitar nivelación",
 "Project information…": "Información del proyecto…", "Status date…": "Fecha de estado…",
 "Working time & holidays": "Jornada y feriados", "Fetch exchange rates": "Obtener tipo de cambio",
 "Zoom: ": "Zoom: ", "Days": "Días", "Weeks": "Semanas", "Months": "Meses", "Quarter": "Trimestre",
 "Scroll to today": "Ir a hoy", "Expand all": "Expandir todo", "Collapse all": "Contraer todo",
 "Sort siblings by": "Ordenar hermanos por", "Name": "Nombre", "Start date": "Fecha de inicio",
 "Duration": "Duración", "Cost": "Costo", "% complete": "% avance",
 "Quick-add syntax": "Sintaxis de agregado rápido", "Shortcuts & calculation notes": "Atajos y notas de cálculo",
 "About": "Acerca de", "(empty)": "(vacío)", " table": "", "Blank project": "Proyecto en blanco",
 "New": "Nuevo", "Open": "Abrir", "+ Task": "+ Tarea", "+ Milestone": "+ Hito", "Up": "Subir",
 "Down": "Bajar", "Link": "Vincular", "Info": "Info", "Progress": "Avance", "Baseline": "Línea base",
 "Level": "Nivelar", "Filter": "Filtro", "Search": "Buscar", "Zoom −": "Zoom −", "Zoom +": "Zoom +",
 "Today": "Hoy", "Quick add": "Agregar rápido", "Add": "Agregar", "Ready": "Listo",
 "{} tasks · finish {} · {} critical · {} · {}% complete · {} overallocated · {} warnings":
 "{} tareas · fin {} · {} críticas · {} · {}% avance · {} sobreasignados · {} avisos",
 "Saved ": "Guardado ", "Autosaved ": "Autoguardado ", "Network: {}…": "Red: {}…",
 "Demo project loaded. File → New from template to start your own.":
 "Proyecto demo cargado. Archivo → Nuevo desde plantilla para crear el suyo.",
 "New project: {}": "Nuevo proyecto: {}", "Opened {} — {} tasks": "Abierto {} — {} tareas",
 "Nothing to undo.": "Nada que deshacer.", "Nothing to redo.": "Nada que rehacer.",
 "Undo.": "Deshecho.", "Redo.": "Rehecho.", "Select a task first.": "Seleccione una tarea primero.",
 "Select tasks to update.": "Seleccione tareas a actualizar.",
 "Select two or more tasks to link (Ctrl+L).": "Seleccione dos o más tareas para vincular (Ctrl+L).",
 "Linked {} tasks ({}).": "{} tareas vinculadas ({}).", "Links removed.": "Vínculos eliminados.",
 "Link already exists.": "El vínculo ya existe.", "Linked {} → {}": "Vinculado {} → {}",
 "Baseline set for the entire project.": "Línea base fijada para todo el proyecto.",
 "Leveling cleared on {} task(s).": "Nivelación quitada en {} tarea(s).",
 "Sorted by {} (within outline).": "Ordenado por {} (dentro del esquema).",
 "Copied {} task(s).": "{} tarea(s) copiada(s).", "Pasted {} task(s).": "{} tarea(s) pegada(s).",
 "Pasted {} tasks from text.": "{} tareas pegadas desde texto.", "Clipboard has no tasks.": "El portapapeles no tiene tareas.",
 "Clipboard data invalid.": "Datos del portapapeles inválidos.",
 "Cannot drop into its own subtasks.": "No se puede soltar dentro de sus propias subtareas.",
 "Move within sibling tasks.": "Mueva entre tareas del mismo nivel.",
 "Moved '{}' to level {}.": "«{}» movida al nivel {}.",
 "Release to move after: {} (level {})": "Suelte para mover después de: {} (nivel {})",
 "Added: {} ({}, {} links, {} resources)": "Agregada: {} ({}, {} vínculos, {} recursos)",
 "CSV exported: ": "CSV exportado: ", "MS Project XML exported: ": "XML de MS Project exportado: ",
 "PDF exported ({}): {}": "PDF exportado ({}): {}", "Backup created: ": "Respaldo creado: ",
 "Backup restored.": "Respaldo restaurado.", "Imported {} tasks from CSV.": "{} tareas importadas de CSV.",
 "Imported {} tasks from MS Project XML.": "{} tareas importadas de XML de MS Project.",
 "Imported {} tasks from QTO ({} chapters).": "{} tareas importadas de QTO ({} capítulos).",
 "{} holidays added to the calendar.": "{} feriados agregados al calendario.",
 "Project POSTed (HTTP {}).": "Proyecto enviado (HTTP {}).",
 "Gantt": "Gantt", "Resources": "Recursos", "Reports": "Reportes", "Calendar": "Calendario",
 "Settings": "Ajustes", "Entry": "Entrada", "Schedule": "Cronograma", "Tracking": "Seguimiento",
 "Task name": "Nombre de tarea", "ID": "ID", "WBS": "EDT", "Dur": "Dur", "Start": "Inicio",
 "Finish": "Fin", "Pred": "Predec", "%": "%", "Work h": "Horas", "Float": "Holgura", "FF": "HL",
 "Constraint": "Restricción", "Deadline": "Fecha límite", "Act. start": "Inicio real",
 "Act. finish": "Fin real", "Base start": "Inicio LB", "Base finish": "Fin LB", "Base cost": "Costo LB",
 "Fin var d": "Var fin d", "Cost var": "Var costo",
 "All tasks": "Todas", "Critical": "Críticas", "Milestones": "Hitos", "Summary tasks": "Resumen",
 "Incomplete": "Incompletas", "Completed": "Completas", "Overdue": "Atrasadas",
 "Due in 7 days": "Vencen en 7 días", "Overallocated": "Sobreasignado", "Manual": "Manual",
 "Has notes": "Con notas", "Has deadline": "Con fecha límite",
 "No tasks. Use + Task or the quick-add box.": "Sin tareas. Use + Tarea o el agregado rápido.",
 "Add resource": "Agregar recurso", "Resource": "Recurso", "Type": "Tipo", "Group": "Grupo",
 "Std rate": "Tarifa", "Max units": "Unid. máx", "work": "trabajo", "material": "material", "cost": "costo",
 "{} resources · {} overallocated": "{} recursos · {} sobreasignados",
 "Daily allocation (selected work resource) — red = over capacity":
 "Asignación diaria (recurso de trabajo seleccionado) — rojo = exceso",
 "capacity {}%": "capacidad {}%", "{} — peak {}%": "{} — pico {}%",
 "Delete resource": "Eliminar recurso", "Delete resource and its {} assignment(s)?":
 "¿Eliminar el recurso y sus {} asignaciones?",
 "Tasks": "Tareas", "Complete": "Avance", "Baseline cost": "Costo LB", "PV": "VP", "EV": "VG",
 "AC": "CR", "SV": "VC", "CV": "VC$", "SPI": "IDC", "CPI": "IDC$", "EAC": "EAC",
 "S-curve — cumulative PV (blue) · EV (green) · AC (red)":
 "Curva S — VP (azul) · VG (verde) · CR (rojo) acumulados",
 "Warnings": "Avisos", "Critical path": "Ruta crítica", "Overallocations": "Sobreasignaciones",
 "Costs": "Costos", "No warnings.": "Sin avisos.", "Float d": "Holgura d", "Days over": "Días exced.",
 "Peak": "Pico", "Capacity": "Capacidad", "Task fixed costs": "Costos fijos de tareas",
 "Set a baseline and record progress to see the S-curve.":
 "Fije una línea base y registre avance para ver la curva S.",
 "Working week": "Semana laboral", "Mon": "Lun", "Tue": "Mar", "Wed": "Mié", "Thu": "Jue",
 "Fri": "Vie", "Sat": "Sáb", "Sun": "Dom", "Hours per day": "Horas por día", "Apply": "Aplicar",
 "Holidays from the internet (date.nager.at)": "Feriados desde internet (date.nager.at)",
 "Country": "País", "Year": "Año", "Fetch year": "Traer año", "Fetch project years": "Traer años del proyecto",
 "Refresh countries": "Actualizar países",
 "Cached 30 days. Offline: built-in country list and HN holidays keep working.":
 "Caché 30 días. Sin conexión: lista de países y feriados HN incorporados.",
 "Project holidays": "Feriados del proyecto", "Date": "Fecha", "Source": "Fuente",
 "Add…": "Agregar…", "Remove": "Quitar", "Clear all": "Borrar todos", "Network log": "Bitácora de red",
 "Holiday": "Feriado", "Date (YYYY-MM-DD or DD/MM/YYYY):": "Fecha (AAAA-MM-DD o DD/MM/AAAA):",
 "Name:": "Nombre:", "Cannot parse date.": "No se reconoce la fecha.",
 "Select at least one working day.": "Seleccione al menos un día laboral.",
 "Hours/day must be 1–24.": "Horas/día debe ser 1–24.",
 "Clear holidays": "Borrar feriados", "Remove all holidays from the project calendar?":
 "¿Quitar todos los feriados del calendario del proyecto?",
 "Display & scheduling": "Visualización y cálculo", "Display currency": "Moneda de pantalla",
 "Date format": "Formato de fecha", "Autosave interval (s)": "Autoguardado (s)",
 "Critical if float ≤ (days)": "Crítica si holgura ≤ (días)", "Default duration (days)": "Duración por defecto (días)",
 "Default link type": "Tipo de vínculo por defecto", "Leveling: only delay tasks with float":
 "Nivelación: retrasar solo tareas con holgura", "Save settings": "Guardar ajustes",
 "Settings saved.": "Ajustes guardados.", "Exchange rates (network)": "Tipo de cambio (red)",
 "Fetch live rates": "Obtener en línea", "Manual USD→HNL:": "Manual USD→HNL:", "Set": "Fijar",
 "Data": "Datos", "Data folder: {}": "Carpeta de datos: {}", "Open folder": "Abrir carpeta",
 "Reset settings": "Restablecer ajustes", "Reset": "Restablecer",
 "Restore default settings?": "¿Restablecer los ajustes por defecto?",
 "Interface language": "Idioma de la interfaz",
 "General": "General", "Predecessors": "Predecesoras", "Advanced": "Avanzado", "Notes": "Notas",
 "Milestone": "Hito", "Priority": "Prioridad", "Manually scheduled": "Programación manual",
 "Manual start": "Inicio manual", "Fixed cost": "Costo fijo",
 "Dates: YYYY-MM-DD or DD/MM/YYYY. Durations: 4d, 2w, 0.5":
 "Fechas: AAAA-MM-DD o DD/MM/AAAA. Duraciones: 4d, 2sem, 0.5",
 "Assign": "Asignar", "Units / Qty": "Unid. / Cant.", "% / qty / cost": "% / cant. / costo",
 "Work: units %. Material: total quantity. Cost: amount.":
 "Trabajo: unidades %. Material: cantidad total. Costo: monto.",
 "Constraint date": "Fecha de restricción", "Actual start": "Inicio real", "Actual finish": "Fin real",
 "Actual cost (blank = auto)": "Costo real (vacío = auto)", "Leveling delay until: {}":
 "Retraso de nivelación hasta: {}", "Clear leveling delay": "Quitar retraso de nivelación",
 "OK": "Aceptar", "Cancel": "Cancelar", "Close": "Cerrar", "Export…": "Exportar…",
 "Name is required.": "El nombre es obligatorio.", "Name required.": "Nombre obligatorio.",
 "Duration invalid.": "Duración inválida.", "% must be 0–100.": "% debe ser 0–100.",
 "{}: cannot parse date.": "{}: fecha no reconocida.", "Constraint needs a date.":
 "La restricción necesita una fecha.", "Check dates and hours/day (1–24).":
 "Revise fechas y horas/día (1–24).",
 "Standard rate (per h / per unit)": "Tarifa estándar (por h / por unidad)", "Overtime rate": "Tarifa extra",
 "Cost per use": "Costo por uso", "Max units %": "Unidades máx %", "Material label (m³, kg, u…)":
 "Etiqueta de material (m³, kg, u…)", "Project name": "Nombre del proyecto", "Manager": "Responsable",
 "Currency": "Moneda", "Description": "Descripción", "Update progress — {} task(s)":
 "Actualizar avance — {} tarea(s)", "Actual start (blank = scheduled)": "Inicio real (vacío = programado)",
 "Actual finish (at 100%)": "Fin real (al 100%)", "Actual start date.": "Fecha de inicio real.",
 "Actual finish date.": "Fecha de fin real.", "Export PDF": "Exportar PDF", "Task table": "Tabla de tareas",
 "Gantt chart pages": "Páginas de Gantt", "Resource table": "Tabla de recursos",
 "Earned value & summary": "Valor ganado y resumen", "Warnings & diagnostics": "Avisos y diagnóstico",
 "Paper": "Papel", "Engine: fpdf2": "Motor: fpdf2",
 "Engine: built-in writer (pip install fpdf2 for typographic metrics)":
 "Motor: writer incorporado (pip install fpdf2 para métricas tipográficas)",
 "PDF written with {} engine:\n{}": "PDF generado con motor {}:\n{}",
 "New project": "Nuevo proyecto", "Discard unsaved changes?": "¿Descartar cambios sin guardar?",
 "Delete {} task(s)? Undo is available.": "¿Eliminar {} tarea(s)? Puede deshacer.",
 "Set baseline": "Fijar línea base",
 "A baseline exists. Overwrite it with the current schedule?":
 "Ya existe una línea base. ¿Sobrescribirla con el cronograma actual?",
 "Remove the saved baseline?": "¿Borrar la línea base guardada?",
 "Level resources": "Nivelar recursos",
 "Delay lower-priority tasks to resolve overallocations.\nOnly tasks with float: {}.\n\nProceed? (Undo available)":
 "Retrasar tareas de menor prioridad para resolver sobreasignaciones.\nSolo tareas con holgura: {}.\n\n¿Continuar? (Puede deshacer)",
 "yes": "sí", "no": "no", "Leveling finished: {} task(s) delayed.":
 "Nivelación terminada: {} tarea(s) retrasada(s).",
 "\nUnresolved: {} (all conflicting tasks are critical/manual).":
 "\nSin resolver: {} (todas las tareas en conflicto son críticas/manuales).",
 "Import from URL": "Importar desde URL",
 "URL of a project file (JSON, MS Project XML or CSV):":
 "URL de un archivo de proyecto (JSON, XML de MS Project o CSV):",
 "POST to webhook": "Enviar a webhook", "The full project JSON will be POSTed to this URL:":
 "El JSON completo del proyecto se enviará a esta URL:",
 "Replace current project with '{}' ({} tasks)?": "¿Reemplazar el proyecto actual por «{}» ({} tareas)?",
 "Not a recognized project file:\n{}": "Archivo de proyecto no reconocido:\n{}",
 "Restore": "Restaurar", "Replace settings and projects from this backup?":
 "¿Reemplazar ajustes y proyectos con este respaldo?",
 "Network": "Red", "A network job is already running.": "Ya hay una tarea de red en curso.",
 "{} failed:\n{}\nCached/built-in data remains in use.":
 "{} falló:\n{}\nSe siguen usando datos en caché/incorporados.",
 "Unexpected error": "Error inesperado",
 "{}: {}\n\nThe event was logged to projectdesk.log. Your work has been autosaved.":
 "{}: {}\n\nEl evento quedó en projectdesk.log. Su trabajo fue autoguardado.",
 "Cannot open {}:\n{}": "No se puede abrir {}:\n{}",
 "QTO import": "Importar QTO", "Chapter sequencing": "Secuencia de capítulos",
 "Sequential (each chapter after the previous)": "Secuencial (cada capítulo tras el anterior)",
 "Parallel (all chapters start together)": "Paralelo (todos los capítulos inician juntos)",
 "QTO file has no chapters/items.": "El archivo QTO no tiene capítulos/ítems.",
 "Invalid": "Inválido", "PDF": "PDF", "Backup": "Respaldo",
 "Import CSV": "Importar CSV", "Import XML": "Importar XML", "Export CSV": "Exportar CSV",
 "Export XML": "Exportar XML", "Data folder": "Carpeta de datos",
 "Generated": "Generado", "Earned value": "Valor ganado", "Gantt — {} to {}": "Gantt — {} a {}",
 "Blue: normal   Red: critical   Black band: summary   Diamond: milestone   Dark inner bar: progress   Green line: status date":
 "Azul: normal   Rojo: crítica   Banda negra: resumen   Rombo: hito   Barra interna: avance   Línea verde: fecha de estado",
 "Work (h)": "Trabajo (h)", "Page {}": "Página {}",
 "Links on summary tasks are ignored.": "Se ignoran los vínculos en tareas de resumen.",
 "Invalid predecessor ignored.": "Predecesora inválida ignorada.",
 "Dependency cycle: link {}→{} removed.": "Ciclo de dependencias: se quitó el vínculo {}→{}.",
 "Must-Start-On conflicts with dependencies.": "Debe-Iniciar-En entra en conflicto con las dependencias.",
 "Must-Finish-On conflicts with dependencies.": "Debe-Finalizar-En entra en conflicto con las dependencias.",
 "Manually scheduled: predecessors do not move it.": "Programación manual: las predecesoras no la mueven.",
 "Start-No-Later-Than violated.": "Se violó la restricción Inicio-No-Más-Tarde-Que.",
 "Finish-No-Later-Than violated.": "Se violó la restricción Fin-No-Más-Tarde-Que.",
 "Scheduled before project start.": "Programada antes del inicio del proyecto.",
 "Negative float: constraint/deadline conflict.": "Holgura negativa: conflicto de restricción/fecha límite.",
 "Deadline missed ({}).": "Fecha límite incumplida ({}).",
 # resource groups
 "Management": "Gerencia", "Labor": "Mano de obra", "Technical": "Técnico", "Equipment": "Equipo",
 "Materials": "Materiales", "Transport": "Transporte", "Steel": "Acero", "Precast": "Prefabricados",
 "Timber": "Madera", "Hardware": "Ferretería", "Roofing": "Cubiertas", "Finishes": "Acabados",
 "Electrical": "Eléctrico", "Plumbing": "Hidrosanitario",
 # template categories
 "Buildings": "Edificaciones", "Structure & civil": "Estructura y obra civil",
 "Site & infrastructure": "Sitio e infraestructura", "Roofing & envelope": "Cubiertas y envolvente",
 "Finishes & remodel": "Acabados y remodelación", "MEP & energy": "Instalaciones y energía",
 "Specialty": "Especialidades",
 # template names
 "House construction (demo)": "Construcción de vivienda (demo)",
 "Two-storey house": "Vivienda de dos niveles",
 "Apartment block (4 units)": "Edificio de 4 apartamentos",
 "Warehouse / industrial shed": "Bodega / nave industrial",
 "Classroom block": "Bloque de aulas",
 "Health clinic": "Clínica de salud",
 "Perimeter wall (block)": "Muro perimetral de bloque",
 "Chain-link fence": "Cerca de malla ciclónica",
 "Retaining wall": "Muro de contención",
 "Footings & concrete frame": "Zapatas y marco de concreto",
 "Vigueta & bovedilla slab": "Losa de vigueta y bovedilla",
 "Concrete floor & paving": "Firme y piso de concreto",
 "Water tank & cistern": "Tanque y cisterna",
 "Septic tank & soakaway": "Fosa séptica y pozo de absorción",
 "Earthworks & site prep": "Movimiento de tierras y plataforma",
 "Access road & paving": "Camino de acceso y adoquinado",
 "Storm drainage & culverts": "Drenaje pluvial y alcantarillas",
 "Water supply line": "Línea de agua potable",
 "Sports court": "Cancha deportiva",
 "Roof structure & sheets": "Estructura y lámina de techo",
 "Re-roofing & repair": "Cambio de techo y reparación",
 "Waterproofing & roof repair": "Impermeabilización de cubierta",
 "Bathroom remodel": "Remodelación de baño",
 "Kitchen remodel": "Remodelación de cocina",
 "Interior finishes package": "Paquete de acabados interiores",
 "Plycem partitions & ceiling": "Divisiones y cielo de Plycem",
 "Doors & windows package": "Paquete de puertas y ventanas",
 "Electrical installation": "Instalación eléctrica",
 "Plumbing & sanitary": "Instalación hidrosanitaria",
 "Solar PV 10 kW": "Solar FV 10 kW",
 "Demolition & site clearing": "Demolición y limpieza de sitio",
 "Swimming pool": "Piscina",
}
def tr(s): return ES.get(s, s) if LANG == "es" else s
def bi(s):
    s = str(s)
    return s.split("|")[1] if (LANG == "es" and "|" in s) else s.split("|")[0]

# ------------------------------------------------------------------ persistence
def base_dir():
    if getattr(sys, "frozen", False): return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

def resolve_data_dir(cli=None):
    d = os.path.abspath(cli) if cli else os.path.join(base_dir(), "ProjectDesk_data")
    try:
        os.makedirs(d, exist_ok=True); t = os.path.join(d, ".w")
        with open(t, "w", encoding="utf-8") as f: f.write("ok")
        os.remove(t)
    except Exception:
        d = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "ProjectDesk")
    for s in ("projects", "cache", "reports", "backups"): os.makedirs(os.path.join(d, s), exist_ok=True)
    return d

DATA_DIR = None; LOG = None
def log(*a):
    try:
        if LOG: LOG.info(" ".join(str(x) for x in a))
    except Exception: pass

def load_json(p, d):
    try:
        with open(p, "r", encoding="utf-8") as f: return json.load(f)
    except Exception: return d

def save_json(p, o):
    with open(p + ".tmp", "w", encoding="utf-8") as f: json.dump(o, f, ensure_ascii=False, indent=1)
    os.replace(p + ".tmp", p)

DEFAULT_SETTINGS = {
    "lang": "en", "display_currency": "HNL", "date_fmt": "%d/%m/%Y", "autosave_sec": 45,
    "critical_slack": 0.0, "default_link": "FS", "default_duration": 1.0, "level_within_float": True,
    "country": "HN", "view": "Entry", "recent": [], "last_project": None,
    "fx": {"rates": {"USD": 1.0, "HNL": 26.30, "EUR": 0.92}, "date": "2026-12-01", "source": "Built-in reference"},
    "pdf": {"table": True, "gantt": True, "resources": True, "ev": True, "warns": True, "paper": "A4"},
}
SETTINGS = {}
def load_settings():
    global SETTINGS, LANG
    SETTINGS = copy.deepcopy(DEFAULT_SETTINGS)
    SETTINGS.update(load_json(os.path.join(DATA_DIR, "settings.json"), {}))
    LANG = SETTINGS.get("lang", "en")
def persist_settings(): save_json(os.path.join(DATA_DIR, "settings.json"), SETTINGS)

# ------------------------------------------------------------------ utils
def dparse(s):
    if not s: return None
    if isinstance(s, date): return s
    s = str(s).strip()[:10]
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try: return datetime.strptime(s, f).date()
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
    return float(m.group(1)) * (max(1, week) if m.group(2) else 1)

def dur_str(d): return f"{float(d):g}d"
def lag_str(l): return "" if float(l) == 0 else f"{float(l):+g}d"

def pred_str(pr, im):
    s = str(im.get(pr["uid"], "?"))
    if pr.get("type", "FS") != "FS": s += pr["type"]
    if pr.get("lag", 0): s += lag_str(pr["lag"])
    return s

def parse_pred_token(tok, idu):
    m = re.match(r"^\s*(\d+)\s*(FS|SS|FF|SF)?\s*([+-]?\d+(?:\.\d+)?)?\s*d?\s*$", tok, re.I)
    if not m: return None
    u = idu.get(int(m.group(1)))
    return None if u is None else {"uid": u, "type": (m.group(2) or "FS").upper(), "lag": float(m.group(3) or 0)}

def easter(y):
    a=y%19; b=y//100; c=y%100; d=b//4; e=b%4; f=(b+8)//25; g=(b-f+1)//3
    h=(19*a+b-d-g+15)%30; i=c//4; k=c%4; l=(32+2*e+2*i-h-k)%7
    m=(a+11*h+22*l)//451; mo=(h+l-7*m+114)//31; da=((h+l-7*m+114)%31)+1
    return date(y, mo, da)

def hn_holidays(y):
    o = [(date(y,1,1),"Año Nuevo"), (date(y,4,14),"Día de las Américas"), (date(y,5,1),"Día del Trabajo"),
         (date(y,9,15),"Independencia"), (date(y,10,3),"Día del Soldado"), (date(y,10,21),"Fuerzas Armadas"),
         (date(y,12,25),"Navidad")]
    e = easter(y)
    return o + [(e-timedelta(days=3),"Jueves Santo"), (e-timedelta(days=2),"Viernes Santo"),
                (e-timedelta(days=1),"Sábado de Gloria")]

COUNTRIES = [("HN","Honduras"),("US","United States"),("MX","Mexico"),("GT","Guatemala"),("SV","El Salvador"),
    ("NI","Nicaragua"),("CR","Costa Rica"),("PA","Panama"),("CO","Colombia"),("ES","Spain"),("CA","Canada"),
    ("GB","United Kingdom"),("DE","Germany"),("FR","France"),("IT","Italy"),("PT","Portugal"),("BR","Brazil"),
    ("AR","Argentina"),("CL","Chile"),("PE","Peru"),("EC","Ecuador"),("DO","Dominican Republic"),("NL","Netherlands")]

def new_uid(P):
    P["seq"] = int(P.get("seq", 0)) + 1; return P["seq"]

def mk_task(P, name, dur=1.0, level=1, preds=None, pct=0.0):
    return {"uid": new_uid(P), "name": name, "level": int(level), "duration": float(dur), "manual": False,
            "manual_start": None, "constraint": {"type": "ASAP", "date": None}, "deadline": None,
            "preds": list(preds or []), "pct": float(pct), "actual_start": None, "actual_finish": None,
            "actual_cost": None, "fixed_cost": 0.0, "notes": "", "priority": 500, "level_floor": None}

def mk_res(P, name, t="work", rate=0.0, mx=100.0, grp="", lab="", cu=0.0):
    return {"uid": new_uid(P), "name": name, "type": t, "std_rate": float(rate), "ovt_rate": 0.0,
            "cost_use": float(cu), "max_units": float(mx), "group": grp, "label": lab}

def mk_asg(P, tu, ru, units=100.0, work=None, cost=None):
    return {"uid": new_uid(P), "task": tu, "res": ru, "units": float(units), "work": work, "cost": cost}

def blank_project():
    return {"id": uuid.uuid4().hex[:10], "name": "Untitled project", "manager": "", "description": "",
            "start": TODAY(), "status_date": TODAY(), "hours_per_day": 8.0, "workweek": [0,1,2,3,4],
            "holidays": [], "currency": "HNL", "tasks": [], "resources": [], "assignments": [],
            "baseline": None, "seq": 0}

def normalize_project(P):
    if not isinstance(P, dict): P = {}
    for k, v in blank_project().items(): P.setdefault(k, v)
    for k in ("tasks", "resources", "assignments"):
        if not isinstance(P.get(k), list): P[k] = []
    seq = int(pnum(P.get("seq"), 0) or 0); seen = set(); clean = []
    for t in P["tasks"]:
        if not isinstance(t, dict): continue
        try: u = int(t.get("uid") or 0)
        except Exception: u = 0
        if u <= 0 or u in seen: seq += 1; u = seq
        seen.add(u); t["uid"] = u; seq = max(seq, u)
        t["name"] = str(t.get("name") or "Task"); t["level"] = max(1, int(pnum(t.get("level"), 1) or 1))
        t["duration"] = max(0.0, pnum(t.get("duration"), 1.0) or 0.0)
        t["pct"] = min(100.0, max(0.0, pnum(t.get("pct"), 0.0) or 0.0)); t["manual"] = bool(t.get("manual"))
        for k in ("manual_start","deadline","actual_start","actual_finish","level_floor"):
            d = dparse(t.get(k)); t[k] = d.isoformat() if d else None
        t["actual_cost"] = pnum(t.get("actual_cost"), None)
        t["fixed_cost"] = pnum(t.get("fixed_cost"), 0.0) or 0.0
        t["notes"] = str(t.get("notes") or ""); t["priority"] = int(pnum(t.get("priority"), 500) or 500)
        c = t.get("constraint") or {}; ct = str(c.get("type", "ASAP")).upper()
        if ct not in CONSTRAINTS: ct = "ASAP"
        cd = dparse(c.get("date"))
        if ct != "ASAP" and not cd: ct = "ASAP"
        t["constraint"] = {"type": ct, "date": cd.isoformat() if cd else None}
        pr = []
        for p in (t.get("preds") or []):
            if not isinstance(p, dict): continue
            try: pu = int(p.get("uid"))
            except Exception: continue
            ty = str(p.get("type", "FS")).upper()
            pr.append({"uid": pu, "type": ty if ty in LINK_TYPES else "FS", "lag": pnum(p.get("lag"), 0.0) or 0.0})
        t["preds"] = pr; clean.append(t)
    P["tasks"] = clean; tu = {t["uid"] for t in clean}
    for t in clean: t["preds"] = [p for p in t["preds"] if p["uid"] in tu and p["uid"] != t["uid"]]
    rs = set(); rc = []
    for r in P["resources"]:
        if not isinstance(r, dict): continue
        try: u = int(r.get("uid") or 0)
        except Exception: u = 0
        if u <= 0 or u in rs: seq += 1; u = seq
        rs.add(u); r["uid"] = u; seq = max(seq, u)
        r["name"] = str(r.get("name") or "Resource")
        if r.get("type") not in ("work","material","cost"): r["type"] = "work"
        for k, d in (("std_rate",0.0),("ovt_rate",0.0),("cost_use",0.0),("max_units",100.0)):
            r[k] = pnum(r.get(k), d) or (0.0 if k != "max_units" else 100.0)
        r["group"] = str(r.get("group") or ""); r["label"] = str(r.get("label") or ""); rc.append(r)
    P["resources"] = rc; ru = {r["uid"] for r in rc}; ac = []
    for a in P["assignments"]:
        if not isinstance(a, dict): continue
        try: t_, r_ = int(a.get("task")), int(a.get("res"))
        except Exception: continue
        if t_ not in tu or r_ not in ru: continue
        try: u = int(a.get("uid") or 0)
        except Exception: u = 0
        if u <= 0: seq += 1; u = seq
        a.update(uid=u, task=t_, res=r_); seq = max(seq, u)
        a["units"] = pnum(a.get("units"), 100.0) or 0.0
        a["work"] = pnum(a.get("work"), None); a["cost"] = pnum(a.get("cost"), None); ac.append(a)
    P["assignments"] = ac
    ww = sorted({int(x) for x in (P.get("workweek") or [0,1,2,3,4]) if str(x).lstrip("-").isdigit() and 0 <= int(x) <= 6})
    P["workweek"] = ww or [0]
    P["hours_per_day"] = min(24.0, max(1.0, pnum(P.get("hours_per_day"), 8.0) or 8.0))
    P["holidays"] = [{"date": dparse(h["date"]).isoformat(), "name": str(h.get("name") or "Holiday"),
                      "src": str(h.get("src") or "Manual")} for h in (P.get("holidays") or [])
                     if isinstance(h, dict) and dparse(h.get("date"))]
    bl = P.get("baseline")
    P["baseline"] = ({"set": bl.get("set") or NOW_ISO(),
                      "tasks": {str(k): v for k, v in bl["tasks"].items() if isinstance(v, dict)}}
                     if isinstance(bl, dict) and isinstance(bl.get("tasks"), dict) else None)
    P["start"] = (dparse(P.get("start")) or date.today()).isoformat()
    P["status_date"] = (dparse(P.get("status_date")) or date.today()).isoformat()
    for k, d in (("currency","HNL"),("name","Untitled project"),("manager",""),("description","")):
        P[k] = str(P.get(k) or d)
    P["id"] = re.sub(r"[^\w-]", "", str(P.get("id") or "")) or uuid.uuid4().hex[:10]
    P["seq"] = seq
    return P

# ------------------------------------------------------------------ construction resource pool
# key: (EN, ES, type, HNL rate per hour or per unit, max units %, group, material label, QTO id)
POOL = {
 "pm":("Project Manager","Jefe de proyecto","work",90,100,"Management","",""),
 "mae":("Foreman","Maestro de obra","work",77.5,100,"Labor","","mo_maestro"),
 "mas":("Mason","Albañil","work",57.5,400,"Labor","","mo_albanil"),
 "hel":("Helper","Ayudante","work",41.25,800,"Labor","","mo_ayudante"),
 "fie":("Ironworker","Fierrero","work",62.5,300,"Labor","","mo_fierrero"),
 "car":("Carpenter","Carpintero","work",62.5,300,"Labor","","mo_carpintero"),
 "ele":("Electrician","Electricista","work",67.5,300,"Labor","","mo_electricista"),
 "plo":("Plumber","Plomero","work",65,300,"Labor","","mo_plomero"),
 "pai":("Painter","Pintor","work",53.75,300,"Labor","","mo_pintor"),
 "sol":("Welder / installer","Soldador / instalador","work",70,200,"Labor","",""),
 "sur":("Surveyor","Topógrafo","work",85,100,"Labor","",""),
 "ope":("Equipment operator","Operador de equipo","work",87.5,100,"Labor","",""),
 "hva":("HVAC technician","Técnico de A/C","work",75,100,"Labor","",""),
 "arc":("Architect","Arquitecto","work",110,100,"Technical","",""),
 "ing":("Engineer","Ingeniero","work",100,100,"Technical","",""),
 "exc":("Excavator","Retroexcavadora","work",1500,100,"Equipment","","eq_retro"),
 "mix":("Concrete mixer","Mezcladora","work",56.25,200,"Equipment","","eq_mezcladora"),
 "vib":("Concrete vibrator","Vibrador","work",50,200,"Equipment","","eq_vibrador"),
 "cmp":("Compactor","Compactadora","work",81.25,200,"Equipment","","eq_compactadora"),
 "and":("Scaffold bay","Andamio (cuerpo)","work",15,400,"Equipment","","eq_andamio"),
 "cem":("Cement 42.5 kg","Cemento 42.5 kg","material",228,0,"Materials","saco","cem_gris_425"),
 "cal":("Hydrated lime","Cal hidratada","material",92,0,"Materials","saco","cal"),
 "are":("River sand","Arena de río","material",500,0,"Materials","m³","arena"),
 "gra":("Gravel 3/4","Grava 3/4","material",620,0,"Materials","m³","grava_34"),
 "pid":("Pea gravel 1/2","Piedrín 1/2","material",600,0,"Materials","m³","piedrin_12"),
 "raf":("Select fill","Ráfaga / selecto","material",450,0,"Materials","m³","rafaga"),
 "agu":("Water","Agua","material",60,0,"Materials","m³","agua"),
 "vol":("Haul trip 6 m³","Viaje de acarreo 6 m³","material",1500,0,"Transport","viaje","viaje_acarreo"),
 "ace":("Rebar by kg","Acero por kg","material",47.5,0,"Steel","kg","acero_kg"),
 "v38":("Rebar 3/8 x 6 m","Varilla 3/8 x 6 m","material",158,0,"Steel","u","var38_6m"),
 "v12":("Rebar 1/2 x 6 m","Varilla 1/2 x 6 m","material",282,0,"Steel","u","var12_6m"),
 "v58":("Rebar 5/8 x 6 m","Varilla 5/8 x 6 m","material",438,0,"Steel","u","var58_6m"),
 "v34":("Rebar 3/4 x 6 m","Varilla 3/4 x 6 m","material",632,0,"Steel","u","var34_6m"),
 "mal":("Welded mesh","Malla electrosoldada","material",88,0,"Steel","m²","malla_electro"),
 "ala":("Tie wire","Alambre de amarre","material",38,0,"Steel","lb","alambre_amarre"),
 "pua":("Barbed wire","Alambre de púas","material",18,0,"Steel","m","alambre_puas"),
 "cic":("Chain-link mesh","Malla ciclónica","material",175,0,"Steel","m²","malla_ciclon"),
 "pos":("Concrete post 2.4 m","Poste de concreto 2.4 m","material",285,0,"Precast","u","poste_concreto"),
 "b15":("Block 15 cm","Bloque 15 cm","material",26,0,"Precast","u","bloque15"),
 "b10":("Block 10 cm","Bloque 10 cm","material",21,0,"Precast","u","bloque10"),
 "vig":("Prestressed joist","Vigueta pretensada","material",98,0,"Precast","m","vigueta"),
 "bov":("Vault block","Bovedilla","material",36,0,"Precast","u","bovedilla"),
 "ado":("Paving block 6 cm","Adoquín 6 cm","material",285,0,"Precast","m²","adoquin"),
 "mad":("Pine lumber","Madera de pino","material",24,0,"Timber","pt","madera_pino"),
 "ply":("Plycem board 6 mm","Placa Plycem 6 mm","material",560,0,"Timber","hoja","plycem_6mm"),
 "cl2":("Nails 2.5","Clavos 2.5","material",32,0,"Hardware","lb","clavos_25"),
 "cl3":("Nails 3","Clavos 3","material",30,0,"Hardware","lb","clavos_3"),
 "tor":("Roofing screw","Tornillo de lámina","material",4,0,"Hardware","u","tornillo_lamina"),
 "tdw":("Drywall screw","Tornillo drywall","material",1.2,0,"Hardware","u","tornillo_dw"),
 "dis":("Cutting disc","Disco de corte","material",45,0,"Hardware","u","disco_corte"),
 "cin":("Insulating tape","Cinta aislante","material",28,0,"Hardware","u","cinta_aislar"),
 "sel":("Silicone sealant","Sellador de silicón","material",95,0,"Hardware","u","sellador"),
 "pla":("Polyethylene sheet","Polietileno negro","material",12,0,"Hardware","m²","plastico_negro"),
 "l8":("Roof sheet 8 ft","Lámina 8 pies","material",235,0,"Roofing","u","lamina_g26_8"),
 "l12":("Roof sheet 12 ft","Lámina 12 pies","material",352,0,"Roofing","u","lamina_g26_12"),
 "luz":("Aluzinc sheet 12 ft","Lámina aluzinc 12 pies","material",410,0,"Roofing","u","lamina_az26_12"),
 "cum":("Ridge cap 3 m","Cumalate 3 m","material",280,0,"Roofing","u","cumalate"),
 "imp":("Waterproofing","Impermeabilizante","material",450,0,"Roofing","gal","impermeab"),
 "cer":("Floor tile box","Caja cerámica piso","material",295,0,"Finishes","caja","ceramica_piso"),
 "cew":("Wall tile box","Caja cerámica pared","material",310,0,"Finishes","caja","ceramica_pared"),
 "por":("Porcelain tile box","Caja porcelanato","material",520,0,"Finishes","caja","porcelanato"),
 "peg":("Tile adhesive 20 kg","Pega cerámica 20 kg","material",150,0,"Finishes","saco","pega_ceramica"),
 "gro":("Grout 1 kg","Boquilla 1 kg","material",45,0,"Finishes","kg","grout"),
 "pin":("Latex paint","Pintura látex","material",465,0,"Finishes","gal","pintura_latex"),
 "pex":("Exterior paint","Pintura exterior","material",560,0,"Finishes","gal","pintura_ext"),
 "pac":("Enamel paint","Pintura de aceite","material",520,0,"Finishes","gal","pintura_aceite"),
 "ant":("Anti-corrosive","Anticorrosivo","material",430,0,"Finishes","gal","anticorrosivo"),
 "lij":("Sandpaper","Hoja de lija","material",12,0,"Finishes","u","lija"),
 "rod":("Paint roller","Rodillo","material",85,0,"Finishes","u","rodillo"),
 "bro":("Paint brush","Brocha","material",65,0,"Finishes","u","brocha"),
 "pue":("Wood door c/ frame","Puerta de madera c/ marco","material",2350,0,"Finishes","u","puerta_madera"),
 "crr":("Lock set","Cerradura","material",385,0,"Finishes","u","cerradura"),
 "bis":("Hinge 3","Bisagra 3","material",45,0,"Finishes","u","bisagra"),
 "ven":("Aluminium window","Ventana de aluminio","material",1650,0,"Finishes","m²","ventana_alum"),
 "vid":("Clear glass 6 mm","Vidrio claro 6 mm","material",520,0,"Finishes","m²","vidrio_6mm"),
 "c12":("Cable THW #12","Cable THW #12","material",14,0,"Electrical","m","cable_thw12"),
 "c10":("Cable THW #10","Cable THW #10","material",22,0,"Electrical","m","cable_thw10"),
 "c8":("Cable THW #8","Cable THW #8","material",34,0,"Electrical","m","cable_thw8"),
 "k12":("Conduit PVC 1/2","Conduit PVC 1/2","material",28,0,"Electrical","tubo","conduit_pvc12"),
 "k34":("Conduit PVC 3/4","Conduit PVC 3/4","material",38,0,"Electrical","tubo","conduit_pvc34"),
 "cr":("Rectangular box","Caja rectangular","material",12,0,"Electrical","u","caja_rect"),
 "co":("Octagonal box","Caja octogonal","material",15,0,"Electrical","u","caja_oct"),
 "tom":("Duplex outlet","Tomacorriente doble","material",68,0,"Electrical","u","tomacorriente"),
 "int":("Switch","Interruptor","material",55,0,"Electrical","u","interruptor"),
 "brk":("Breaker 1x20","Breaker 1x20","material",145,0,"Electrical","u","breaker_1x20"),
 "cc":("Load center","Centro de carga","material",520,0,"Electrical","u","centro_carga"),
 "led":("LED bulb 9 W","Foco LED 9 W","material",65,0,"Electrical","u","foco_led"),
 "elo":("Ground rod","Electrodo de tierra","material",240,0,"Electrical","u","electrodo"),
 "p12":("PVC pressure 1/2","PVC presión 1/2","material",92,0,"Plumbing","tubo","pvc_pres12"),
 "p34":("PVC pressure 3/4","PVC presión 3/4","material",135,0,"Plumbing","tubo","pvc_pres34"),
 "s2":("PVC sanitary 2","PVC sanitario 2","material",135,0,"Plumbing","tubo","pvc_san2"),
 "s4":("PVC sanitary 4","PVC sanitario 4","material",295,0,"Plumbing","tubo","pvc_san4"),
 "cd2":("Elbow 2","Codo 2","material",18,0,"Plumbing","u","codo_pvc2"),
 "te12":("Tee 1/2","Tee 1/2","material",12,0,"Plumbing","u","tee_pvc12"),
 "gp":("PVC glue","Pegamento PVC","material",185,0,"Plumbing","u","pega_pvc"),
 "llp":("Stop valve 1/2","Llave de paso 1/2","material",95,0,"Plumbing","u","llave_paso"),
 "lll":("Basin faucet","Llave de lavamanos","material",450,0,"Plumbing","u","llave_lav"),
 "mez":("Shower mixer","Mezcladora de ducha","material",850,0,"Plumbing","u","mezcl_ducha"),
 "ino":("Toilet","Inodoro","material",1450,0,"Plumbing","u","inodoro"),
 "lav":("Basin c/ pedestal","Lavamanos","material",1250,0,"Plumbing","u","lavamanos"),
 "lvt":("Kitchen sink","Lavatrastos","material",1850,0,"Plumbing","u","lavatrastos"),
 "reg":("Inspection box","Caja de registro","material",185,0,"Plumbing","u","registro"),
 "trp":("P-trap","Trampa P","material",85,0,"Plumbing","u","trampa_p"),
 "tnk":("Water tank 1100 L","Tanque 1100 L","material",1650,0,"Plumbing","u","tanque_1100"),
 "bmb":("Water pump 1/2 HP","Bomba 1/2 HP","material",2350,0,"Plumbing","u","bomba_05"),
}
QTO_LOOKUP = {e[7]: k for k, e in POOL.items() if len(e) > 7 and e[7]}

# task row: (level, "EN|ES", days, "preds by row", pct, "res:units,...")
TEMPLATES = {
 "House construction (demo)": ("Buildings", 35, [
  (1,"1. Preliminaries|1. Preliminares",0,"",0,""),
  (2,"Design & permits|Diseño y permisos",10,"",100,"pm:100,arc:50"),
  (2,"Site clearing|Limpieza y chapeo",3,"2",100,"hel:200"),
  (2,"Layout & levels|Trazo y niveles",2,"3",100,"mas:100,hel:100,sur:50"),
  (1,"2. Earthworks|2. Movimiento de tierras",0,"",0,""),
  (2,"Excavation|Excavación",4,"4",80,"exc:100,hel:200"),
  (2,"Haul & disposal|Acarreo y bote",2,"6SS+2",60,"vol:6"),
  (2,"Compacted fill|Relleno compactado",3,"6",0,"hel:300,cmp:100,raf:25"),
  (1,"3. Foundations|3. Cimentación",0,"",0,""),
  (2,"Footing concrete|Concreto de zapatas",3,"8",40,"mas:200,hel:400,cem:100,are:6,gra:8,agu:2"),
  (2,"Footing rebar|Acero de zapatas",2,"8",40,"fie:200,ace:800,ala:20"),
  (2,"Foundation wall|Muro de cimiento",4,"10,11",0,"mas:200,hel:200,b15:600,cem:20"),
  (2,"Backfill & compact|Relleno y compactación",2,"12",0,"hel:200,cmp:100"),
  (2,"Slab on grade|Firme de concreto",4,"13",0,"mas:200,hel:300,cem:150,are:9,gra:12,pla:120"),
  (1,"4. Structure|4. Estructura",0,"",0,""),
  (2,"Tie columns|Columnas de amarre",4,"14",0,"car:100,fie:100,ace:450,cem:60,mad:120"),
  (2,"Masonry walls 15 cm|Muros de bloque 15 cm",10,"16",0,"mas:300,hel:300,b15:2200,cem:60,are:6"),
  (2,"Boundary wall|Muro perimetral",6,"16",0,"mas:200,hel:100,b15:800"),
  (2,"Ring beam|Solera de amarre",3,"17",0,"car:100,fie:100,ace:350,cem:50"),
  (1,"5. Roof|5. Cubierta",0,"",0,""),
  (2,"Timber structure|Estructura de madera",5,"19",0,"car:200,hel:100,mad:400,cl3:40"),
  (2,"Roofing sheets|Instalación de lámina",4,"21",0,"car:100,hel:100,l12:80,tor:400"),
  (2,"Ridge & flashings|Cumalate y remates",2,"22",0,"car:100,cum:6,sel:4"),
  (1,"6. MEP rough-in|6. Instalaciones",0,"",0,""),
  (2,"Electrical rough-in|Instalación eléctrica",6,"17SS+3",0,"ele:100,hel:100,c12:220,k12:20,cr:24"),
  (2,"Plumbing rough-in|Instalación sanitaria",5,"17SS+4",0,"plo:100,hel:100,p12:12,s2:8,gp:2"),
  (1,"7. Finishes|7. Acabados",0,"",0,""),
  (2,"Plaster walls|Repello de muros",8,"19,25,26",0,"mas:200,hel:200,cem:60,are:10"),
  (2,"Floor tile|Piso cerámico",6,"28",0,"mas:100,hel:100,cer:80,peg:30,gro:25"),
  (2,"Paint|Pintura",5,"28SS+5",0,"pai:200,pin:14,lij:20"),
  (2,"Doors & windows|Puertas y ventanas",3,"30",0,"car:100,pue:5,ven:14,crr:5,bis:15"),
  (2,"Fixtures & devices|Aparatos y salidas",2,"31",0,"ele:100,plo:100,tom:16,int:8,led:12"),
  (1,"8. Closeout|8. Cierre",0,"",0,""),
  (2,"Final cleaning|Limpieza final",2,"32",0,"hel:200"),
  (2,"Handover|Entrega",0,"34",0,"pm:100")]),
 "Two-storey house": ("Buildings", 0, [
  (1,"Design & permits|Diseño y permisos",12,"",0,"pm:100,arc:100,ing:50"),
  (1,"Site clearing & layout|Limpieza y trazo",4,"1",0,"hel:300,mas:100,sur:50"),
  (1,"Excavation|Excavación",5,"2",0,"exc:100,hel:200"),
  (1,"Footings & rebar|Zapatas y acero",6,"3",0,"mas:200,fie:200,cem:140,ace:1400,are:8,gra:11"),
  (1,"Foundation walls|Muros de cimiento",5,"4",0,"mas:200,hel:200,b15:700"),
  (1,"Backfill & ground slab|Relleno y firme",5,"5",0,"hel:300,cmp:100,cem:160,are:10,gra:13,pla:130"),
  (1,"Ground floor columns|Columnas planta baja",5,"6",0,"car:100,fie:200,ace:900,cem:90,mad:200"),
  (1,"Ground floor masonry|Mampostería planta baja",12,"7",0,"mas:300,hel:300,b15:2600,cem:70"),
  (1,"Ground floor ring beam|Solera planta baja",4,"8",0,"car:100,fie:100,ace:600,cem:70"),
  (1,"Vigueta & bovedilla slab|Losa vigueta y bovedilla",8,"9",0,"mas:200,hel:200,vig:220,bov:1300,cem:110,mal:150,and:200"),
  (1,"Shoring & curing|Apuntalamiento y curado",7,"10",0,"car:50,hel:50"),
  (1,"Second floor columns|Columnas planta alta",5,"11",0,"car:100,fie:200,ace:850,cem:85"),
  (1,"Second floor masonry|Mampostería planta alta",12,"12",0,"mas:300,hel:300,b15:2400"),
  (1,"Upper ring beam|Solera superior",4,"13",0,"car:100,fie:100,ace:550,cem:65"),
  (1,"Roof structure|Estructura de techo",6,"14",0,"car:200,hel:100,mad:450,cl3:45"),
  (1,"Roofing sheets|Lámina de techo",5,"15",0,"car:100,hel:100,l12:95,tor:480"),
  (1,"Stairs|Escaleras",5,"9",0,"car:100,fie:100,ace:400,cem:60"),
  (1,"MEP rough-in|Instalaciones",10,"13SS+4",0,"ele:200,plo:200,c12:420,k12:40,p12:24,s2:16"),
  (1,"Plaster|Repello",12,"14,18",0,"mas:300,hel:300,cem:110,are:18"),
  (1,"Floor & wall tile|Piso y enchape",12,"19",0,"mas:200,hel:200,cer:150,cew:40,peg:65,gro:50"),
  (1,"Paint|Pintura",8,"20SS+6",0,"pai:200,pin:26"),
  (1,"Doors, windows & fixtures|Puertas, ventanas y aparatos",6,"21",0,"car:200,ele:100,plo:100,pue:9,ven:22,tom:28,led:20"),
  (1,"Cleaning & handover|Limpieza y entrega",3,"22",0,"hel:300,pm:100")]),
 "Apartment block (4 units)": ("Buildings", 0, [
  (1,"Design & permits|Diseño y permisos",20,"",0,"pm:100,arc:100,ing:100"),
  (1,"Site prep & layout|Preparación y trazo",6,"1",0,"exc:100,hel:300,sur:100"),
  (1,"Footings|Zapatas",10,"2",0,"mas:300,fie:300,cem:260,ace:2600,are:16,gra:21"),
  (1,"Foundation walls & backfill|Cimiento y relleno",8,"3",0,"mas:200,hel:300,b15:900,cmp:100"),
  (1,"Ground slab|Losa de piso",8,"4",0,"mas:200,hel:300,cem:220,are:14,gra:18,pla:200"),
  (1,"Columns & beams frame|Marco de columnas y vigas",14,"5",0,"car:200,fie:300,ace:3200,cem:300,mad:400"),
  (1,"Masonry walls|Muros de bloque",20,"6",0,"mas:400,hel:400,b15:5200,cem:140"),
  (1,"Vigueta slabs|Losas de vigueta",16,"7",0,"mas:300,hel:300,vig:520,bov:3100,cem:260,mal:360,and:400"),
  (1,"Roof structure & sheets|Techo y lámina",12,"8",0,"car:200,hel:200,mad:500,l12:150,tor:750"),
  (1,"Electrical rough-in|Eléctrico",16,"7SS+6",0,"ele:300,c12:900,k12:80,cr:60,cc:4"),
  (1,"Plumbing rough-in|Hidrosanitario",16,"7SS+6",0,"plo:300,p12:60,s2:32,s4:12,gp:8"),
  (1,"Plaster|Repello",18,"8,10,11",0,"mas:400,hel:400,cem:220,are:34"),
  (1,"Tile floors & baths|Pisos y enchapes",18,"12",0,"mas:300,hel:300,cer:320,cew:90,peg:120,gro:95"),
  (1,"Paint|Pintura",12,"13SS+8",0,"pai:300,pin:50"),
  (1,"Doors & windows|Puertas y ventanas",10,"14",0,"car:300,pue:20,ven:48,crr:20"),
  (1,"Fixtures & devices|Aparatos y salidas",8,"15",0,"ele:200,plo:200,tom:60,int:30,led:40,ino:4,lav:4"),
  (1,"Water tanks & pumps|Tanques y bombas",4,"16",0,"plo:200,tnk:4,bmb:2,llp:8"),
  (1,"External works & paving|Obras exteriores",8,"9",0,"mas:200,hel:200,ado:120,gra:30"),
  (1,"Testing & commissioning|Pruebas y puesta en marcha",4,"17,18",0,"ele:100,plo:100,ing:100"),
  (1,"Cleaning & handover|Limpieza y entrega",4,"19",0,"hel:400,pm:100")]),
 "Warehouse / industrial shed": ("Buildings", 0, [
  (1,"Design & permits|Diseño y permisos",15,"",0,"arc:100,ing:100,pm:50"),
  (1,"Earthworks|Movimiento de tierras",8,"1",0,"exc:100,vol:12,cmp:100"),
  (1,"Footings|Cimentaciones",12,"2",0,"mas:300,fie:200,cem:300,ace:2800,are:18,gra:24"),
  (1,"Steel fabrication|Fabricación de estructura",15,"1",0,"sol:200,ing:50,ant:20"),
  (1,"Steel erection|Montaje de estructura",10,"3,4",0,"sol:300,ope:100,and:200"),
  (1,"Floor slab|Losa de piso",10,"5",0,"mas:300,hel:400,cem:600,are:38,gra:50,mal:400"),
  (1,"Roofing & cladding|Cubierta y cerramiento",10,"5",0,"car:200,hel:200,l12:420,tor:2100"),
  (1,"Electrical & lighting|Eléctrico e iluminación",8,"7",0,"ele:200,c12:600,k34:40,led:60,cc:2"),
  (1,"Fire & sanitary|Contra incendio y sanitario",6,"7",0,"plo:200,s2:20,s4:10,reg:4"),
  (1,"Dock & doors|Andenes y portones",5,"6",0,"car:200,sol:100"),
  (1,"Yard paving|Pavimento de patio",6,"6",0,"mas:200,hel:200,ado:200,gra:40,cmp:100"),
  (1,"Masonry office block|Bloque de oficinas",10,"3",0,"mas:200,hel:200,b15:900"),
  (1,"Office finishes|Acabados de oficina",8,"12",0,"mas:100,pai:100,cer:60,pin:12"),
  (1,"Painting & marking|Pintura y señalización",4,"11,13",0,"pai:100,pin:10"),
  (1,"Commissioning|Puesta en marcha",3,"8,9,10,14",0,"ing:100,ele:100"),
  (1,"Handover|Entrega",0,"15",0,"pm:100")]),
 "Classroom block": ("Buildings", 0, [
  (1,"Design & permits|Diseño y permisos",12,"",0,"arc:100,ing:50,pm:50"),
  (1,"Layout & clearing|Trazo y limpieza",4,"1",0,"hel:300,mas:100,sur:50"),
  (1,"Footings & frame|Zapatas y marco",12,"2",0,"mas:300,fie:200,cem:240,ace:2200,mad:300"),
  (1,"Masonry walls|Muros de bloque",14,"3",0,"mas:300,hel:300,b15:3000,cem:80"),
  (1,"Ring beam & slab|Solera y losa",10,"4",0,"mas:200,fie:100,vig:300,bov:1800,cem:180,mal:210"),
  (1,"Roof structure & sheets|Techo y lámina",8,"5",0,"car:200,hel:100,mad:350,l12:120,tor:600"),
  (1,"Electrical|Eléctrico",8,"4SS+4",0,"ele:200,c12:400,k12:36,cr:36,led:30,cc:2"),
  (1,"Sanitary|Sanitario",6,"4SS+4",0,"plo:100,p12:20,s2:12,reg:3"),
  (1,"Plaster|Repello",10,"5,7,8",0,"mas:300,hel:300,cem:120,are:20"),
  (1,"Floors|Pisos",8,"9",0,"mas:200,hel:200,cer:180,peg:60,gro:50"),
  (1,"Paint|Pintura",6,"10SS+4",0,"pai:200,pin:28"),
  (1,"Doors & windows|Puertas y ventanas",6,"11",0,"car:200,pue:8,ven:30"),
  (1,"Fixtures & boards|Aparatos y tableros",4,"12",0,"ele:100,plo:100,tom:24,led:24,ino:4,lav:4"),
  (1,"Cleaning & handover|Limpieza y entrega",3,"13",0,"hel:300,pm:100")]),
 "Health clinic": ("Buildings", 0, [
  (1,"Design & permits|Diseño y permisos",14,"",0,"arc:100,ing:100,pm:50"),
  (1,"Site prep|Preparación de sitio",4,"1",0,"exc:100,hel:200"),
  (1,"Foundations|Cimentación",10,"2",0,"mas:300,fie:200,cem:220,ace:2000"),
  (1,"Structure frame|Marco estructural",12,"3",0,"car:200,fie:200,ace:2400,cem:240,mad:350"),
  (1,"Masonry & partitions|Mampostería y divisiones",14,"4",0,"mas:300,hel:300,b15:2600,ply:60"),
  (1,"Roof & waterproofing|Techo e impermeabilización",8,"5",0,"car:200,l12:110,imp:12"),
  (1,"Electrical & backup|Eléctrico y respaldo",10,"5SS+5",0,"ele:300,c12:600,cc:3,brk:12,elo:2"),
  (1,"Plumbing & medical points|Hidrosanitario y puntos médicos",10,"5SS+5",0,"plo:200,p12:50,s2:20,gp:6"),
  (1,"HVAC mini-split|A/C mini-split",6,"6,7",0,"hva:200,ele:100"),
  (1,"Plaster & tile|Repello y enchape",12,"6,8",0,"mas:300,hel:300,cem:110,cer:200,cew:60,peg:80"),
  (1,"Washable paint|Pintura lavable",6,"10",0,"pai:200,pin:26"),
  (1,"Doors & windows|Puertas y ventanas",6,"11",0,"car:200,pue:12,ven:26"),
  (1,"Fixtures & equipment|Aparatos y equipo",5,"12",0,"ele:100,plo:100,tom:40,led:36,ino:6,lav:6"),
  (1,"Commissioning & handover|Puesta en marcha y entrega",4,"9,13",0,"ing:100,ele:100,pm:100")]),
 "Perimeter wall (block)": ("Structure & civil", 0, [
  (1,"Layout & clearing|Trazo y limpieza",2,"",0,"hel:200,mas:50"),
  (1,"Trench excavation|Zanja de cimiento",3,"1",0,"hel:300"),
  (1,"Foundation concrete|Cimiento corrido",3,"2",0,"mas:200,hel:300,cem:110,are:7,gra:9"),
  (1,"Tie columns|Columnas de amarre",4,"3",0,"car:100,fie:100,ace:800,cem:60,mad:150"),
  (1,"Block masonry|Mampostería de bloque",8,"4",0,"mas:300,hel:300,b15:1100,cem:35"),
  (1,"Top beam|Solera superior",3,"5",0,"mas:100,fie:100,ace:420,cem:45"),
  (1,"Plaster 2 faces|Repello dos caras",6,"6",0,"mas:200,hel:200,cem:50,are:9"),
  (1,"Barbed wire|Alambre de púas",2,"7",0,"hel:100,pua:120"),
  (1,"Paint|Pintura",3,"8",0,"pai:100,pex:8"),
  (1,"Handover|Entrega",0,"9",0,"pm:50")]),
 "Chain-link fence": ("Structure & civil", 0, [
  (1,"Layout & clearing|Trazo y limpieza",2,"",0,"hel:200"),
  (1,"Post holes|Hoyos para postes",2,"1",0,"hel:200"),
  (1,"Concrete posts|Postes de concreto",3,"2",0,"mas:100,hel:100,pos:22,cem:30"),
  (1,"Post setting & curing|Colocación y curado",3,"3",0,"hel:100"),
  (1,"Chain-link mesh|Malla ciclónica",4,"4",0,"mas:100,hel:100,cic:180,ala:10"),
  (1,"Tension wire & braces|Tensor y puntales",2,"5",0,"mas:100,pua:60"),
  (1,"Gate fabrication & install|Fabricación e instalación de portón",3,"4",0,"sol:100,ant:4,pac:4"),
  (1,"Inspection|Inspección",0,"6,7",0,"pm:50")]),
 "Retaining wall": ("Structure & civil", 0, [
  (1,"Layout & excavation|Trazo y excavación",4,"",0,"exc:100,hel:200"),
  (1,"Levelling concrete|Concreto de limpieza",1,"1",0,"mas:100,cem:20,are:2,gra:3"),
  (1,"Footing rebar & concrete|Zapata: acero y concreto",5,"2",0,"fie:200,mas:200,ace:1200,cem:150,are:9,gra:12"),
  (1,"Wall stem|Muro de contención",8,"3",0,"mas:300,fie:200,ace:1600,cem:220,mad:300"),
  (1,"Weep holes & filter|Lloraderos y filtro",2,"4",0,"mas:100,s2:12,gra:15"),
  (1,"Backfill & compaction|Relleno y compactación",5,"5",0,"hel:300,cmp:100,raf:60"),
  (1,"Drainage blanket|Capa drenante",2,"6",0,"hel:100,gra:20"),
  (1,"Facing & finish|Acabado de cara",3,"7",0,"mas:100,cem:25"),
  (1,"Handover|Entrega",0,"8",0,"ing:50")]),
 "Footings & concrete frame": ("Structure & civil", 0, [
  (1,"Layout & levels|Trazo y niveles",2,"",0,"mas:100,hel:100,sur:50"),
  (1,"Excavation|Excavación",4,"1",0,"exc:100,hel:200"),
  (1,"Levelling concrete|Concreto de limpieza",1,"2",0,"mas:100,cem:25"),
  (1,"Footing rebar|Acero de zapatas",3,"3",0,"fie:200,ace:1500,ala:35"),
  (1,"Footing concrete|Concreto de zapatas",3,"4",0,"mas:200,hel:400,cem:180,are:11,gra:14,mix:100,vib:100"),
  (1,"Column rebar & forms|Acero y formaleta de columnas",5,"5",0,"fie:200,car:200,ace:1800,mad:350,cl2:40"),
  (1,"Column concrete|Concreto de columnas",3,"6",0,"mas:200,hel:300,cem:150,are:9,gra:12,vib:100"),
  (1,"Beam forms & rebar|Formaleta y acero de vigas",6,"7",0,"car:200,fie:200,ace:2000,mad:400"),
  (1,"Beam concrete|Concreto de vigas",3,"8",0,"mas:200,hel:400,cem:200,gra:16,vib:100"),
  (1,"Curing & stripping|Curado y desencofrado",7,"9",0,"hel:100")]),
 "Vigueta & bovedilla slab": ("Structure & civil", 0, [
  (1,"Layout & shoring|Trazo y apuntalamiento",3,"",0,"car:200,hel:200,and:300,mad:200"),
  (1,"Vigueta placement|Colocación de vigueta",2,"1",0,"mas:200,hel:200,vig:180"),
  (1,"Bovedilla placement|Colocación de bovedilla",2,"2",0,"mas:200,hel:200,bov:1100"),
  (1,"Mesh & conduits|Malla y tubería",2,"3",0,"fie:100,mal:130,k12:12"),
  (1,"Compression concrete|Concreto de compresión",2,"4",0,"mas:200,hel:300,cem:110,are:7,gra:9,mix:100,vib:100"),
  (1,"Curing|Curado",7,"5",0,"hel:50"),
  (1,"Stripping shoring|Desapuntalamiento",2,"6",0,"car:100,hel:100"),
  (1,"Inspection|Inspección",0,"7",0,"ing:50")]),
 "Concrete floor & paving": ("Structure & civil", 0, [
  (1,"Layout & levels|Trazo y niveles",1,"",0,"mas:100,hel:100"),
  (1,"Excavation & haul|Excavación y acarreo",3,"1",0,"exc:100,vol:8"),
  (1,"Compacted base|Base compactada",3,"2",0,"hel:300,cmp:100,raf:40"),
  (1,"Vapor barrier|Barrera de vapor",1,"3",0,"hel:200,pla:120"),
  (1,"Mesh & dowels|Malla y dovelas",2,"4",0,"fie:200,mal:120,ace:200"),
  (1,"Concrete pour|Fundición de concreto",2,"5",0,"mas:200,hel:400,cem:180,are:11,gra:14,mix:100,vib:100"),
  (1,"Curing|Curado",7,"6",0,"hel:50"),
  (1,"Saw-cut joints|Corte de juntas",1,"7",0,"hel:100,dis:6"),
  (1,"Sealing & cleaning|Sellado y limpieza",2,"8",0,"hel:200,sel:8")]),
 "Water tank & cistern": ("Structure & civil", 0, [
  (1,"Layout & excavation|Trazo y excavación",3,"",0,"exc:100,hel:200"),
  (1,"Cistern base slab|Losa de fondo de cisterna",2,"1",0,"mas:100,fie:100,cem:60,ace:250,are:4,gra:5"),
  (1,"Cistern walls|Paredes de cisterna",4,"2",0,"mas:200,fie:100,b15:400,cem:50,ace:300"),
  (1,"Waterproofing inside|Impermeabilización interior",2,"3",0,"mas:100,imp:8"),
  (1,"Curing & testing|Curado y prueba",5,"4",0,"hel:50,plo:50"),
  (1,"Tank base & tower|Base y torre del tanque",3,"1",0,"mas:100,fie:100,cem:50,ace:250,sol:100"),
  (1,"Tank erection|Montaje de tanque",1,"6",0,"plo:100,hel:200,tnk:2"),
  (1,"Supply & distribution|Alimentación y distribución",3,"7",0,"plo:100,p12:20,p34:8,llp:6"),
  (1,"Pump & commissioning|Bomba y puesta en marcha",2,"5,8",0,"plo:100,ele:100,bmb:1,brk:2")]),
 "Septic tank & soakaway": ("Site & infrastructure", 0, [
  (1,"Layout & permits|Trazo y permisos",2,"",0,"pm:50,mas:50"),
  (1,"Excavation|Excavación",3,"1",0,"exc:100,hel:200"),
  (1,"Base slab|Losa de fondo",2,"2",0,"mas:100,fie:100,cem:50,ace:200"),
  (1,"Septic walls & lid|Paredes y tapa",4,"3",0,"mas:200,fie:100,b15:350,cem:60,ace:300"),
  (1,"Soakaway trench & gravel|Pozo de absorción",3,"2",0,"hel:200,gra:25,s2:10"),
  (1,"Curing|Curado",7,"4",0,"hel:50"),
  (1,"Inlet/outlet & vents|Entrada, salida y venteos",2,"6,5",0,"plo:100,s4:6,reg:3,trp:2"),
  (1,"Backfill & handover|Relleno y entrega",2,"7",0,"hel:200,pm:50")]),
 "Earthworks & site prep": ("Site & infrastructure", 0, [
  (1,"Topographic survey|Levantamiento topográfico",2,"",0,"sur:100"),
  (1,"Clearing & grubbing|Limpieza y descapote",3,"1",0,"exc:100,hel:200"),
  (1,"Cut & fill|Corte y relleno",5,"2",0,"exc:100,vol:20,raf:150"),
  (1,"Subgrade compaction|Compactación de subrasante",3,"3",0,"cmp:100,hel:200"),
  (1,"Select base course|Base selecta",4,"4",0,"vol:15,gra:120,cmp:100"),
  (1,"Temporary drainage|Drenaje temporal",2,"4",0,"hel:200,s2:8"),
  (1,"Site fencing & signage|Cercado y señalización",2,"1",0,"hel:100,cic:60,pos:10"),
  (1,"Platform handover|Entrega de plataforma",0,"5,6,7",0,"sur:50,pm:50")]),
 "Access road & paving": ("Site & infrastructure", 0, [
  (1,"Survey & setting out|Topografía y replanteo",2,"",0,"sur:100"),
  (1,"Clearing|Limpieza",3,"1",0,"exc:100,hel:200"),
  (1,"Cut & fill|Corte y relleno",5,"2",0,"exc:100,vol:20,raf:180"),
  (1,"Subgrade compaction|Compactación de subrasante",3,"3",0,"cmp:100,hel:200"),
  (1,"Granular base|Base granular",4,"4",0,"vol:15,gra:140,cmp:100"),
  (1,"Edge forms & curbs|Bordes y cunetas",3,"5",0,"car:100,mas:100,cem:60,mad:80"),
  (1,"Adoquín paving|Adoquinado",5,"6",0,"mas:300,hel:300,ado:260,are:12"),
  (1,"Sand bedding & compaction|Cama de arena y compactación",2,"7",0,"hel:200,are:10,cmp:100"),
  (1,"Drainage & culverts|Drenaje y alcantarillas",4,"5",0,"mas:100,hel:200,s4:12,cem:40"),
  (1,"Signage & handover|Señalización y entrega",2,"8,9",0,"hel:100,pm:50")]),
 "Storm drainage & culverts": ("Site & infrastructure", 0, [
  (1,"Survey & layout|Topografía y trazo",2,"",0,"sur:100"),
  (1,"Trench excavation|Excavación de zanja",4,"1",0,"exc:100,hel:200"),
  (1,"Bedding concrete|Cama de concreto",2,"2",0,"mas:100,cem:40,are:4,gra:5"),
  (1,"Pipe laying|Tendido de tubería",4,"3",0,"plo:200,hel:200,s4:24"),
  (1,"Manholes & boxes|Pozos y cajas",4,"4",0,"mas:200,hel:200,b15:400,cem:50,reg:8"),
  (1,"Headwalls & aprons|Cabezales y delantales",3,"5",0,"mas:100,fie:100,cem:45,ace:250"),
  (1,"Flow test|Prueba de flujo",1,"6",0,"plo:100"),
  (1,"Backfill & compaction|Relleno y compactación",4,"7",0,"hel:300,cmp:100,raf:60"),
  (1,"Surface restoration|Restitución de superficie",3,"8",0,"mas:100,hel:100,ado:60")]),
 "Water supply line": ("Site & infrastructure", 0, [
  (1,"Route survey|Trazo de ruta",2,"",0,"sur:100"),
  (1,"Permits & easements|Permisos y servidumbres",10,"1",0,"pm:50"),
  (1,"Material delivery|Entrega de material",4,"2",0,"vol:6,p12:60,p34:30"),
  (1,"Trenching|Apertura de zanja",6,"3",0,"exc:100,hel:300"),
  (1,"Pipe laying & joints|Tendido y juntas",8,"4",0,"plo:200,hel:300,gp:8"),
  (1,"Valves & chambers|Válvulas y cajas",4,"5SS+4",0,"plo:200,mas:100,llp:12,reg:6"),
  (1,"Pressure test|Prueba de presión",2,"6",0,"plo:100"),
  (1,"Backfill & compaction|Relleno y compactación",5,"7",0,"hel:300,cmp:100"),
  (1,"Disinfection & handover|Desinfección y entrega",2,"8",0,"plo:100,pm:50")]),
 "Sports court": ("Site & infrastructure", 0, [
  (1,"Layout & clearing|Trazo y limpieza",2,"",0,"hel:200,mas:50,sur:50"),
  (1,"Excavation & base|Excavación y base",4,"1",0,"exc:100,vol:12,raf:80"),
  (1,"Compaction|Compactación",2,"2",0,"cmp:100,hel:200"),
  (1,"Perimeter curbs|Bordillos",2,"3",0,"mas:100,car:100,cem:40"),
  (1,"Concrete slab|Losa de concreto",4,"4",0,"mas:300,hel:400,cem:280,are:17,gra:22,mal:300,mix:100"),
  (1,"Curing|Curado",7,"5",0,"hel:50"),
  (1,"Fence & posts|Cerca y postes",4,"3",0,"mas:100,hel:100,cic:220,pos:24"),
  (1,"Lighting|Iluminación",3,"7",0,"ele:100,c12:180,k34:12,led:12,cc:1"),
  (1,"Surface paint & marking|Pintura y demarcación",3,"6,8",0,"pai:100,pin:12")]),
 "Roof structure & sheets": ("Roofing & envelope", 0, [
  (1,"Survey existing|Levantamiento existente",1,"",0,"car:100,sur:50"),
  (1,"Timber trusses|Tijerales de madera",4,"1",0,"car:200,hel:100,mad:260,cl3:35"),
  (1,"Purlins 2x4|Costaneras 2x4",3,"2",0,"car:200,mad:180"),
  (1,"Roofing sheets|Lámina",4,"3",0,"car:100,hel:200,l12:100,tor:500"),
  (1,"Ridge caps|Cumalate",1,"4",0,"car:100,cum:8"),
  (1,"Gutters & flashings|Canales y remates",2,"5",0,"car:100,hel:100,sel:6"),
  (1,"Insulation & barrier|Aislante y barrera",2,"4",0,"hel:100,pla:80"),
  (1,"Waterproofing|Impermeabilización",2,"6,7",0,"pai:100,imp:10"),
  (1,"Inspection|Inspección",0,"8",0,"pm:50")]),
 "Re-roofing & repair": ("Roofing & envelope", 0, [
  (1,"Inspection & measure|Inspección y medidas",1,"",0,"car:100,pm:50"),
  (1,"Remove old sheets|Desmontaje de lámina",2,"1",0,"hel:300"),
  (1,"Debris haul|Acarreo de escombro",1,"2",0,"vol:4"),
  (1,"Repair purlins|Reparación de costaneras",3,"3",0,"car:200,mad:120,cl3:20"),
  (1,"New sheets|Lámina nueva",4,"4",0,"car:100,hel:200,l12:95,tor:480"),
  (1,"Ridge & flashings|Cumalate y remates",2,"5",0,"car:100,cum:7,sel:6"),
  (1,"Gutters|Canales",2,"6",0,"car:100"),
  (1,"Leak test & handover|Prueba y entrega",1,"7",0,"hel:100,pm:50")]),
 "Waterproofing & roof repair": ("Roofing & envelope", 0, [
  (1,"Inspection & leak map|Inspección y mapa de filtraciones",1,"",0,"pai:100,pm:50"),
  (1,"Surface cleaning|Limpieza de superficie",2,"1",0,"hel:200"),
  (1,"Crack & joint sealing|Sellado de grietas y juntas",2,"2",0,"mas:100,sel:10"),
  (1,"Primer coat|Primario",1,"3",0,"pai:100,imp:6"),
  (1,"First membrane coat|Primera capa",2,"4",0,"pai:200,imp:12"),
  (1,"Second coat|Segunda capa",2,"5",0,"pai:200,imp:12"),
  (1,"Flood test & handover|Prueba de inundación y entrega",2,"6",0,"hel:100,pm:50")]),
 "Bathroom remodel": ("Finishes & remodel", 0, [
  (1,"Demolition|Demolición",2,"",0,"hel:300"),
  (1,"Debris haul|Acarreo de escombro",1,"1",0,"vol:2"),
  (1,"Plumbing rough-in|Plomería",3,"2",0,"plo:100,p12:8,s2:6,gp:2"),
  (1,"Electrical & lighting|Eléctrico e iluminación",2,"2",0,"ele:100,c12:40,cr:6,led:4"),
  (1,"Waterproofing|Impermeabilización",2,"3,4",0,"mas:100,imp:5"),
  (1,"Wall & floor tile|Enchape de pared y piso",5,"5",0,"mas:200,hel:100,cer:26,cew:20,peg:16,gro:12"),
  (1,"Fixtures install|Instalación de aparatos",2,"6",0,"plo:100,ino:1,lav:1,lll:1,mez:1"),
  (1,"Vanity & mirror|Mueble y espejo",1,"7",0,"car:100"),
  (1,"Paint & sealant|Pintura y sellador",2,"8",0,"pai:100,pin:3,sel:3"),
  (1,"Final cleaning|Limpieza final",1,"9",0,"hel:100")]),
 "Kitchen remodel": ("Finishes & remodel", 0, [
  (1,"Design & measure|Diseño y medidas",2,"",0,"arc:100"),
  (1,"Demolition|Demolición",2,"1",0,"hel:300"),
  (1,"Plumbing relocation|Reubicación de plomería",2,"2",0,"plo:100,p12:6,s2:4"),
  (1,"Electrical circuits|Circuitos eléctricos",2,"2",0,"ele:100,c12:60,cr:8,brk:2"),
  (1,"Wall repair & plaster|Resane y repello",3,"3,4",0,"mas:100,cem:12"),
  (1,"Cabinet build|Fabricación de gabinetes",6,"1",0,"car:200,mad:200,tdw:200"),
  (1,"Cabinet install|Instalación de gabinetes",3,"5,6",0,"car:200"),
  (1,"Countertop|Cubierta de trabajo",2,"7",0,"mas:100,fie:50,cem:30,ace:120"),
  (1,"Backsplash tile|Enchape de respaldo",2,"8",0,"mas:100,cew:10,peg:5,gro:4"),
  (1,"Sink & appliances|Fregadero y equipos",2,"9",0,"plo:100,ele:50,lvt:1,lll:1"),
  (1,"Paint & handover|Pintura y entrega",2,"10",0,"pai:100,pin:4")]),
 "Interior finishes package": ("Finishes & remodel", 0, [
  (1,"Surface prep & protection|Preparación y protección",2,"",0,"hel:200,pla:60"),
  (1,"Plaster walls|Repello de muros",8,"1",0,"mas:300,hel:300,cem:110,are:18"),
  (1,"Plaster ceilings|Repello de techos",5,"2",0,"mas:200,hel:200,cem:60,are:10"),
  (1,"Floor screed|Contrapiso",4,"3",0,"mas:100,hel:200,cem:50,are:8"),
  (1,"Floor tile|Piso cerámico",8,"4",0,"mas:200,hel:200,cer:160,peg:55,gro:45"),
  (1,"Wall tile wet areas|Enchape de áreas húmedas",4,"5",0,"mas:100,cew:40,peg:15,gro:12"),
  (1,"Skirting & trims|Zócalos y remates",3,"6",0,"mas:100,cer:20,peg:8"),
  (1,"Paint 2 coats|Pintura dos manos",6,"7",0,"pai:300,pin:30,lij:30,rod:6,bro:6"),
  (1,"Doors & hardware|Puertas y herrajes",4,"8",0,"car:200,pue:8,crr:8,bis:24"),
  (1,"Cleaning & handover|Limpieza y entrega",2,"9",0,"hel:300,pm:50")]),
 "Plycem partitions & ceiling": ("Finishes & remodel", 0, [
  (1,"Layout & framing lines|Trazo de divisiones",1,"",0,"car:100,mas:50"),
  (1,"Timber/metal framing|Estructura de divisiones",4,"1",0,"car:200,mad:220,cl3:25"),
  (1,"Electrical boxes & conduit|Cajas y tubería eléctrica",2,"2SS+2",0,"ele:100,k12:14,cr:14"),
  (1,"Insulation & barrier|Aislante y barrera",2,"3",0,"hel:100,pla:60"),
  (1,"Plycem boards one side|Placas Plycem una cara",3,"4",0,"car:200,ply:40,tdw:600"),
  (1,"Close second side|Cierre segunda cara",3,"5",0,"car:200,ply:40,tdw:600"),
  (1,"Ceiling boards|Cielo raso",4,"6",0,"car:200,hel:100,ply:45,tdw:700,and:200"),
  (1,"Joint finish & paint|Tratamiento de juntas y pintura",4,"7",0,"pai:200,pin:14,gro:10")]),
 "Doors & windows package": ("Finishes & remodel", 0, [
  (1,"Measure & schedule|Medidas y catálogo",2,"",0,"car:100,arc:50"),
  (1,"Procurement|Compra",10,"1",0,"pm:50,pue:10,ven:24"),
  (1,"Opening preparation|Preparación de vanos",3,"2",0,"mas:200,hel:200,cem:25"),
  (1,"Door install & hardware|Instalación de puertas y herrajes",4,"3",0,"car:200,crr:10,bis:30,cl2:20"),
  (1,"Window install & glazing|Instalación de ventanas y vidrio",4,"3",0,"mas:200,vid:24,sel:12"),
  (1,"Sealing & flashing|Sellado y remates",2,"4,5",0,"mas:100,sel:14"),
  (1,"Adjust & handover|Ajuste y entrega",1,"6",0,"car:100,pm:50")]),
 "Electrical installation": ("MEP & energy", 0, [
  (1,"Load study & layout|Estudio de carga y trazo",2,"",0,"ele:100,ing:50"),
  (1,"Conduit & boxes|Tubería y cajas",5,"1",0,"ele:200,hel:100,k12:40,cr:36,co:16"),
  (1,"Wiring pulls|Tendido de cable",5,"2",0,"ele:200,c12:600,c10:120,c8:60"),
  (1,"Load center & breakers|Centro de carga y breakers",2,"3",0,"ele:100,cc:2,brk:10"),
  (1,"Devices & fixtures|Salidas y luminarias",4,"4",0,"ele:200,tom:36,int:18,led:30"),
  (1,"Grounding system|Sistema de tierra",2,"4",0,"ele:100,elo:2,c8:30"),
  (1,"Circuit testing|Pruebas de circuitos",2,"5,6",0,"ele:100,ing:50"),
  (1,"Utility connection|Conexión a la red",3,"7",0,"ele:100,pm:50"),
  (1,"As-built & handover|Planos as-built y entrega",1,"8",0,"ele:50,pm:50")]),
 "Plumbing & sanitary": ("MEP & energy", 0, [
  (1,"Layout & fixture schedule|Trazo y catálogo de aparatos",2,"",0,"plo:100,ing:50"),
  (1,"Trenches & sleeves|Zanjas y pasos",3,"1",0,"hel:200,s2:6"),
  (1,"Cold & hot water piping|Tubería de agua fría y caliente",5,"2",0,"plo:200,p12:40,p34:12,gp:6"),
  (1,"Sanitary drainage|Drenaje sanitario",5,"2",0,"plo:200,s2:20,s4:10,gp:6"),
  (1,"Vents & traps|Venteos y trampas",2,"4",0,"plo:100,trp:6,reg:4"),
  (1,"Pressure & leak test|Prueba de presión y fugas",2,"3,5",0,"plo:100"),
  (1,"Fixture setting|Colocación de aparatos",4,"6",0,"plo:200,ino:3,lav:3,lll:3,mez:3,lvt:1"),
  (1,"Tank & pump tie-in|Conexión de tanque y bomba",3,"7",0,"plo:100,tnk:1,bmb:1,llp:6"),
  (1,"Cleaning & handover|Limpieza y entrega",1,"8",0,"plo:50,pm:50")]),
 "Solar PV 10 kW": ("MEP & energy", 0, [
  (1,"Site & load assessment|Evaluación de sitio y carga",2,"",0,"ing:100,hva:50"),
  (1,"System design|Diseño del sistema",3,"1",0,"ing:100"),
  (1,"Utility permit|Permiso de la eléctrica",10,"2",0,"pm:50"),
  (1,"Procurement|Compra de equipos",12,"2",0,"pm:100"),
  (1,"Roof reinforcement|Refuerzo de techo",3,"4",0,"car:200,mad:100"),
  (1,"Mounting structure|Estructura de montaje",3,"5,4",0,"sol:200"),
  (1,"Panel installation|Instalación de paneles",3,"6",0,"sol:200,ele:100"),
  (1,"Inverter & DC wiring|Inversor y cableado DC",3,"7",0,"ele:200,c12:180,k34:16"),
  (1,"AC connection & grounding|Conexión AC y tierra",2,"8",0,"ele:200,brk:4,elo:2,cc:1"),
  (1,"Testing & commissioning|Pruebas y puesta en marcha",2,"9,3",0,"ing:100,sol:100"),
  (1,"Monitoring & handover|Monitoreo y entrega",1,"10",0,"hva:100,pm:50")]),
 "Demolition & site clearing": ("Specialty", 0, [
  (1,"Survey & permits|Levantamiento y permisos",2,"",0,"pm:100,sur:50"),
  (1,"Disconnect utilities|Desconexión de servicios",1,"1",0,"ele:100,plo:100"),
  (1,"Soft strip (doors, windows)|Desmontaje de puertas y ventanas",2,"2",0,"car:200,hel:200"),
  (1,"Structural demolition|Demolición estructural",4,"3",0,"exc:100,hel:400"),
  (1,"Debris sorting & haul|Clasificación y acarreo",4,"4",0,"vol:20,hel:300"),
  (1,"Site grading & compaction|Nivelación y compactación",3,"5",0,"exc:100,cmp:100"),
  (1,"Clean site handover|Entrega de sitio limpio",0,"6",0,"pm:50,sur:50")]),
 "Swimming pool": ("Specialty", 0, [
  (1,"Design & layout|Diseño y trazo",3,"",0,"ing:100,sur:50"),
  (1,"Excavation|Excavación",4,"1",0,"exc:100,hel:200"),
  (1,"Base slab & rebar|Losa de fondo y acero",4,"2",0,"fie:200,mas:200,cem:120,ace:900,are:7,gra:9"),
  (1,"Pool walls & forms|Paredes y formaleta",6,"3",0,"fie:200,car:200,ace:1400,cem:180,mad:250"),
  (1,"Pool concrete|Concreto de piscina",3,"4",0,"mas:200,hel:400,cem:200,gra:16,vib:100"),
  (1,"Curing|Curado",7,"5",0,"hel:50"),
  (1,"Plumbing & fittings|Plomería y accesorios",4,"6",0,"plo:200,p34:20,s2:10,llp:8,reg:4"),
  (1,"Waterproofing|Impermeabilización",3,"7",0,"mas:100,imp:14"),
  (1,"Tile & coping|Enchape y borde",6,"8",0,"mas:200,cew:60,cer:40,peg:25,gro:20"),
  (1,"Pump room & equipment|Cuarto de bombas y equipo",4,"9",0,"plo:100,ele:100,bmb:2,brk:3,cc:1"),
  (1,"Deck & paving|Deck y pavimento",5,"10",0,"mas:200,hel:200,ado:120,gra:25"),
  (1,"Fill, test & handover|Llenado, prueba y entrega",3,"11",0,"plo:100,ele:50,pm:100")]),
}

def build_template(key):
    cat, back, rows = TEMPLATES[key]
    P = blank_project(); P["name"] = tr(key)
    st = date.today() - timedelta(days=back) if back else date.today()
    st -= timedelta(days=st.weekday()); P["start"] = st.isoformat()
    for y in sorted({st.year, date.today().year, (st + timedelta(days=250)).year}):
        for d, n in hn_holidays(y): P["holidays"].append({"date": d.isoformat(), "name": n, "src": "Built-in (HN)"})
    idu = {}; rmap = {}
    def res(k):
        if k in rmap: return rmap[k]
        e = POOL.get(k)
        if not e: return None
        r = mk_res(P, bi(e[0] + "|" + e[1]), e[2], e[3], e[4], tr(e[5]), e[6])
        P["resources"].append(r); rmap[k] = r; return r
    for i, (lv, name, dur, preds, pct, asg) in enumerate(rows, 1):
        pl = []
        for tok in str(preds).split(","):
            m = re.match(r"\s*(\d+)\s*(FS|SS|FF|SF)?\s*([+-]?\d+(?:\.\d+)?)?", tok)
            if m and int(m.group(1)) in idu:
                pl.append({"uid": idu[int(m.group(1))], "type": m.group(2) or "FS", "lag": float(m.group(3) or 0)})
        t = mk_task(P, bi(name), dur, lv, pl, pct); idu[i] = t["uid"]; P["tasks"].append(t)
        for a in str(asg).split(","):
            if ":" not in a: continue
            k, v = a.split(":"); r = res(k.strip())
            if not r: continue
            u = pnum(v, 100)
            as_ = mk_asg(P, t["uid"], r["uid"], u)
            if r["type"] == "cost": as_["cost"] = 0; as_["units"] = 0
            P["assignments"].append(as_)
    return normalize_project(P)

def seed_demo():
    P = build_template("House construction (demo)")
    P["name"] = bi("House construction — Tegucigalpa|Casa en Tegucigalpa")
    P["manager"] = bi("Site engineer|Ingeniero residente")
    P["description"] = bi(
        "120 m² block house. Demo with progress, baseline and a deliberate mason overallocation.|"
        "Casa de bloque de 120 m². Demo con avance, línea base y una sobreasignación de albañiles.")
    s0 = schedule(P)
    for t in P["tasks"]:
        r = s0["tasks"].get(t["uid"])
        if r and t["pct"] > 0:
            t["actual_start"] = r["es"].isoformat()
            if t["pct"] >= 100: t["actual_finish"] = r["ef"].isoformat()
    set_baseline(P, s0)
    for t in P["tasks"]:
        n = t["name"]
        if "Masonry walls" in n or "Muros de bloque" in n:
            t["duration"] = 12.0
            t["notes"] = bi("Re-estimated after soil report: extra block course.|"
                            "Reestimado tras el estudio de suelos: hilada adicional.")
        if "Plaster" in n or "Repello" in n:
            t["duration"] = 9.0
            t["deadline"] = (date.today() + timedelta(days=45)).isoformat()
    return P

def import_qto(text, sequential=True):
    d = json.loads(text)
    chs = d.get("chapters") or []
    if not chs: raise ValueError(tr("QTO file has no chapters/items."))
    P = blank_project(); P["name"] = str(d.get("nombre") or "QTO project")
    P["description"] = bi("Imported from QTO Honduras. Durations = quantity ÷ crew daily output.|"
                          "Importado de QTO Honduras. Duraciones = cantidad ÷ rendimiento diario.")
    rmap = {}
    def res(rid):
        k = QTO_LOOKUP.get(rid)
        if not k: return None
        if k in rmap: return rmap[k]
        e = POOL[k]
        r = mk_res(P, bi(e[0] + "|" + e[1]), e[2], e[3], e[4], tr(e[5]), e[6])
        P["resources"].append(r); rmap[k] = r; return r
    prev_last = None
    for ch in chs:
        items = ch.get("items") or []
        if not items: continue
        P["tasks"].append(mk_task(P, str(ch.get("nombre") or "Chapter"), 0, 1)); last = None
        for it in items:
            apu = it.get("apu") or {}
            qty = float(pnum(it.get("cantidad"), 1) or 1)
            rend = float(pnum(apu.get("rend"), 0) or 0)
            days = max(1, math.ceil(qty / rend)) if rend > 0 else 1
            preds = []
            if last is not None: preds.append({"uid": last, "type": "FS", "lag": 0})
            elif sequential and prev_last is not None: preds.append({"uid": prev_last, "type": "FS", "lag": 0})
            t = mk_task(P, str(it.get("desc") or "Item"), days, 2, preds)
            t["notes"] = f"{qty:g} {it.get('unidad','u')}" + (f" · rend {rend:g}/d" if rend else "")
            P["tasks"].append(t); last = t["uid"]
            desp = 1 + float(pnum(it.get("desp"), 0) or 0) / 100.0
            for mid, c in (apu.get("mats") or []):
                r = res(mid)
                if r: P["assignments"].append(mk_asg(P, t["uid"], r["uid"], round(float(c) * qty * desp, 3)))
            for rid, n in (apu.get("crew") or []):
                r = res(rid)
                if r: P["assignments"].append(mk_asg(P, t["uid"], r["uid"], float(n) * 100))
            for eid, c in (apu.get("eq") or []):
                r = res(eid)
                if r: P["assignments"].append(mk_asg(P, t["uid"], r["uid"],
                                                    round(float(c) * qty * 100 / max(days, 1), 1)))
            if it.get("override") is not None:
                t["fixed_cost"] = round(float(pnum(it["override"], 0) or 0) * qty, 2)
        prev_last = last or prev_last
    return normalize_project(P), len(chs)

# ------------------------------------------------------------------ calendar + scheduler
class Calendar:
    def __init__(self, days): self.days = days
    def idx_next(self, d): return bisect_left(self.days, d)
    def idx_prev(self, d): return bisect_right(self.days, d) - 1
    def date(self, i): return self.days[min(max(i, 0), len(self.days) - 1)]
    def count(self, a, b): return 0 if b < a else max(0, self.idx_prev(b) - self.idx_next(a) + 1)

def build_calendar(P):
    ww = set(P.get("workweek", [0,1,2,3,4])); hol = {h["date"] for h in P.get("holidays", [])}
    ps = dparse(P["start"]) or date.today(); extra = [ps, date.today()]
    for t in P["tasks"]:
        for k in ("manual_start","deadline","actual_start","actual_finish","level_floor"):
            d = dparse(t.get(k))
            if d: extra.append(d)
        d = dparse((t.get("constraint") or {}).get("date"))
        if d: extra.append(d)
    for v in ((P.get("baseline") or {}).get("tasks") or {}).values():
        for k in ("start","finish"):
            d = dparse(v.get(k))
            if d: extra.append(d)
    a = min(extra); end = max(extra + [a + timedelta(days=365 * 15)]) + timedelta(days=730)
    days = []; d = a - timedelta(days=370)
    while d <= end:
        if d.weekday() in ww and d.isoformat() not in hol: days.append(d)
        d += timedelta(days=1)
    return Calendar(days), ww, hol, ps

def hierarchy(P):
    by = {t["uid"]: t for t in P["tasks"]}; ch = {}; par = {}; st = []
    for t in P["tasks"]:
        while st and by[st[-1]]["level"] >= t["level"]: st.pop()
        p = st[-1] if st else None; par[t["uid"]] = p
        if p is not None: ch.setdefault(p, []).append(t["uid"])
        st.append(t["uid"])
    return by, ch, par

def descendants(P, uid):
    _, ch, _ = hierarchy(P); out = []; st = list(ch.get(uid, []))
    while st:
        u = st.pop(); out.append(u); st.extend(ch.get(u, []))
    return out

def wbs_map(P):
    c = {}; out = {}
    for t in P["tasks"]:
        lv = t["level"]; c[lv] = c.get(lv, 0) + 1
        for k in list(c):
            if k > lv: del c[k]
        out[t["uid"]] = ".".join(str(c.get(i, 1)) for i in range(1, lv + 1))
    return out

def schedule(P):
    tasks = P["tasks"]; by, children, parent = hierarchy(P); summary = set(children)
    cal, ww, hol, pstart = build_calendar(P)
    hpd = float(P["hours_per_day"]); thr = float(SETTINGS.get("critical_slack", 0))
    warns = []; im = {t["uid"]: i + 1 for i, t in enumerate(tasks)}; wbs = wbs_map(P)
    pi = cal.idx_next(pstart); vp = {}; edges = set()
    for u, p in parent.items():
        if p is not None: edges.add((u, p))
    for t in tasks:
        u = t["uid"]; v = []
        if u in summary and t["preds"]: warns.append((u, tr("Links on summary tasks are ignored.")))
        for pr in t["preds"]:
            pu = pr["uid"]
            if pu not in by or pu == u: warns.append((u, tr("Invalid predecessor ignored."))); continue
            if u in summary: continue
            v.append(pr); edges.add((pu, u))
        vp[u] = v
    order = []
    for _ in range(12):
        indeg = {t["uid"]: 0 for t in tasks}; adj = {}
        for a, b in edges: adj.setdefault(a, []).append(b); indeg[b] = indeg.get(b, 0) + 1
        q = deque(u for u in (t["uid"] for t in tasks) if indeg.get(u, 0) == 0); order = []
        while q:
            u = q.popleft(); order.append(u)
            for v in adj.get(u, []):
                indeg[v] -= 1
                if indeg[v] == 0: q.append(v)
        done = set(order); left = [u for u in (t["uid"] for t in tasks) if u not in done]
        if not left: break
        broke = False
        for u in left:
            for pr in list(vp[u]):
                if pr["uid"] in left:
                    warns.append((u, tr("Dependency cycle: link {}→{} removed.").format(im.get(pr['uid'],'?'), im[u])))
                    by[u]["preds"] = [p for p in by[u]["preds"] if p is not pr]
                    vp[u].remove(pr); edges.discard((pr["uid"], u)); broke = True; break
            if broke: break
        if not broke: order.extend(left); break
    res = {}
    for u in order:
        t = by[u]
        if u in summary:
            ch = [res[c] for c in children[u] if c in res]
            if ch:
                es = min(c["es_i"] for c in ch); ef = max(c["ef_i"] for c in ch); span = ef - es + 1; df = float(span)
            else: es = ef = pi; span = 1; df = 1.0
        else:
            df = float(t["duration"]); span = max(1, math.ceil(df)) if df > 0 else 0; es = pi
            back = (span - 1) if span else 0
            for pr in vp[u]:
                r = res.get(pr["uid"])
                if not r: continue
                lag = int(round(pr["lag"])); ty = pr["type"]
                if ty == "FS": c = r["ef_i"] + (1 if r["span"] > 0 else 0) + lag
                elif ty == "SS": c = r["es_i"] + lag
                elif ty == "FF": c = r["ef_i"] + lag - back
                else: c = r["es_i"] + lag - back
                es = max(es, c)
            ct = (t.get("constraint") or {}).get("type", "ASAP"); cd = dparse((t.get("constraint") or {}).get("date"))
            if cd and ct != "ASAP":
                cn = cal.idx_next(cd); cp = cal.idx_prev(cd)
                if ct == "SNET": es = max(es, cn)
                elif ct == "MSO":
                    if es > cn: warns.append((u, tr("Must-Start-On conflicts with dependencies.")))
                    es = cn
                elif ct == "FNET": es = max(es, cp - back)
                elif ct == "MFO":
                    rq = cp - back
                    if es > rq: warns.append((u, tr("Must-Finish-On conflicts with dependencies.")))
                    es = rq
            if t.get("manual"):
                es = cal.idx_next(dparse(t.get("manual_start")) or pstart)
                if vp[u]: warns.append((u, tr("Manually scheduled: predecessors do not move it.")))
            if t["pct"] > 0 and dparse(t.get("actual_start")): es = cal.idx_next(dparse(t["actual_start"]))
            if dparse(t.get("level_floor")) and not t.get("manual"):
                es = max(es, cal.idx_next(dparse(t["level_floor"])))
            ef = es + span - 1 if span else es
            if t["pct"] >= 100 and dparse(t.get("actual_finish")): ef = cal.idx_prev(dparse(t["actual_finish"]))
            if cd and ct == "SNLT" and es > cal.idx_prev(cd): warns.append((u, tr("Start-No-Later-Than violated.")))
            if cd and ct == "FNLT" and ef > cal.idx_prev(cd): warns.append((u, tr("Finish-No-Later-Than violated.")))
            if es < pi: warns.append((u, tr("Scheduled before project start.")))
        res[u] = {"es_i": es, "ef_i": ef, "span": span, "dur_f": df, "summary": u in summary,
                  "manual": bool(t.get("manual"))}
    pend = max((r["ef_i"] for r in res.values()), default=pi)
    succ = {}
    for t in tasks:
        for pr in vp[t["uid"]]: succ.setdefault(pr["uid"], []).append((t["uid"], pr["type"], int(round(pr["lag"]))))
    sd = dparse(P.get("status_date")) or date.today(); si = cal.idx_prev(sd)
    for u in reversed(order):
        t = by[u]; r = res[u]; span = r["span"]; back = (span - 1) if span else 0; lf = pend
        for s, ty, lag in succ.get(u, []):
            sr = res[s]
            if ty == "FS": c = sr["ls_i"] - (1 if span > 0 else 0) - lag
            elif ty == "SS": c = sr["ls_i"] - lag + back
            elif ty == "FF": c = sr["lf_i"] - lag
            else: c = sr["lf_i"] - lag + back
            lf = min(lf, c)
        dl = dparse(t.get("deadline"))
        if dl:
            li = cal.idx_prev(dl)
            if r["ef_i"] > li and not r["summary"]: warns.append((u, tr("Deadline missed ({}).").format(dstr(dl))))
            lf = min(lf, li)
        ct = (t.get("constraint") or {}).get("type", "ASAP"); cd = dparse((t.get("constraint") or {}).get("date"))
        if cd and ct == "FNLT": lf = min(lf, cal.idx_prev(cd))
        if cd and ct == "SNLT": lf = min(lf, cal.idx_prev(cd) + back)
        if ct in ("MSO","MFO") or r["manual"] or (t["pct"] > 0 and t.get("actual_start")): lf = r["ef_i"]
        p = parent.get(u)
        if p is not None and p in res and "lf_i" in res[p]: lf = min(lf, res[p]["lf_i"])
        ls = lf - back; r["ls_i"] = ls; r["lf_i"] = lf; r["float"] = ls - r["es_i"]
        if not r["summary"]:
            ff = r["float"]
            for s, ty, lag in succ.get(u, []):
                sr = res[s]
                if ty == "FS": v = sr["es_i"] - r["ef_i"] - (1 if span > 0 else 0) - lag
                elif ty == "SS": v = sr["es_i"] - r["es_i"] - lag
                elif ty == "FF": v = sr["ef_i"] - r["ef_i"] - lag
                else: v = sr["ef_i"] - r["es_i"] - lag
                ff = min(ff, v)
            r["free_float"] = ff
            if r["float"] < 0: warns.append((u, tr("Negative float: constraint/deadline conflict.")))
        r["crit"] = r["float"] <= thr
    for u in order:
        if u in summary:
            res[u]["crit"] = any(res[c]["crit"] for c in children[u])
            res[u]["float"] = min((res[c]["float"] for c in children[u]), default=0)
    for u, r in res.items():
        for k, i in (("es","es_i"),("ef","ef_i"),("ls","ls_i"),("lf","lf_i")): r[k] = cal.date(r[i])
    byres = {r["uid"]: r for r in P["resources"]}; ab = {}
    for a in P["assignments"]: ab.setdefault(a["task"], []).append(a)
    def own(u):
        t = by[u]; r = res[u]; cost = float(t.get("fixed_cost") or 0); work = 0.0
        for a in ab.get(u, []):
            rr = byres.get(a["res"])
            if not rr: continue
            if rr["type"] == "work":
                un = a["units"] / 100.0
                h = float(a["work"]) if a.get("work") is not None else r["dur_f"] * hpd * un
                work += h; cost += h * rr["std_rate"] + (rr["cost_use"] if h > 0 else 0)
            elif rr["type"] == "material": cost += a["units"] * rr["std_rate"] + rr["cost_use"]
            else: cost += float(a["cost"] if a.get("cost") is not None else rr["cost_use"])
        return cost, work
    for u in order:
        c, w = own(u)
        if u in summary:
            c += sum(res[k]["cost"] for k in children[u]); w += sum(res[k]["work"] for k in children[u])
        res[u]["cost"] = c; res[u]["work"] = w
    for u in order:
        t = by[u]
        if u in summary:
            ch = children[u]; tot = sum(res[k]["span"] for k in ch)
            res[u]["pct"] = (sum(res[k]["span"] * by[k]["pct"] for k in ch) / tot) if tot else \
                            (sum(by[k]["pct"] for k in ch) / len(ch) if ch else 0)
        else: res[u]["pct"] = t["pct"]
    base = (P.get("baseline") or {}).get("tasks") or {}; pv = ev = ac = 0.0; cd = {}
    def addc(i, k, v):
        d = cd.setdefault(i, [0.0, 0.0, 0.0]); d[k] += v
    for t in tasks:
        u = t["uid"]
        if u in summary: continue
        r = res[u]; b = base.get(str(u)); bc = float(b.get("cost", 0)) if b else 0.0
        r["base_cost"] = bc; r["ev"] = bc * t["pct"] / 100.0
        r["ac"] = float(t["actual_cost"]) if t.get("actual_cost") is not None else r["cost"] * t["pct"] / 100.0
        r["pv"] = 0.0
        if b:
            bs, bf = dparse(b.get("start")), dparse(b.get("finish"))
            if bs and bf:
                i0 = cal.idx_next(bs); i1 = max(i0, cal.idx_prev(bf)); n = i1 - i0 + 1; per = bc / n
                r["pv"] = per * max(0, min(i1, si) - i0 + 1)
                for i in range(i0, i1 + 1): addc(i, 0, per)
        if t["pct"] > 0:
            ae = min(r["ef_i"], si)
            if ae >= r["es_i"]:
                n = ae - r["es_i"] + 1
                for i in range(r["es_i"], ae + 1): addc(i, 1, r["ev"] / n); addc(i, 2, r["ac"] / n)
        pv += r["pv"]; ev += r["ev"]; ac += r["ac"]
    leaves = [t["uid"] for t in tasks if t["uid"] not in summary]
    cost = sum(res[u]["cost"] for u in leaves); work = sum(res[u]["work"] for u in leaves)
    bcost = sum(res[u]["base_cost"] for u in leaves); ts = sum(res[u]["span"] for u in leaves)
    pct = (sum(res[u]["span"] * by[u]["pct"] for u in leaves) / ts) if ts else \
          (sum(by[u]["pct"] for u in leaves) / len(leaves) if leaves else 0)
    sv = ev - pv; cv = ev - ac
    spi = ev / pv if pv else None; cpi = ev / ac if ac else None
    eac = bcost / cpi if cpi and cpi > 0 else cost
    over = {}; ot = {}
    for u in leaves:
        r = res[u]
        if r["span"] <= 0: continue
        for a in ab.get(u, []):
            rr = byres.get(a["res"])
            if not rr or rr["type"] != "work": continue
            un = a["units"] / 100.0; od = over.setdefault(a["res"], {})
            for i in range(r["es_i"], r["ef_i"] + 1):
                od[i] = od.get(i, 0.0) + un; ot.setdefault(a["res"], set()).add(u)
    oi = {}
    for ru, od in over.items():
        mx = float(byres[ru]["max_units"]) / 100.0
        dd = [i for i, v in od.items() if v > mx + 1e-9]
        if dd: oi[ru] = {"days": sorted(dd), "peak": max(od[i] for i in dd), "max": mx, "tasks": sorted(ot.get(ru, []))}
    curve = []
    if cd:
        i0 = min(cd); i1 = max(cd); cp = ce = ca = 0.0; step = max(1, (i1 - i0) // 500)
        for i in range(i0, i1 + 1):
            d = cd.get(i, [0, 0, 0]); cp += d[0]; ce += d[1]; ca += d[2]
            if (i - i0) % step == 0 or i == i1: curve.append((i, cp, ce, ca))
    return {"tasks": res, "order": order, "children": children, "parent": parent, "summary": summary,
            "by": by, "byres": byres, "asg_by": ab, "id_map": im, "wbs": wbs, "cal": cal, "ww": ww,
            "hol": hol, "pstart": pstart, "pi": pi, "finish": cal.date(pend), "pend": pend, "status_i": si,
            "status_d": sd, "cost": cost, "work": work, "base_cost": bcost, "pv": pv, "ev": ev, "ac": ac,
            "sv": sv, "cv": cv, "spi": spi, "cpi": cpi, "eac": eac, "pct": pct, "curve": curve,
            "over": over, "over_info": oi, "warns": warns,
            "crit_count": sum(1 for u in leaves if res[u]["crit"]), "valid_preds": vp, "succ_links": succ}

def set_baseline(P, s):
    P["baseline"] = {"set": NOW_ISO(), "tasks": {str(u): {"start": r["es"].isoformat(),
        "finish": r["ef"].isoformat(), "duration": r["dur_f"], "cost": r["cost"]} for u, r in s["tasks"].items()}}

def level_resources(P, within=True):
    moved = {}; unres = []; skip = set()
    for _ in range(400):
        s = schedule(P); conf = None
        for ru, info in s["over_info"].items():
            if ru not in skip: conf = (ru, info["days"][0]); break
        if not conf: break
        ru, day = conf; act = []
        for u in s["order"]:
            if u in s["summary"]: continue
            r = s["tasks"][u]
            if r["span"] > 0 and r["es_i"] <= day <= r["ef_i"] and any(a["res"] == ru for a in s["asg_by"].get(u, [])):
                act.append(u)
        if len(act) < 2: skip.add(ru); continue
        by = s["by"]
        cands = sorted(act, key=lambda u: (1 if (within and s["tasks"][u]["crit"]) else 0,
                                           by[u].get("priority", 500), -s["tasks"][u]["es_i"]))
        victim = next((u for u in cands if not (within and s["tasks"][u]["crit"]) and not by[u].get("manual")), None)
        if victim is None: skip.add(ru); unres.append(ru); continue
        keep = max((u for u in act if u != victim), key=lambda u: (by[u].get("priority", 500), s["tasks"][u]["ef_i"]))
        fi = s["tasks"][keep]["ef_i"] + 1
        cur = by[victim].get("level_floor")
        ci = s["cal"].idx_next(dparse(cur)) if cur else -10**9
        if fi <= max(ci, s["tasks"][victim]["es_i"]): skip.add(ru); unres.append(ru); continue
        by[victim]["level_floor"] = s["cal"].date(fi).isoformat(); moved[victim] = by[victim]["level_floor"]
    return moved, unres

# ------------------------------------------------------------------ XML / CSV
def _pt(days, hpd):
    h = float(days) * hpd
    return f"PT{int(h)}H{int(round((h - int(h)) * 60))}M0S"

def _ppt(s, hpd):
    m = re.match(r"PT(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?", s or "")
    if not m: return 0.0
    return (float(m.group(1) or 0) + float(m.group(2) or 0) / 60 + float(m.group(3) or 0) / 3600) / hpd

def export_xml(P, path):
    s = schedule(P); hpd = P["hours_per_day"]
    root = ET.Element("Project", xmlns="http://schemas.microsoft.com/project")
    def sub(p, t, v=None):
        e = ET.SubElement(p, t)
        if v is not None: e.text = str(v)
        return e
    sub(root,"Name",P["name"]); sub(root,"Title",P["name"]); sub(root,"Manager",P.get("manager",""))
    sub(root,"StartDate",P["start"]+"T08:00:00"); sub(root,"FinishDate",s["finish"].isoformat()+"T17:00:00")
    sub(root,"ScheduleFromStart",1); sub(root,"MinutesPerDay",int(hpd*60))
    sub(root,"MinutesPerWeek",int(hpd*60*len(P["workweek"])))
    c = sub(sub(root,"Calendars"),"Calendar"); sub(c,"UID",1); sub(c,"Name","Standard"); sub(c,"IsBaseCalendar",1)
    wds = sub(c,"WeekDays")
    for i in range(7):
        w = sub(wds,"WeekDay"); sub(w,"DayType",i+1); sub(w,"DayWorking",1 if i in P["workweek"] else 0)
    sub(root,"CalendarUID",1); ts = sub(root,"Tasks")
    ctm = {"ASAP":0,"MSO":2,"MFO":3,"SNET":4,"SNLT":5,"FNET":6,"FNLT":7}; ltm = {"FF":0,"FS":1,"SF":2,"SS":3}
    for i, t in enumerate(P["tasks"], 1):
        r = s["tasks"][t["uid"]]; e = sub(ts,"Task")
        sub(e,"UID",t["uid"]); sub(e,"ID",i); sub(e,"Name",t["name"]); sub(e,"OutlineLevel",t["level"])
        sub(e,"OutlineNumber",s["wbs"][t["uid"]]); sub(e,"Summary",1 if t["uid"] in s["summary"] else 0)
        sub(e,"Milestone",1 if r["span"]==0 else 0); sub(e,"Manual",1 if t.get("manual") else 0)
        sub(e,"Start",r["es"].isoformat()+"T08:00:00"); sub(e,"Finish",r["ef"].isoformat()+"T17:00:00")
        sub(e,"Duration",_pt(r["dur_f"],hpd)); sub(e,"PercentComplete",int(round(t["pct"])))
        sub(e,"Priority",t.get("priority",500)); sub(e,"Critical",1 if r["crit"] else 0)
        sub(e,"TotalSlack",int(r["float"]*hpd*60)); sub(e,"FixedCost",t.get("fixed_cost",0))
        if t.get("notes"): sub(e,"Notes",t["notes"])
        if t.get("deadline"): sub(e,"Deadline",t["deadline"]+"T17:00:00")
        ct = (t.get("constraint") or {}).get("type","ASAP"); sub(e,"ConstraintType",ctm.get(ct,0))
        if ct != "ASAP" and (t.get("constraint") or {}).get("date"):
            sub(e,"ConstraintDate",t["constraint"]["date"]+"T08:00:00")
        if t.get("actual_start"): sub(e,"ActualStart",t["actual_start"]+"T08:00:00")
        if t.get("actual_finish"): sub(e,"ActualFinish",t["actual_finish"]+"T17:00:00")
        for pr in t["preds"]:
            pl = sub(e,"PredecessorLink"); sub(pl,"PredecessorUID",pr["uid"]); sub(pl,"Type",ltm[pr["type"]])
            sub(pl,"LinkLag",int(round(pr["lag"]*hpd*60*10)))
        b = (P.get("baseline") or {}).get("tasks",{}).get(str(t["uid"]))
        if b:
            bl = sub(e,"Baseline"); sub(bl,"Number",0); sub(bl,"Start",b["start"]+"T08:00:00")
            sub(bl,"Finish",b["finish"]+"T17:00:00"); sub(bl,"Duration",_pt(b.get("duration",0),hpd))
            sub(bl,"Cost",b.get("cost",0))
    rs = sub(root,"Resources"); rtm = {"material":0,"work":1,"cost":2}
    for i, r in enumerate(P["resources"], 1):
        e = sub(rs,"Resource"); sub(e,"UID",r["uid"]); sub(e,"ID",i); sub(e,"Name",r["name"])
        sub(e,"Type",rtm.get(r["type"],1)); sub(e,"Group",r.get("group","")); sub(e,"StandardRate",r["std_rate"])
        sub(e,"OvertimeRate",r.get("ovt_rate",0)); sub(e,"CostPerUse",r.get("cost_use",0))
        sub(e,"MaxUnits",r["max_units"]/100.0)
        if r["type"]=="material": sub(e,"MaterialLabel",r.get("label",""))
    as_ = sub(root,"Assignments")
    for a in P["assignments"]:
        e = sub(as_,"Assignment"); sub(e,"UID",a["uid"]); sub(e,"TaskUID",a["task"]); sub(e,"ResourceUID",a["res"])
        sub(e,"Units",a["units"]/100.0 if s["byres"][a["res"]]["type"]=="work" else a["units"])
        if a.get("work") is not None: sub(e,"Work",_pt(a["work"]/hpd,hpd))
        if a.get("cost") is not None: sub(e,"Cost",a["cost"])
    ET.ElementTree(root).write(path, encoding="utf-8", xml_declaration=True)

def import_xml(text):
    root = ET.fromstring(text); ns = root.tag.split("}")[0]+"}" if root.tag.startswith("{") else ""
    def g(e, t, d=""):
        x = e.find(ns+t); return x.text if x is not None and x.text is not None else d
    P = blank_project(); P["name"] = g(root,"Name",g(root,"Title","Imported")); P["manager"] = g(root,"Manager")
    if dparse(g(root,"StartDate")[:10]): P["start"] = g(root,"StartDate")[:10]
    hpd = P["hours_per_day"] = max(1.0, pnum(g(root,"MinutesPerDay"),480)/60.0)
    for c in root.iter(ns+"Calendar"):
        if g(c,"IsBaseCalendar")=="1":
            ww = [int(g(w,"DayType","1"))-1 for w in c.iter(ns+"WeekDay")
                  if g(w,"DayWorking")=="1" and 1 <= int(g(w,"DayType","1")) <= 7]
            if ww: P["workweek"] = sorted(set(ww))
            break
    ctm = {0:"ASAP",2:"MSO",3:"MFO",4:"SNET",5:"SNLT",6:"FNET",7:"FNLT"}; ltm = {0:"FF",1:"FS",2:"SF",3:"SS"}
    for e in root.iter(ns+"Task"):
        uid = int(g(e,"UID","0") or 0)
        if not uid: continue
        t = mk_task(P, g(e,"Name","Task"), _ppt(g(e,"Duration"),hpd), int(g(e,"OutlineLevel","1") or 1),
                    [], pnum(g(e,"PercentComplete"),0))
        t["uid"] = uid; P["seq"] = max(P["seq"],uid); t["manual"] = g(e,"Manual")=="1"
        if t["manual"]: t["manual_start"] = g(e,"Start")[:10] or None
        t["priority"] = int(pnum(g(e,"Priority"),500)); t["fixed_cost"] = pnum(g(e,"FixedCost"),0)
        t["notes"] = g(e,"Notes")
        if dparse(g(e,"Deadline")[:10]): t["deadline"] = g(e,"Deadline")[:10]
        ct = ctm.get(int(g(e,"ConstraintType","0") or 0),"ASAP"); cd = g(e,"ConstraintDate")[:10]
        t["constraint"] = {"type":ct,"date":cd if dparse(cd) else None}
        if dparse(g(e,"ActualStart")[:10]): t["actual_start"] = g(e,"ActualStart")[:10]
        if dparse(g(e,"ActualFinish")[:10]): t["actual_finish"] = g(e,"ActualFinish")[:10]
        for pl in e.findall(ns+"PredecessorLink"):
            pu = int(g(pl,"PredecessorUID","0") or 0)
            if pu: t["preds"].append({"uid":pu,"type":ltm.get(int(g(pl,"Type","1") or 1),"FS"),
                                      "lag":pnum(g(pl,"LinkLag"),0)/(10*60*hpd)})
        P["tasks"].append(t)
    rtm = {0:"material",1:"work",2:"cost"}
    for e in root.iter(ns+"Resource"):
        uid = int(g(e,"UID","0") or 0)
        if not uid or not g(e,"Name"): continue
        r = mk_res(P, g(e,"Name"), rtm.get(int(g(e,"Type","1") or 1),"work"), pnum(g(e,"StandardRate"),0),
                   pnum(g(e,"MaxUnits"),1)*100, g(e,"Group"), g(e,"MaterialLabel"), pnum(g(e,"CostPerUse"),0))
        r["uid"] = uid; r["ovt_rate"] = pnum(g(e,"OvertimeRate"),0)
        P["seq"] = max(P["seq"],uid); P["resources"].append(r)
    for e in root.iter(ns+"Assignment"):
        tu = int(g(e,"TaskUID","0") or 0); ru = int(g(e,"ResourceUID","0") or 0)
        if not tu or ru <= 0: continue
        rt = next((r["type"] for r in P["resources"] if r["uid"]==ru),"work"); un = pnum(g(e,"Units"),1)
        a = mk_asg(P, tu, ru, un*100 if rt=="work" else un)
        if g(e,"Work"): a["work"] = _ppt(g(e,"Work"),hpd)*hpd
        if g(e,"Cost"): a["cost"] = pnum(g(e,"Cost"),0)
        P["assignments"].append(a)
    bl = {}
    for e in root.iter(ns+"Task"):
        uid = int(g(e,"UID","0") or 0)
        for b in e.findall(ns+"Baseline"):
            if g(b,"Number","0")=="0" and dparse(g(b,"Start")[:10]) and dparse(g(b,"Finish")[:10]):
                bl[str(uid)] = {"start":g(b,"Start")[:10],"finish":g(b,"Finish")[:10],
                                "duration":_ppt(g(b,"Duration"),hpd),"cost":pnum(g(b,"Cost"),0)}
    if bl: P["baseline"] = {"set":NOW_ISO(),"tasks":bl}
    return normalize_project(P)

CSV_COLS = ["ID","WBS","Name","Level","Duration","Start","Finish","Predecessors","PercentComplete",
            "Resources","Cost","Float","Critical","Deadline","Notes"]

def export_csv(P, path):
    s = schedule(P)
    with open(path,"w",encoding="utf-8-sig",newline="") as f:
        w = csv.writer(f, delimiter=";"); w.writerow(CSV_COLS)
        for i, t in enumerate(P["tasks"], 1):
            r = s["tasks"][t["uid"]]; nm = []
            for a in s["asg_by"].get(t["uid"], []):
                rr = s["byres"].get(a["res"])
                if not rr: continue
                if rr["type"]=="work" and a["units"]!=100: nm.append(f"{rr['name']} [{a['units']:g}%]")
                elif rr["type"]=="material": nm.append(f"{rr['name']} [{a['units']:g} {rr.get('label','')}]")
                else: nm.append(rr["name"])
            w.writerow([i,s["wbs"][t["uid"]],t["name"],t["level"],dur_str(r["dur_f"]),r["es"].isoformat(),
                        r["ef"].isoformat(),";".join(pred_str(p,s["id_map"]) for p in t["preds"]),
                        f"{t['pct']:g}",";".join(nm),f"{r['cost']:.2f}",r["float"],
                        "yes" if r["crit"] else "no",t.get("deadline") or "",t.get("notes","")])

def import_csv(text):
    lines = [l for l in text.lstrip("\ufeff").splitlines() if l.strip()]
    if not lines: raise ValueError("Empty file")
    dl = ";" if lines[0].count(";") >= lines[0].count(",") else ","
    rows = list(csv.reader(lines, delimiter=dl)); hdr = [h.strip().lower() for h in rows[0]]
    def col(*ns):
        for n in ns:
            for i, h in enumerate(hdr):
                if h == n: return i
        for n in ns:
            for i, h in enumerate(hdr):
                if n in h: return i
        return None
    cn = col("name","task","task name","descripcion","description","concepto")
    cd = col("duration","dur","duracion"); cl = col("level","outline level","nivel")
    cw = col("wbs","outline number","edt"); cp = col("predecessors","pred","predecesoras")
    cc = col("percentcomplete","percent complete","% complete","percent","avance")
    cdz = col("deadline","fecha limite"); cno = col("notes","notas"); cfc = col("fixed cost","costo fijo")
    start = 1 if cn is not None else 0; cn = cn if cn is not None else 0
    P = blank_project(); P["name"] = "Imported CSV"; week = len(P["workweek"]); raw = []
    for r in rows[start:]:
        if not r or not r[cn].strip(): continue
        cell = lambda i: r[i].strip() if i is not None and i < len(r) else ""
        lv = int(pnum(cell(cl),1) or 1); w = cell(cw)
        if w and "." in w: lv = len(w.split("."))
        d = dur_parse(cell(cd), week); d = 1.0 if d is None else d
        t = mk_task(P, cell(cn), d, lv, [], pnum(cell(cc),0) or 0)
        dd = dparse(cell(cdz))
        if dd: t["deadline"] = dd.isoformat()
        t["notes"] = cell(cno); t["fixed_cost"] = pnum(cell(cfc),0) or 0
        raw.append((t, cell(cp))); P["tasks"].append(t)
    idu = {i+1: t["uid"] for i, (t, _) in enumerate(raw)}
    for t, ps in raw:
        for tok in re.split(r"[;,]", ps):
            pr = parse_pred_token(tok, idu)
            if pr: t["preds"].append(pr)
    return normalize_project(P)

# ------------------------------------------------------------------ PDF
_LAT_MAP = str.maketrans({"€":"EUR","—":"-","–":"-","→":"->","≤":"<=","≥":">=","…":"...",
                          "«":'"',"»":'"',"“":'"',"”":'"',"‘":"'","’":"'","•":"-"})
def _lat(s): return str(s).translate(_LAT_MAP).encode("latin-1","replace").decode("latin-1")

class MiniPDF:
    def __init__(self, w=842, h=595):
        self.W, self.H = w, h; self.pages = []; self.cur = None; self.add_page()
    def add_page(self): self.cur = []; self.pages.append(self.cur)
    def page_no(self): return len(self.pages)
    def page_size(self): return self.W, self.H
    def _e(self, s): return _lat(s).replace("\\", r"\\").replace("(", r"\(").replace(")", r"\)")
    def text(self, x, y, s, size=9, bold=False, color=(0,0,0)):
        r,g,b = [c/255 for c in color]
        self.cur.append(f"BT /F{'2' if bold else '1'} {size} Tf {r:.3f} {g:.3f} {b:.3f} rg "
                        f"{x:.2f} {self.H-y-size*0.82:.2f} Td ({self._e(s)}) Tj ET")
    def rect(self, x, y, w, h, fill=None, draw=None, width=0.5):
        o = []
        if fill: o.append("%.3f %.3f %.3f rg" % tuple(c/255 for c in fill))
        if draw: o.append("%.3f %.3f %.3f RG" % tuple(c/255 for c in draw))
        o.append(f"{width} w {x:.2f} {self.H-y-h:.2f} {w:.2f} {h:.2f} re " +
                 ("B" if fill and draw else "f" if fill else "S"))
        self.cur.append(" ".join(o))
    def line(self, x1, y1, x2, y2, color=(0,0,0), width=0.5):
        r,g,b = [c/255 for c in color]
        self.cur.append(f"{r:.3f} {g:.3f} {b:.3f} RG {width} w {x1:.2f} {self.H-y1:.2f} m {x2:.2f} {self.H-y2:.2f} l S")
    def poly(self, pts, fill=None, draw=None):
        o = []
        if fill: o.append("%.3f %.3f %.3f rg" % tuple(c/255 for c in fill))
        if draw: o.append("%.3f %.3f %.3f RG" % tuple(c/255 for c in draw))
        for i,(x,y) in enumerate(pts): o.append(f"{x:.2f} {self.H-y:.2f} " + ("m" if i==0 else "l"))
        o.append("B" if fill and draw else "f" if fill else "s"); self.cur.append(" ".join(o))
    def width(self, s, size=9, bold=False): return len(_lat(s))*size*(0.55 if bold else 0.5)
    def save(self, path):
        objs = []; n = len(self.pages)
        objs.append("<< /Type /Catalog /Pages 2 0 R >>")
        objs.append("<< /Type /Pages /Kids [%s] /Count %d >>" % (" ".join(f"{5+i*2} 0 R" for i in range(n)), n))
        objs.append("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
        objs.append("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>")
        for i, c in enumerate(self.pages):
            st = "\n".join(c).encode("latin-1","replace")
            objs.append(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {self.W} {self.H}] "
                        f"/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents {6+i*2} 0 R >>")
            objs.append(b"<< /Length " + str(len(st)).encode() + b" >>\nstream\n" + st + b"\nendstream")
        out = io.BytesIO(); out.write(b"%PDF-1.4\n"); off = []
        for i, b in enumerate(objs, 1):
            off.append(out.tell())
            if isinstance(b, str): b = b.encode("latin-1","replace")
            out.write(f"{i} 0 obj\n".encode() + b + b"\nendobj\n")
        x = out.tell(); out.write(f"xref\n0 {len(objs)+1}\n0000000000 65535 f \n".encode())
        for o in off: out.write(f"{o:010d} 00000 n \n".encode())
        out.write(f"trailer\n<< /Size {len(objs)+1} /Root 1 0 R >>\nstartxref\n{x}\n%%EOF".encode())
        with open(path,"wb") as f: f.write(out.getvalue())

class FpdfAdapter:
    def __init__(self, paper="A4"):
        from fpdf import FPDF
        self.pdf = FPDF(orientation="L", unit="pt", format=paper)
        self.pdf.set_auto_page_break(False); self.pdf.set_margins(0,0); self.add_page()
    def add_page(self): self.pdf.add_page()
    def page_no(self): return self.pdf.page_no()
    def page_size(self): return self.pdf.w, self.pdf.h
    def text(self, x, y, s, size=9, bold=False, color=(0,0,0)):
        self.pdf.set_font("Helvetica","B" if bold else "",size); self.pdf.set_text_color(*color)
        self.pdf.text(x, y+size*0.82, _lat(s))
    def rect(self, x, y, w, h, fill=None, draw=None, width=0.5):
        self.pdf.set_line_width(width)
        if fill: self.pdf.set_fill_color(*fill)
        if draw: self.pdf.set_draw_color(*draw)
        self.pdf.rect(x,y,w,h,"DF" if fill and draw else "F" if fill else "D")
    def line(self, x1,y1,x2,y2,color=(0,0,0),width=0.5):
        self.pdf.set_draw_color(*color); self.pdf.set_line_width(width); self.pdf.line(x1,y1,x2,y2)
    def poly(self, pts, fill=None, draw=None):
        if fill: self.pdf.set_fill_color(*fill)
        if draw: self.pdf.set_draw_color(*draw)
        self.pdf.polygon(pts,"DF" if fill and draw else "F" if fill else "D")
    def width(self, s, size=9, bold=False):
        self.pdf.set_font("Helvetica","B" if bold else "",size); return self.pdf.get_string_width(_lat(s))
    def save(self, path): self.pdf.output(path)

def make_pdf(paper):
    try: return FpdfAdapter(paper), "fpdf2"
    except Exception: return MiniPDF(*((1191,842) if paper=="A3" else (842,595))), "built-in"

def _tr(pdf, s, mw, size, bold=False):
    s = str(s)
    if pdf.width(s,size,bold) <= mw: return s
    while s and pdf.width(s+"..",size,bold) > mw: s = s[:-1]
    return s+".."

def build_pdf(P, path, o, money):
    s = schedule(P); pdf, eng = make_pdf(o.get("paper","A4"))
    W,H = pdf.page_size(); M = 36; UW = W-2*M; y = M
    def foot():
        pdf.text(W-M-90,H-20,tr("Page {}").format(pdf.page_no()),8,color=(120,120,120))
        pdf.text(M,H-20,f"{APP_NAME} {VERSION} — {P['name']}",8,color=(120,120,120))
    def np():
        foot(); pdf.add_page(); return M
    def ens(h):
        nonlocal y
        if y+h > H-34: y = np()
    pdf.text(M,y,P["name"],16,True); y += 22
    pdf.text(M,y,f"{tr('Manager')}: {P.get('manager') or '—'}   {tr('Start')}: {dstr(s['pstart'])}   "
                 f"{tr('Finish')}: {dstr(s['finish'])}   {tr('Status date…').rstrip('…')}: {dstr(s['status_d'])}   "
                 f"{tr('Currency')}: {P['currency']}   {tr('Generated')}: {NOW_ISO()}",9); y += 14
    pdf.text(M,y,f"{tr('Tasks')}: {len(P['tasks'])}   {tr('Critical')}: {s['crit_count']}   "
                 f"{tr('Complete')}: {s['pct']:.1f}%   {tr('Cost')}: {money(s['cost'])}   "
                 f"{tr('Baseline cost')}: {money(s['base_cost']) if P.get('baseline') else '—'}",9); y += 18
    if o.get("ev") and P.get("baseline"):
        pdf.text(M,y,tr("Earned value"),11,True); y += 14
        f2 = lambda v: f"{v:.2f}" if v is not None else "—"
        pdf.text(M,y,f"PV {money(s['pv'])}   EV {money(s['ev'])}   AC {money(s['ac'])}   SV {money(s['sv'])}   "
                     f"CV {money(s['cv'])}   SPI {f2(s['spi'])}   CPI {f2(s['cpi'])}   EAC {money(s['eac'])}",9); y += 16
    if o.get("table"):
        cols = [("ID",26),("WBS",42),(tr("Task"),236),(tr("Dur"),36),(tr("Start"),60),(tr("Finish"),60),
                ("%",30),(tr("Cost"),76),(tr("Resources"),UW-566)]
        def th():
            nonlocal y
            ens(16); pdf.rect(M,y,UW,13,fill=(230,230,230)); x = M
            for n,w in cols: pdf.text(x+3,y+2.5,n,8,True); x += w
            y += 14
        th()
        for i,t in enumerate(P["tasks"],1):
            if y+12 > H-34: y = np(); th()
            r = s["tasks"][t["uid"]]; sm = t["uid"] in s["summary"]
            nm = ", ".join(s["byres"][a["res"]]["name"] for a in s["asg_by"].get(t["uid"],[]) if a["res"] in s["byres"])
            vals = [str(i),s["wbs"][t["uid"]],"  "*(t["level"]-1)+t["name"],dur_str(r["dur_f"]),
                    dstr(r["es"]),dstr(r["ef"]),f"{r['pct']:.0f}",money(r["cost"]),nm]
            x = M
            for (n,w),v in zip(cols,vals):
                b = sm and n in (tr("Task"),"WBS")
                cl = (180,40,40) if (n==tr("Task") and r["crit"] and not sm) else (0,0,0)
                pdf.text(x+3,y+1.5,_tr(pdf,v,w-6,8,b),8,b,cl); x += w
            pdf.line(M,y+11.5,M+UW,y+11.5,(225,225,225),0.4); y += 12
        y += 8
    if o.get("gantt") and P["tasks"]:
        org = min(s["pstart"], min(r["es"] for r in s["tasks"].values())) - timedelta(days=2)
        end = max(s["finish"], s["status_d"]) + timedelta(days=4); span = (end-org).days+1
        pp = 84 if W < 1000 else 120; rh = 13; hh = 40
        rp = max(5,int((H-M-hh-40)/rh))
        chunks = [(org+timedelta(days=i), min(pp,span-i)) for i in range(0,span,pp)]
        vis = list(P["tasks"])
        for d0,nd in chunks:
            for r0 in range(0,len(vis),rp):
                y = np()
                pdf.text(M,y,tr("Gantt — {} to {}").format(dstr(d0),dstr(d0+timedelta(days=nd-1))),11,True); y += 16
                px = UW/nd; top = y; d = d0.replace(day=1)
                while d <= d0+timedelta(days=nd):
                    nx = (d.replace(day=28)+timedelta(days=4)).replace(day=1)
                    x0 = max(0,(d-d0).days)*px; x1 = min(nd,(nx-d0).days)*px
                    if x1 > x0:
                        pdf.rect(M+x0,top,x1-x0,12,draw=(200,200,200)); pdf.text(M+x0+3,top+1.5,d.strftime("%b %Y"),8,True)
                    d = nx
                for k in range(0,nd,7):
                    pdf.text(M+k*px+1,top+14,(d0+timedelta(days=k)).strftime("%d"),7,color=(110,110,110))
                y = top+hh-12; blk = vis[r0:r0+rp]
                for j,t in enumerate(blk):
                    ry = y+j*rh
                    pdf.line(M,ry+rh-1,M+UW,ry+rh-1,(235,235,235),0.3)
                    pdf.text(M+2,ry+2,_tr(pdf,f"{r0+j+1}. {t['name']}",150,7),7)
                gx = M+160; gw = UW-160; px = gw/nd
                for j,t in enumerate(blk):
                    r = s["tasks"][t["uid"]]; ry = y+j*rh+3
                    b0 = (r["es"]-d0).days*px; b1 = ((r["ef"]-d0).days+1)*px
                    if b1 < 0 or b0 > gw: continue
                    b0 = max(0,b0); b1 = min(gw,b1)
                    if t["uid"] in s["summary"]: pdf.rect(gx+b0,ry+2,max(2,b1-b0),3,fill=(43,43,43))
                    elif r["span"]==0:
                        cx = gx+b0+px/2; cy = ry+4
                        pdf.poly([(cx,cy-4),(cx+4,cy),(cx,cy+4),(cx-4,cy)],fill=(201,59,59) if r["crit"] else (43,43,43))
                    else:
                        pdf.rect(gx+b0,ry,max(2,b1-b0),7,fill=(201,59,59) if r["crit"] else (63,111,181))
                        if r["pct"]>0: pdf.rect(gx+b0,ry+2,max(1,(b1-b0)*r["pct"]/100),3,fill=(29,63,110))
                ti = (s["status_d"]-d0).days
                if 0 <= ti < nd:
                    pdf.line(gx+ti*px+px/2,y-4,gx+ti*px+px/2,y+len(blk)*rh,(30,125,50),0.8)
                y += len(blk)*rh+6
                pdf.text(M,y,tr("Blue: normal   Red: critical   Black band: summary   Diamond: milestone   "
                                "Dark inner bar: progress   Green line: status date"),7,color=(110,110,110))
    if o.get("resources") and P["resources"]:
        y = np(); pdf.text(M,y,tr("Resources"),12,True); y += 18
        cols = [(tr("Name"),200),(tr("Type"),60),(tr("Group"),90),(tr("Std rate"),70),(tr("Max units"),64),
                (tr("Work (h)"),70),(tr("Cost"),90),(tr("Overallocated"),UW-644)]
        pdf.rect(M,y,UW,13,fill=(230,230,230)); x = M
        for n,w in cols: pdf.text(x+3,y+2.5,n,8,True); x += w
        y += 14; rw = {}; rc = {}
        for a in P["assignments"]:
            rr = s["byres"].get(a["res"]); r = s["tasks"].get(a["task"])
            if not rr or not r: continue
            if rr["type"]=="work":
                h = float(a["work"]) if a.get("work") is not None else r["dur_f"]*P["hours_per_day"]*a["units"]/100
                rw[a["res"]] = rw.get(a["res"],0)+h; rc[a["res"]] = rc.get(a["res"],0)+h*rr["std_rate"]
            elif rr["type"]=="material": rc[a["res"]] = rc.get(a["res"],0)+a["units"]*rr["std_rate"]
            else: rc[a["res"]] = rc.get(a["res"],0)+float(a.get("cost") if a.get("cost") is not None else rr["cost_use"])
        for r in P["resources"]:
            if y+12 > H-34: y = np()
            ov = tr("yes").upper() if r["uid"] in s["over_info"] else ""
            vals = [r["name"],tr(r["type"]),r.get("group",""),money(r["std_rate"]),
                    f"{r['max_units']:g}%" if r["type"]=="work" else "—",
                    f"{rw.get(r['uid'],0):.1f}" if r["type"]=="work" else "—",money(rc.get(r["uid"],0)),ov]
            x = M
            for (n,w),v in zip(cols,vals):
                cl = (180,40,40) if n==tr("Overallocated") and v else (0,0,0)
                pdf.text(x+3,y+1.5,_tr(pdf,v,w-6,8),8,False,cl); x += w
            pdf.line(M,y+11.5,M+UW,y+11.5,(225,225,225),0.4); y += 12
    if o.get("warns") and s["warns"]:
        y = np() if y > H-120 else y+10
        pdf.text(M,y,tr("Warnings & diagnostics"),12,True); y += 16
        for u,m in s["warns"][:120]:
            if y+11 > H-34: y = np()
            pdf.text(M,y,_tr(pdf,f"[{s['id_map'].get(u,'?')}] {s['by'].get(u,{}).get('name','?')}: {m}",UW,8),8)
            y += 11
    foot(); pdf.save(path); return eng

# ------------------------------------------------------------------ network
def http_get(url, timeout=10, max_bytes=2_000_000, data=None, ctype=None):
    h = {"User-Agent":UA,"Accept":"application/json, text/html, */*","Accept-Encoding":"gzip"}
    if ctype: h["Content-Type"] = ctype
    with urllib.request.urlopen(urllib.request.Request(url, headers=h, data=data), timeout=timeout, context=SSL_CTX) as r:
        raw = r.read(max_bytes)
        if "gzip" in (r.headers.get("Content-Encoding") or "").lower():
            try: raw = gzip.decompress(raw)
            except Exception:
                try: raw = zlib.decompressobj(16+zlib.MAX_WBITS).decompress(raw)
                except Exception: pass
        return raw.decode("utf-8", errors="replace"), r.getcode()

def cache_get(k, ttl):
    d = load_json(os.path.join(DATA_DIR,"cache",k+".json"), None)
    return d.get("data") if d and time.time()-d.get("ts",0) < ttl else None

def cache_set(k, d): save_json(os.path.join(DATA_DIR,"cache",k+".json"), {"ts":time.time(),"data":d})

def sniff_project(text):
    t = text.lstrip("\ufeff \t\r\n")
    if t.startswith("{"):
        P = json.loads(t)
        if "tasks" in P: return normalize_project(P)
        if "chapters" in P: return import_qto(t)[0]
        raise ValueError("JSON is not a project file")
    if t.startswith("<"): return import_xml(t)
    return import_csv(t)

# ------------------------------------------------------------------ widget helpers
def L(f, t, r, c, cs=1, **kw):
    w = ttk.Label(f, text=tr(t)); w.grid(row=r, column=c, columnspan=cs, sticky="w", **kw); return w

def E(f, r, c, width=12, val="", cs=1):
    w = ttk.Entry(f, width=width); w.grid(row=r, column=c, columnspan=cs, sticky="w"); w.insert(0,str(val)); return w

def B(f, t, cmd, side="left", width=None, **kw):
    w = ttk.Button(f, text=tr(t), command=cmd)
    if width is not None: w.configure(width=width)
    w.pack(side=side, **kw); return w

def CB(f, vals, r, c, width=10, val=""):
    w = ttk.Combobox(f, state="readonly", width=width, values=vals); w.grid(row=r,column=c,sticky="w")
    if val: w.set(val)
    return w

def info(t, m, parent=None): messagebox.showinfo(tr(t), tr(m), parent=parent)
def err(t, m, parent=None): messagebox.showerror(tr(t), tr(m), parent=parent)
def ask(t, m, parent=None): return messagebox.askyesno(tr(t), tr(m), parent=parent)

# ------------------------------------------------------------------ dialogs
class TaskDialog(tk.Toplevel):
    def __init__(self, app, t):
        super().__init__(app.root); self.app = app; self.task = t; self.result = None
        self.title(tr("Task")+" — "+t["name"]); self.transient(app.root); self.grab_set(); self.geometry("700x540")
        nb = ttk.Notebook(self); nb.pack(fill="both", expand=True, padx=8, pady=8)
        g = ttk.Frame(nb, padding=10); nb.add(g, text=tr("General"))
        L(g,"Name",0,0); self.name = E(g,0,1,52,t["name"],cs=3)
        L(g,"Duration",1,0); self.dur = E(g,1,1,10,dur_str(t["duration"]))
        self.ms = tk.BooleanVar(value=t["duration"]<=0)
        ttk.Checkbutton(g,text=tr("Milestone"),variable=self.ms,
            command=lambda: self.dur.configure(state="disabled" if self.ms.get() else "normal")).grid(row=1,column=2,sticky="w")
        if self.ms.get(): self.dur.configure(state="disabled")
        L(g,"% complete",2,0); self.pct = E(g,2,1,10,f"{t['pct']:g}")
        L(g,"Priority",2,2); self.prio = E(g,2,3,8,t.get("priority",500))
        self.manual = tk.BooleanVar(value=bool(t.get("manual")))
        ttk.Checkbutton(g,text=tr("Manually scheduled"),variable=self.manual).grid(row=3,column=0,columnspan=2,sticky="w")
        L(g,"Manual start",4,0); self.mstart = E(g,4,1,14,t.get("manual_start") or "")
        L(g,"Deadline",5,0); self.deadline = E(g,5,1,14,t.get("deadline") or "")
        L(g,"Fixed cost",5,2); self.fc = E(g,5,3,10,f"{t.get('fixed_cost',0):g}")
        L(g,"Dates: YYYY-MM-DD or DD/MM/YYYY. Durations: 4d, 2w, 0.5",6,0,cs=4,pady=(8,0))
        p = ttk.Frame(nb, padding=8); nb.add(p, text=tr("Predecessors"))
        self.preds = [dict(x) for x in t["preds"]]
        self.ptree = ttk.Treeview(p, columns=("id","name","type","lag"), show="headings", height=7)
        for c,w,lb in (("id",40,"ID"),("name",320,"Name"),("type",60,"Type"),("lag",70,"Lag")):
            self.ptree.heading(c,text=tr(lb)); self.ptree.column(c,width=w)
        self.ptree.pack(fill="both",expand=True)
        pf = ttk.Frame(p); pf.pack(fill="x",pady=4)
        ttk.Label(pf,text=tr("Task")).pack(side="left")
        ex = {t["uid"], *descendants(app.P, t["uid"])}
        self.pool = [(x["uid"], f"{app.sched['id_map'][x['uid']]} — {x['name']}")
                     for x in app.P["tasks"] if x["uid"] not in ex]
        self.pcb = ttk.Combobox(pf,state="readonly",width=34,values=[x[1] for x in self.pool]); self.pcb.pack(side="left",padx=4)
        if self.pool: self.pcb.current(0)
        self.ptype = ttk.Combobox(pf,state="readonly",width=5,values=list(LINK_TYPES)); self.ptype.pack(side="left")
        self.ptype.set(app.S.get("default_link","FS"))
        self.plag = ttk.Entry(pf,width=6); self.plag.pack(side="left",padx=4); self.plag.insert(0,"0")
        B(pf,"Add",self.add_pred); B(pf,"Remove",self.del_pred,padx=4)
        self.fill_preds()
        r = ttk.Frame(nb, padding=8); nb.add(r, text=tr("Resources"))
        self.asgs = [dict(a) for a in app.P["assignments"] if a["task"]==t["uid"]]
        self.atree = ttk.Treeview(r,columns=("res","units","work","cost"),show="headings",height=7)
        for c,w,lb in (("res",270,"Resource"),("units",110,"Units / Qty"),("work",90,"Work h"),("cost",100,"Cost")):
            self.atree.heading(c,text=tr(lb)); self.atree.column(c,width=w)
        self.atree.pack(fill="both",expand=True)
        rf = ttk.Frame(r); rf.pack(fill="x",pady=4)
        self.rpool = app.P["resources"]
        self.rcb = ttk.Combobox(rf,state="readonly",width=30,values=[f"{x['name']} ({tr(x['type'])})" for x in self.rpool])
        self.rcb.pack(side="left")
        if self.rpool: self.rcb.current(0)
        self.runits = ttk.Entry(rf,width=8); self.runits.pack(side="left",padx=4); self.runits.insert(0,"100")
        ttk.Label(rf,text=tr("% / qty / cost")).pack(side="left")
        B(rf,"Assign",self.add_asg,padx=4); B(rf,"Remove",self.del_asg)
        ttk.Label(r,text=tr("Work: units %. Material: total quantity. Cost: amount.")).pack(anchor="w")
        self.fill_asgs()
        a = ttk.Frame(nb, padding=10); nb.add(a, text=tr("Advanced"))
        L(a,"Constraint",0,0); self.ct = CB(a,list(CONSTRAINTS),0,1,8,(t.get("constraint") or {}).get("type","ASAP"))
        L(a,"Constraint date",0,2); self.cd = E(a,0,3,14,(t.get("constraint") or {}).get("date") or "")
        L(a,"Actual start",1,0); self.ast = E(a,1,1,14,t.get("actual_start") or "")
        L(a,"Actual finish",1,2); self.af = E(a,1,3,14,t.get("actual_finish") or "")
        L(a,"Actual cost (blank = auto)",2,0,cs=2); self.ac = E(a,2,2,12,
            f"{t['actual_cost']:g}" if t.get("actual_cost") is not None else "")
        L(a,"Leveling delay until: {}",3,0,cs=3).config(
            text=tr("Leveling delay until: {}").format(dstr(t.get("level_floor")) or "—"))
        a2 = ttk.Frame(a); a2.grid(row=3,column=3,sticky="w")
        ttk.Button(a2,text=tr("Clear leveling delay"),command=self.clear_floor).pack()
        n = ttk.Frame(nb, padding=8); nb.add(n, text=tr("Notes"))
        self.notes = tk.Text(n,wrap="word",height=12); self.notes.pack(fill="both",expand=True)
        self.notes.insert("1.0", t.get("notes",""))
        bf = ttk.Frame(self); bf.pack(fill="x",padx=8,pady=(0,8))
        B(bf,"OK",self.ok,side="right"); B(bf,"Cancel",self.destroy,side="right",padx=6)
        self.bind("<Escape>", lambda e: self.destroy()); self.name.focus_set()
    def clear_floor(self):
        self.task["level_floor"] = None; self.app.push_undo(); self.app.changed()
    def fill_preds(self):
        self.ptree.delete(*self.ptree.get_children()); im = self.app.sched["id_map"]
        for i,pr in enumerate(self.preds):
            self.ptree.insert("","end",iid=str(i),values=(im.get(pr["uid"],"?"),
                self.app.sched["by"].get(pr["uid"],{}).get("name","?"),pr["type"],lag_str(pr["lag"]) or "0"))
    def add_pred(self):
        i = self.pcb.current()
        if i < 0: return
        u = self.pool[i][0]
        if any(p["uid"]==u for p in self.preds): return
        self.preds.append({"uid":u,"type":self.ptype.get(),"lag":pnum(self.plag.get(),0)}); self.fill_preds()
    def del_pred(self):
        s = self.ptree.selection()
        if s: self.preds.pop(int(s[0])); self.fill_preds()
    def fill_asgs(self):
        self.atree.delete(*self.atree.get_children()); br = {r["uid"]:r for r in self.app.P["resources"]}
        for i,a in enumerate(self.asgs):
            rr = br.get(a["res"])
            if not rr: continue
            u = f"{a['units']:g}%" if rr["type"]=="work" else (f"{a['units']:g} {rr.get('label','')}"
                if rr["type"]=="material" else self.app.money(a["units"]))
            self.atree.insert("","end",iid=str(i),values=(rr["name"],u,
                f"{a['work']:g}" if a.get("work") is not None else "auto",
                self.app.money(a["cost"]) if a.get("cost") is not None else "auto"))
    def add_asg(self):
        i = self.rcb.current()
        if i < 0: return
        rr = self.rpool[i]; un = pnum(self.runits.get(),100)
        a = mk_asg(self.app.P, self.task["uid"], rr["uid"], un)
        if rr["type"]=="cost": a["cost"] = un; a["units"] = 0
        self.asgs.append(a); self.fill_asgs()
    def del_asg(self):
        s = self.atree.selection()
        if s: self.asgs.pop(int(s[0])); self.fill_asgs()
    def ok(self):
        nm = self.name.get().strip()
        if not nm: err("Invalid","Name is required.",self); return
        wk = len(self.app.P["workweek"]); d = 0.0 if self.ms.get() else dur_parse(self.dur.get(), wk)
        if d is None or d < 0: err("Invalid","Duration invalid.",self); return
        pc = pnum(self.pct.get(),0)
        if pc is None or not 0 <= pc <= 100: err("Invalid","% must be 0–100.",self); return
        for lb,w in (("Manual start",self.mstart),("Deadline",self.deadline),("Constraint date",self.cd),
                     ("Actual start",self.ast),("Actual finish",self.af)):
            v = w.get().strip()
            if v and not dparse(v): err("Invalid", tr("{}: cannot parse date.").format(tr(lb)), self); return
        ct = self.ct.get(); cd = self.cd.get().strip()
        if ct != "ASAP" and not cd: err("Invalid","Constraint needs a date.",self); return
        t = self.task
        t.update(name=nm, duration=d, pct=pc, priority=int(pnum(self.prio.get(),500)),
                 manual=bool(self.manual.get()), fixed_cost=pnum(self.fc.get(),0),
                 manual_start=dparse(self.mstart.get()).isoformat() if self.mstart.get().strip() else None,
                 deadline=dparse(self.deadline.get()).isoformat() if self.deadline.get().strip() else None,
                 constraint={"type":ct,"date":dparse(cd).isoformat() if cd else None},
                 actual_start=dparse(self.ast.get()).isoformat() if self.ast.get().strip() else None,
                 actual_finish=dparse(self.af.get()).isoformat() if self.af.get().strip() else None,
                 actual_cost=pnum(self.ac.get(),None) if self.ac.get().strip() else None,
                 notes=self.notes.get("1.0","end").rstrip(), preds=self.preds)
        self.app.P["assignments"] = [a for a in self.app.P["assignments"] if a["task"]!=t["uid"]] + self.asgs
        self.result = True; self.destroy()

class ResourceDialog(tk.Toplevel):
    def __init__(self, app, res=None):
        super().__init__(app.root); self.app = app; self.res = res; self.result = None
        self.title(tr("Resource")); self.transient(app.root); self.grab_set(); self.resizable(False,False)
        f = ttk.Frame(self,padding=12); f.pack(fill="both",expand=True); self.w = {}
        for i,(k,lb) in enumerate((("name","Name"),("group","Group"),("std_rate","Standard rate (per h / per unit)"),
                                   ("ovt_rate","Overtime rate"),("cost_use","Cost per use"),
                                   ("max_units","Max units %"),("label","Material label (m³, kg, u…)"))):
            L(f,lb,i,0,pady=2); self.w[k] = E(f,i,1,22,res.get(k,"") if res else "")
        L(f,"Type",7,0); self.type = CB(f,[tr("work"),tr("material"),tr("cost")],7,1,12)
        self.type.set(tr(res["type"]) if res else tr("work"))
        bf = ttk.Frame(f); bf.grid(row=8,column=0,columnspan=2,pady=(10,0),sticky="e")
        B(bf,"OK",self.ok); B(bf,"Cancel",self.destroy,padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
    def ok(self):
        nm = self.w["name"].get().strip()
        if not nm: err("Invalid","Name required.",self); return
        r = self.res or mk_res(self.app.P, nm)
        ty = self.type.get()
        ty = next((k for k in ("work","material","cost") if tr(k)==ty), "work")
        r.update(name=nm, type=ty, group=self.w["group"].get().strip(),
                 std_rate=pnum(self.w["std_rate"].get(),0), ovt_rate=pnum(self.w["ovt_rate"].get(),0),
                 cost_use=pnum(self.w["cost_use"].get(),0), max_units=pnum(self.w["max_units"].get(),100),
                 label=self.w["label"].get().strip())
        self.result = r; self.destroy()

class ProjectInfoDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root); self.app = app; self.result = None
        self.title(tr("Project information…").rstrip("…")); self.transient(app.root); self.grab_set()
        self.resizable(False,False); f = ttk.Frame(self,padding=12); f.pack(fill="both",expand=True)
        P = app.P; self.w = {}
        for i,(k,lb) in enumerate((("name","Project name"),("manager","Manager"),("start","Start date"),
                                   ("status_date","Status date…"),("hours_per_day","Hours per day"))):
            L(f,lb,i,0,pady=2); self.w[k] = E(f,i,1,30,P.get(k,""))
        L(f,"Currency",5,0); self.cur = CB(f,["HNL","USD","EUR"],5,1,8,P.get("currency","HNL"))
        L(f,"Description",6,0); self.desc = tk.Text(f,width=34,height=4); self.desc.grid(row=6,column=1,pady=2)
        self.desc.insert("1.0", P.get("description",""))
        bf = ttk.Frame(f); bf.grid(row=7,column=0,columnspan=2,pady=(10,0),sticky="e")
        B(bf,"OK",self.ok); B(bf,"Cancel",self.destroy,padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
    def ok(self):
        sd = dparse(self.w["start"].get()); st = dparse(self.w["status_date"].get()); h = pnum(self.w["hours_per_day"].get(),8)
        if not sd or not st or not 1 <= h <= 24: err("Invalid","Check dates and hours/day (1–24).",self); return
        self.result = {"name":self.w["name"].get().strip() or "Untitled","manager":self.w["manager"].get().strip(),
                       "start":sd.isoformat(),"status_date":st.isoformat(),"hours_per_day":h,
                       "currency":self.cur.get(),"description":self.desc.get("1.0","end").rstrip()}
        self.destroy()

class ProgressDialog(tk.Toplevel):
    def __init__(self, app, tasks):
        super().__init__(app.root); self.app = app; self.result = None
        self.title(tr("Update progress — {} task(s)").format(len(tasks)))
        self.transient(app.root); self.grab_set(); self.resizable(False,False)
        f = ttk.Frame(self,padding=12); f.pack(fill="both",expand=True)
        L(f,"% complete",0,0)
        self.scale = ttk.Scale(f,from_=0,to=100,orient="horizontal",length=220,
                               command=lambda v: self.lbl.config(text=f"{float(v):.0f}%"))
        self.scale.grid(row=0,column=1,columnspan=4,sticky="we"); self.scale.set(tasks[0]["pct"])
        self.lbl = ttk.Label(f,text=f"{tasks[0]['pct']:.0f}%"); self.lbl.grid(row=0,column=5,padx=6)
        b0 = ttk.Frame(f); b0.grid(row=1,column=0,columnspan=6,sticky="w",pady=4)
        for v in (0,25,50,75,100):
            ttk.Button(b0,text=f"{v}%",width=5,command=lambda x=v:(self.scale.set(x),
                       self.lbl.config(text=f"{x}%"))).pack(side="left",padx=2)
        L(f,"Actual start (blank = scheduled)",2,0,cs=3); self.ast = E(f,2,3,14)
        L(f,"Actual finish (at 100%)",3,0,cs=3); self.af = E(f,3,3,14)
        bf = ttk.Frame(f); bf.grid(row=4,column=0,columnspan=6,pady=(10,0),sticky="e")
        B(bf,"Apply",self.ok); B(bf,"Cancel",self.destroy,padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
    def ok(self):
        a = self.ast.get().strip(); f = self.af.get().strip()
        if a and not dparse(a): err("Invalid","Actual start date.",self); return
        if f and not dparse(f): err("Invalid","Actual finish date.",self); return
        self.result = {"pct":round(float(self.scale.get())),"ast":dparse(a).isoformat() if a else None,
                       "af":dparse(f).isoformat() if f else None}
        self.destroy()

class PDFDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root); self.result = None
        self.title(tr("Export PDF")); self.transient(app.root); self.grab_set(); self.resizable(False,False)
        f = ttk.Frame(self,padding=12); f.pack(fill="both",expand=True); o = app.S.get("pdf",{}); self.v = {}
        for i,(k,lb) in enumerate((("table","Task table"),("gantt","Gantt chart pages"),("resources","Resource table"),
                                   ("ev","Earned value & summary"),("warns","Warnings & diagnostics"))):
            v = tk.BooleanVar(value=bool(o.get(k,True)))
            ttk.Checkbutton(f,text=tr(lb),variable=v).grid(row=i,column=0,columnspan=2,sticky="w"); self.v[k] = v
        L(f,"Paper",5,0,pady=4); self.paper = CB(f,["A4","A3"],5,1,6,o.get("paper","A4"))
        try:
            import fpdf  # noqa
            e = tr("Engine: fpdf2")
        except Exception: e = tr("Engine: built-in writer (pip install fpdf2 for typographic metrics)")
        ttk.Label(f,text=e).grid(row=6,column=0,columnspan=2,sticky="w",pady=(6,0))
        bf = ttk.Frame(f); bf.grid(row=7,column=0,columnspan=2,pady=(10,0),sticky="e")
        B(bf,"Export…",self.ok); B(bf,"Cancel",self.destroy,padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
    def ok(self):
        self.result = {k: bool(v.get()) for k,v in self.v.items()}; self.result["paper"] = self.paper.get(); self.destroy()

class QTOSeqDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root); self.result = None
        self.title(tr("Chapter sequencing")); self.transient(app.root); self.grab_set(); self.resizable(False,False)
        f = ttk.Frame(self,padding=12); f.pack(fill="both",expand=True)
        self.v = tk.StringVar(value="seq")
        ttk.Radiobutton(f,text=tr("Sequential (each chapter after the previous)"),variable=self.v,value="seq").pack(anchor="w")
        ttk.Radiobutton(f,text=tr("Parallel (all chapters start together)"),variable=self.v,value="par").pack(anchor="w")
        bf = ttk.Frame(f); bf.pack(fill="x",pady=(10,0))
        B(bf,"OK",self.ok); B(bf,"Cancel",self.destroy,padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
    def ok(self): self.result = self.v.get(); self.destroy()

# ------------------------------------------------------------------ Gantt view
ROW_H = 24
ALL_COLS = ("id","ind","wbs","dur","start","finish","pred","pct","res","cost","work","float","ffloat",
            "constraint","deadline","act_start","act_finish","base_start","base_finish","base_cost",
            "var_finish","var_cost")
COL_META = {"id":("ID",36,"e"),"ind":("",34,"center"),"wbs":("WBS",56,"w"),"dur":("Dur",52,"e"),
 "start":("Start",82,"center"),"finish":("Finish",82,"center"),"pred":("Pred",84,"w"),"pct":("%",44,"e"),
 "res":("Resources",150,"w"),"cost":("Cost",92,"e"),"work":("Work h",64,"e"),"float":("Float",48,"e"),
 "ffloat":("FF",42,"e"),"constraint":("Constraint",92,"w"),"deadline":("Deadline",82,"center"),
 "act_start":("Act. start",82,"center"),"act_finish":("Act. finish",82,"center"),
 "base_start":("Base start",82,"center"),"base_finish":("Base finish",82,"center"),
 "base_cost":("Base cost",92,"e"),"var_finish":("Fin var d",62,"e"),"var_cost":("Cost var",92,"e")}
VIEWS = {"Entry":["id","ind","dur","start","finish","pred","pct","res","cost"],
 "Schedule":["id","ind","wbs","dur","start","finish","pred","float","ffloat","constraint","deadline"],
 "Cost":["id","ind","cost","work","base_cost","var_cost","res"],
 "Tracking":["id","ind","pct","act_start","act_finish","base_start","base_finish","var_finish","dur"]}
ZOOMS = [("Days",34),("Weeks",14),("Months",6),("Quarter",3)]

class GanttView(ttk.Frame):
    def __init__(self, app, master):
        super().__init__(master); self.app = app; self.collapsed = set(); self.day_w = 14
        self.drag = None; self._sel = None; self._anchor = None; self._origin = None; self._width = 1
        self._init_done = False; self._rows = {}; self._tdrag = None
        paned = tk.PanedWindow(self, orient="horizontal", sashwidth=6)
        vb = ttk.Scrollbar(self, orient="vertical"); vb.pack(side="right", fill="y")
        paned.pack(side="left", fill="both", expand=True)
        left = ttk.Frame(paned)
        self.tree = ttk.Treeview(left, columns=ALL_COLS, show="tree headings", selectmode="extended")
        self.tree.heading("#0", text=tr("Task name"), command=lambda: self.app.sort_by("name"))
        self.tree.column("#0", width=280, anchor="w")
        for c in ALL_COLS:
            t,w,a = COL_META[c]; self.tree.heading(c, text=tr(t)); self.tree.column(c, width=w, anchor=a, stretch=(c=="res"))
        self.tree.pack(fill="both", expand=True)
        self.tree.tag_configure("summary", font=app.bold_font); self.tree.tag_configure("over", foreground="#b02020")
        paned.add(left, minsize=360)
        right = ttk.Frame(paned)
        self.header = tk.Canvas(right, height=42, bg="white", highlightthickness=0); self.header.pack(fill="x")
        self.canvas = tk.Canvas(right, bg="white", highlightthickness=0); self.canvas.pack(fill="both", expand=True)
        self.hbar = ttk.Scrollbar(right, orient="horizontal", command=self._xs); self.hbar.pack(fill="x")
        paned.add(right, minsize=380)
        self.vbar = vb; vb.configure(command=self._ys)
        self.tree.configure(yscrollcommand=self._ty)
        self.canvas.configure(yscrollcommand=self._cy, xscrollcommand=self._cx, yscrollincrement=ROW_H, xscrollincrement=1)
        for w in (self.tree, self.canvas, self.header):
            w.bind("<MouseWheel>", self._wheel); w.bind("<Shift-MouseWheel>", self._hwheel)
            w.bind("<Button-4>", lambda e: self._wheel(e,120) or "break")
            w.bind("<Button-5>", lambda e: self._wheel(e,-120) or "break")
        self.canvas.bind("<Control-MouseWheel>", self._cwheel)
        self.tree.bind("<<TreeviewSelect>>", self._tsel)
        self.tree.bind("<<TreeviewOpen>>", lambda e: self._toggle(True))
        self.tree.bind("<<TreeviewClose>>", lambda e: self._toggle(False))
        self.tree.bind("<Double-1>", lambda e: self.app.task_info())
        self.tree.bind("<Return>", lambda e: self.app.task_info())
        self.tree.bind("<ButtonPress-1>", self._tpress, add="+")
        self.tree.bind("<B1-Motion>", self._tmotion)
        self.tree.bind("<ButtonRelease-1>", self._trelease, add="+")
        self.canvas.bind("<ButtonPress-1>", self._press); self.canvas.bind("<B1-Motion>", self._motion)
        self.canvas.bind("<ButtonRelease-1>", self._release); self.canvas.bind("<Motion>", self._hover)
        self.canvas.bind("<Double-Button-1>", lambda e: self.app.task_info())
        self.canvas.bind("<Button-3>", self._ctx)
        self.set_view(app.S.get("view","Entry"))
    def _ys(self,*a): self.tree.yview(*a); self.canvas.yview(*a)
    def _ty(self,a,b): self.vbar.set(a,b); self.canvas.yview_moveto(a)
    def _cy(self,a,b): self.vbar.set(a,b); self.tree.yview_moveto(a)
    def _xs(self,*a): self.canvas.xview(*a); self.header.xview(*a)
    def _cx(self,a,b): self.hbar.set(a,b); self.header.xview_moveto(a)
    def _wheel(self,e,delta=None):
        d = delta if delta is not None else e.delta; st = -2 if d > 0 else 2
        self.tree.yview_scroll(st,"units"); self.canvas.yview_scroll(st,"units"); return "break"
    def _hwheel(self,e):
        st = -24 if e.delta > 0 else 24
        self.canvas.xview_scroll(st,"units"); self.header.xview_scroll(st,"units"); return "break"
    def _cwheel(self,e): self.set_zoom(self.day_w*(1.25 if e.delta>0 else 0.8), e.x); return "break"
    def set_zoom(self, w, ax=None):
        w = max(2.5, min(60,w))
        if self._origin:
            ax = ax if ax is not None else self.canvas.winfo_width()//2
            d = self._origin + timedelta(days=self.canvas.canvasx(ax)/self.day_w)
            self.day_w = w; self.draw(); self._mx((d-self._origin).days*self.day_w - ax)
        else: self.day_w = w; self.draw()
    def _mx(self,px):
        t = max(1,self._width); self.canvas.xview_moveto(max(0,px)/t); self.header.xview_moveto(max(0,px)/t)
    def scroll_to(self,d,frac=0.3):
        if self._origin: self._mx((d-self._origin).days*self.day_w - self.canvas.winfo_width()*frac)
    def set_view(self,n): self.tree.configure(displaycolumns=VIEWS.get(n,VIEWS["Entry"]))
    def _filtering(self): return self.app.filter_var.get()!="All tasks" or bool(self.app.search_var.get().strip())
    def visible(self):
        s = self.app.sched; f = self.app.filter_var.get(); q = self.app.search_var.get().strip().lower()
        filt = self._filtering(); out = []; hide = None
        for t in self.app.P["tasks"]:
            u = t["uid"]; r = s["tasks"][u]
            if not filt:
                if hide is not None:
                    if t["level"] > hide: continue
                    hide = None
                if u in self.collapsed and u in s["summary"]: hide = t["level"]
            if filt and not self.app.task_passes(t,r,f,q): continue
            out.append(t)
        return out
    def _toggle(self, opened):
        i = self.tree.focus()
        if not i: return
        u = int(i)
        self.collapsed.discard(u) if opened else self.collapsed.add(u)
        self.draw()
    def refresh(self):
        s = self.app.sched; app = self.app
        if self.canvas.winfo_width() > 10 and self._origin:
            self._anchor = self._origin + timedelta(days=self.canvas.canvasx(0)/self.day_w)
        sel = [int(i) for i in self.tree.selection()]
        self.tree.delete(*self.tree.get_children())
        vis = self.visible(); filt = self._filtering()
        base = (app.P.get("baseline") or {}).get("tasks",{}); ov = set()
        for i in s["over_info"].values(): ov.update(i["tasks"])
        stack = {}
        for t in vis:
            u = t["uid"]; r = s["tasks"][u]
            nm = ", ".join(s["byres"][a["res"]]["name"] for a in s["asg_by"].get(u,[]) if a["res"] in s["byres"])
            ind = ("!" if r["crit"] and u not in s["summary"] else "") + ("M" if t.get("manual") else "") + \
                  ("C" if (t.get("constraint") or {}).get("type","ASAP")!="ASAP" else "") + \
                  ("D" if t.get("deadline") else "") + ("N" if t.get("notes") else "")
            b = base.get(str(u))
            vf = (r["ef"]-dparse(b["finish"])).days if b and dparse(b.get("finish")) else ""
            vc = r["cost"]-float(b.get("cost",0)) if b else None
            v = {"id":s["id_map"][u],"ind":ind,"wbs":s["wbs"][u],"dur":dur_str(r["dur_f"]),
                 "start":dstr(r["es"]),"finish":dstr(r["ef"]),
                 "pred":",".join(pred_str(p,s["id_map"]) for p in t["preds"]),"pct":f"{r['pct']:.0f}%","res":nm,
                 "cost":app.money(r["cost"]),"work":f"{r['work']:.1f}","float":r["float"],
                 "ffloat":r.get("free_float",""),"constraint":(t.get("constraint") or {}).get("type","ASAP"),
                 "deadline":dstr(t.get("deadline")),"act_start":dstr(t.get("actual_start")),
                 "act_finish":dstr(t.get("actual_finish")),"base_start":dstr(b.get("start")) if b else "",
                 "base_finish":dstr(b.get("finish")) if b else "","base_cost":app.money(b.get("cost",0)) if b else "",
                 "var_finish":vf,"var_cost":app.money(vc) if vc is not None else ""}
            tags = (["summary"] if u in s["summary"] else []) + (["over"] if u in ov else [])
            pid = "" if filt else stack.get(t["level"]-1,"")
            txt = ("  "*(t["level"]-1)+t["name"]) if filt else t["name"]
            self.tree.insert(pid,"end",iid=str(u),text=txt,values=tuple(v[c] for c in ALL_COLS),
                             tags=tags, open=u not in self.collapsed)
            stack[t["level"]] = str(u)
            for k in list(stack):
                if k > t["level"]: del stack[k]
        for u in sel:
            if self.tree.exists(str(u)): self.tree.selection_add(str(u))
        self.draw()
    def draw(self):
        s = self.app.sched; c = self.canvas; h = self.header
        c.delete("all"); h.delete("all"); vis = self.visible()
        if not s["tasks"]:
            self._origin = None; self._width = 1; c.configure(scrollregion=(0,0,1,1))
            c.create_text(20,20,anchor="w",text=tr("No tasks. Use + Task or the quick-add box.")); return
        ds = [r["es"] for r in s["tasks"].values()] + [r["ef"] for r in s["tasks"].values()]
        org = min(min(ds), s["pstart"], date.today()) - timedelta(days=4)
        end = max(max(ds), s["status_d"], date.today()) + timedelta(days=21)
        self._origin = org; span = (end-org).days+1
        W = span*self.day_w; H = max(1,len(vis)*ROW_H); self._width = W
        c.configure(scrollregion=(0,0,W,H)); h.configure(scrollregion=(0,0,W,42))
        x = lambda d: (d-org).days*self.day_w
        if self.day_w >= 5:
            d = org
            while d <= end:
                if d.weekday() in s["ww"] and d.isoformat() in s["hol"]:
                    c.create_rectangle(x(d),0,x(d)+self.day_w,H,fill=HOLB,width=0)
                    h.create_rectangle(x(d),26,x(d)+self.day_w,42,fill=HOLB,width=0)
                elif d.weekday() not in s["ww"]:
                    c.create_rectangle(x(d),0,x(d)+self.day_w,H,fill=WEND,width=0)
                    h.create_rectangle(x(d),26,x(d)+self.day_w,42,fill=WEND,width=0)
                d += timedelta(days=1)
        d = org.replace(day=1)
        while d <= end:
            nx = (d.replace(day=28)+timedelta(days=4)).replace(day=1)
            h.create_rectangle(x(d),0,x(nx),20,outline=GRID)
            h.create_text((x(d)+x(nx))/2,10,text=d.strftime("%B %Y"),font=self.app.small_font); d = nx
        if self.day_w >= 22:
            d = org
            while d <= end:
                h.create_rectangle(x(d),20,x(d)+self.day_w,42,outline=GRID)
                h.create_text(x(d)+self.day_w/2,26,text=str(d.day),font=self.app.small_font)
                h.create_text(x(d)+self.day_w/2,36,text="MTWTFSS"[d.weekday()],font=self.app.small_font,fill="#777")
                d += timedelta(days=1)
        elif self.day_w >= 6:
            d = org - timedelta(days=org.weekday())
            while d <= end:
                h.create_rectangle(x(d),20,x(d)+7*self.day_w,42,outline=GRID)
                h.create_text(x(d)+3,31,anchor="w",text=d.strftime("%d %b"),font=self.app.small_font)
                d += timedelta(days=7)
        for i in range(len(vis)+1): c.create_line(0,i*ROW_H,W,i*ROW_H,fill=GRID)
        if self.day_w >= 12:
            d = org
            while d <= end: c.create_line(x(d),0,x(d),H,fill="#f0f0f0"); d += timedelta(days=1)
        self._rows = {t["uid"]:i for i,t in enumerate(vis)}
        if self._sel in self._rows:
            i = self._rows[self._sel]; c.create_rectangle(0,i*ROW_H,W,(i+1)*ROW_H,fill=SEL,width=0)
        base = (self.app.P.get("baseline") or {}).get("tasks",{}); pos = {}
        for i,t in enumerate(vis):
            u = t["uid"]; r = s["tasks"][u]; y = i*ROW_H+ROW_H/2
            x0 = x(r["es"]); x1 = x(r["ef"])+self.day_w; pos[u] = (x0,x1,y,r); tg = f"t{u}"
            b = base.get(str(u))
            if b and dparse(b.get("start")) and dparse(b.get("finish")):
                c.create_rectangle(x(dparse(b["start"])),y+6,x(dparse(b["finish"]))+self.day_w,y+9,
                                   outline=BAR_B,width=1,tags=tg)
            if u in s["summary"]:
                c.create_rectangle(x0,y-3,x1,y+1,fill=BAR_S,width=0,tags=("bar",tg))
                c.create_polygon(x0,y+1,x0+5,y+1,x0,y+6,fill=BAR_S,tags=("bar",tg))
                c.create_polygon(x1,y+1,x1-5,y+1,x1,y+6,fill=BAR_S,tags=("bar",tg))
            elif r["span"]==0:
                cx = x0+self.day_w/2
                c.create_polygon(cx,y-7,cx+7,y,cx,y+7,cx-7,y,fill=BAR_C if r["crit"] else BAR_S,
                                 outline="black",tags=("bar",tg))
            else:
                col = BAR_C if r["crit"] else BAR_M if r["manual"] else BAR_N
                c.create_rectangle(x0,y-6,x1,y+6,fill=col,outline="#22303f",tags=("bar",tg))
                if r["pct"]>0: c.create_rectangle(x0,y-2,x0+(x1-x0)*r["pct"]/100,y+2,fill=BAR_P,width=0,tags=("bar",tg))
            lb = ", ".join(s["byres"][a["res"]]["name"] for a in s["asg_by"].get(u,[])[:3] if a["res"] in s["byres"])
            if not lb: lb = f"{r['pct']:.0f}%" if r["pct"] else ""
            if lb: c.create_text(x1+6,y,anchor="w",text=lb,font=self.app.small_font,fill="#333",tags=tg)
            dl = dparse(t.get("deadline"))
            if dl:
                dx = x(dl)+self.day_w/2
                c.create_polygon(dx-5,y-11,dx+5,y-11,dx,y-5,fill=BAR_C if r["ef"]>dl else "#e8a020",outline="",tags=tg)
        for t in vis:
            u = t["uid"]
            if u not in pos: continue
            x0s,x1s,ys,rs = pos[u]
            for pr in s["valid_preds"].get(u,[]):
                pu = pr["uid"]
                if pu not in pos: continue
                x0p,x1p,yp,rp = pos[pu]; ty = pr["type"]
                sx = x1p if ty in ("FS","FF") else x0p; ex = x0s if ty in ("FS","SS") else x1s
                out = 7 if ty in ("FS","FF") else -7; ar = 1 if ty in ("FS","SS") else -1; mx = sx+out
                if (ar==1 and ex-4 < mx) or (ar==-1 and ex+4 > mx):
                    my = yp+ROW_H/2
                    pts = [(sx,yp),(mx,yp),(mx,my),(ex-7*ar,my),(ex-7*ar,ys),(ex-3*ar,ys)]
                else: pts = [(sx,yp),(mx,yp),(mx,ys),(ex-3*ar,ys)]
                col = LNKC if (rp["crit"] and rs["crit"]) else LNK
                c.create_line(*[v for p in pts for v in p],fill=col,width=1)
                c.create_polygon(ex,ys,ex-5*ar,ys-3,ex-5*ar,ys+3,fill=col)
                if pr["lag"]: c.create_text(mx+3,(yp+ys)/2,anchor="w",text=lag_str(pr["lag"]),
                                            font=self.app.small_font,fill=col)
        tx = x(date.today())+self.day_w/2
        c.create_line(tx,0,tx,H,fill=TODAY_L,width=1.5); h.create_line(tx,20,tx,42,fill=TODAY_L,width=1.5)
        sx = x(s["status_d"])+self.day_w/2
        c.create_line(sx,0,sx,H,fill=STAT_L,dash=(4,3)); h.create_line(sx,20,sx,42,fill=STAT_L,dash=(4,3))
        if self._anchor: self._mx((self._anchor-org).days*self.day_w); self._anchor = None
        elif not self._init_done: self.scroll_to(s["pstart"],0.02); self._init_done = True
    def _tsel(self,e=None):
        s = self.tree.selection(); self._sel = int(s[0]) if s else None; self.draw()
    def select(self,uid):
        p = self.app.sched["parent"].get(uid); ch = False
        while p is not None:
            if p in self.collapsed: self.collapsed.discard(p); ch = True
            p = self.app.sched["parent"].get(p)
        if ch: self.refresh()
        i = str(uid)
        if self.tree.exists(i):
            self.tree.selection_set(i); self.tree.see(i); self.tree.focus(i); self._sel = uid; self.draw()
    def selected_uids(self): return [int(i) for i in self.tree.selection()]
    def _tpress(self,e):
        r = self.tree.identify_row(e.y)
        self._tdrag = (int(r),e.y) if r and self.tree.identify_region(e.x,e.y) in ("tree","cell") else None
    def _tmotion(self,e):
        if not self._tdrag: return
        r = self.tree.identify_row(e.y)
        if r and int(r)!=self._tdrag[0]:
            t = self.app.sched["by"].get(int(r))
            if t: self.app.status(tr("Release to move after: {} (level {})").format(t["name"],t["level"]))
    def _trelease(self,e):
        if not self._tdrag: return
        src,y0 = self._tdrag; self._tdrag = None
        if abs(e.y-y0) < 8: return
        r = self.tree.identify_row(e.y)
        if r and int(r)!=src: self.app.move_task_block(src,int(r),below=e.y>y0)
    def _uid_at(self,x,y):
        for it in self.canvas.find_overlapping(x-2,y-2,x+2,y+2):
            for tg in self.canvas.gettags(it):
                if tg.startswith("t") and tg[1:].isdigit(): return int(tg[1:])
        return None
    def _press(self,e):
        x = self.canvas.canvasx(e.x); y = self.canvas.canvasy(e.y); u = self._uid_at(x,y)
        if u is None:
            i = int(y//ROW_H); v = self.visible()
            if 0 <= i < len(v): self.select(v[i]["uid"])
            return
        self.select(u); r = self.app.sched["tasks"][u]
        if e.state & 0x0001:
            self.drag = {"mode":"link","uid":u,"x0":x,"y0":y,
                         "line":self.canvas.create_line(x,y,x,y,fill=LNKC,width=2,dash=(3,2))}; return
        if r["summary"]: return
        x0 = (r["es"]-self._origin).days*self.day_w; x1 = (r["ef"]-self._origin).days*self.day_w+self.day_w
        mode = "move"
        if r["span"] > 0:
            if abs(x-x1) <= 6: mode = "resize_r"
            elif abs(x-x0) <= 6: mode = "resize_l"
        self.drag = {"mode":mode,"uid":u,"x0":x,"dx":0,"es":r["es"],"ef":r["ef"],
                     "info":self.canvas.create_text(x,y-16,text="",font=self.app.small_font,anchor="w")}
    def _motion(self,e):
        if not self.drag: return
        x = self.canvas.canvasx(e.x); y = self.canvas.canvasy(e.y); d = self.drag
        if d["mode"]=="link": self.canvas.coords(d["line"],d["x0"],d["y0"],x,y); return
        dx = x-d["x0"]; self.canvas.move(f"t{d['uid']}",dx-d["dx"],0); d["dx"] = dx
        k = round(dx/self.day_w); cal = self.app.sched["cal"]
        if d["mode"]=="move": t = f"{dstr(d['es']+timedelta(days=k))} → {dstr(d['ef']+timedelta(days=k))}"
        elif d["mode"]=="resize_r":
            ne = d["ef"]+timedelta(days=k); t = f"{dstr(ne)} · {cal.count(d['es'],ne)}d"
        else:
            ns = d["es"]+timedelta(days=k); t = f"{dstr(ns)} · {cal.count(ns,d['ef'])}d"
        self.canvas.itemconfigure(d["info"],text=t); self.canvas.coords(d["info"],x+10,y-16)
    def _release(self,e):
        if not self.drag: return
        d = self.drag; self.drag = None
        x = self.canvas.canvasx(e.x); y = self.canvas.canvasy(e.y)
        app = self.app; t = app.sched["by"].get(d["uid"])
        if not t: self.draw(); return
        if d["mode"]=="link":
            self.canvas.delete(d["line"]); tg = self._uid_at(x,y)
            if tg and tg != d["uid"]:
                if any(p["uid"]==tg for p in t["preds"]): app.status(tr("Link already exists.")); self.draw(); return
                app.push_undo(); t["preds"].append({"uid":tg,"type":app.S.get("default_link","FS"),"lag":0})
                app.changed(); app.status(tr("Linked {} → {}").format(app.sched["id_map"][tg],app.sched["id_map"][t["uid"]]))
            else: self.draw()
            return
        self.canvas.delete(d["info"]); k = round(d["dx"]/self.day_w)
        if k == 0: self.draw(); return
        cal = app.sched["cal"]; app.push_undo()
        if d["mode"]=="move":
            ns = (d["es"]+timedelta(days=k)).isoformat()
            if t.get("manual"): t["manual_start"] = ns
            else: t["constraint"] = {"type":"SNET","date":ns}
            if t["pct"]>0 and t.get("actual_start"): t["actual_start"] = ns
        elif d["mode"]=="resize_r": t["duration"] = max(0, cal.count(d["es"], d["ef"]+timedelta(days=k)))
        else:
            ns = d["es"]+timedelta(days=k); t["duration"] = max(0, cal.count(ns,d["ef"]))
            if t.get("manual"): t["manual_start"] = ns.isoformat()
            else: t["constraint"] = {"type":"SNET","date":ns.isoformat()}
        app.changed()
    def _hover(self,e):
        if self.drag: return
        x = self.canvas.canvasx(e.x); y = self.canvas.canvasy(e.y); u = self._uid_at(x,y); cur = ""
        if u is not None:
            r = self.app.sched["tasks"][u]
            if r["span"]>0 and not r["summary"]:
                x1 = (r["ef"]-self._origin).days*self.day_w+self.day_w
                x0 = (r["es"]-self._origin).days*self.day_w
                cur = "sb_h_double_arrow" if (abs(x-x1)<=6 or abs(x-x0)<=6) else "hand2"
        self.canvas.configure(cursor=cur)
    def _ctx(self,e):
        x = self.canvas.canvasx(e.x); y = self.canvas.canvasy(e.y); u = self._uid_at(x,y)
        if u is None:
            i = int(y//ROW_H); v = self.visible()
            if 0 <= i < len(v): u = v[i]["uid"]
        if u is None: return
        self.select(u); m = tk.Menu(self,tearoff=0)
        m.add_command(label=tr("Task information…"),command=self.app.task_info)
        pm = tk.Menu(m,tearoff=0)
        for v in (0,25,50,75,100): pm.add_command(label=f"{v}%",command=lambda x=v: self.app.quick_pct(x))
        m.add_cascade(label=tr("% complete"),menu=pm)
        m.add_command(label=tr("Duplicate"),command=self.app.dup_task); m.add_separator()
        m.add_command(label=tr("Delete"),command=self.app.del_task)
        m.tk_popup(e.x_root,e.y_root)

# ------------------------------------------------------------------ resources view
class ResourcesView(ttk.Frame):
    def __init__(self, app, master):
        super().__init__(master); self.app = app
        bar = ttk.Frame(self,padding=6); bar.pack(fill="x")
        B(bar,"Add resource",self.add); B(bar,"Edit",self.edit,padx=4); B(bar,"Delete",self.delete)
        self.info = ttk.Label(bar,text=""); self.info.pack(side="left",padx=12)
        pn = tk.PanedWindow(self,orient="vertical",sashwidth=6); pn.pack(fill="both",expand=True,padx=6,pady=6)
        top = ttk.Frame(pn)
        self.tree = ttk.Treeview(top,columns=("type","group","rate","max","work","cost","over"),
                                 show="tree headings",selectmode="browse")
        self.tree.heading("#0",text=tr("Resource")); self.tree.column("#0",width=220)
        for c,t,w in (("type","Type",70),("group","Group",110),("rate","Std rate",90),("max","Max units",80),
                      ("work","Work h",80),("cost","Cost",110),("over","Overallocated",110)):
            self.tree.heading(c,text=tr(t)); self.tree.column(c,width=w,anchor="w" if c in ("type","group") else "e")
        self.tree.tag_configure("over",foreground="#b02020")
        sb = ttk.Scrollbar(top,orient="vertical",command=self.tree.yview); self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left",fill="both",expand=True); sb.pack(side="left",fill="y")
        self.tree.bind("<<TreeviewSelect>>",lambda e: self.hist_draw()); self.tree.bind("<Double-1>",lambda e: self.edit())
        pn.add(top,minsize=160)
        bot = ttk.Frame(pn)
        ttk.Label(bot,text=tr("Daily allocation (selected work resource) — red = over capacity")).pack(anchor="w")
        self.hist = tk.Canvas(bot,bg="white",height=200,highlightthickness=0)
        hb = ttk.Scrollbar(bot,orient="horizontal",command=self.hist.xview); self.hist.configure(xscrollcommand=hb.set)
        self.hist.pack(fill="both",expand=True); hb.pack(fill="x"); pn.add(bot,minsize=140)
    def totals(self):
        s = self.app.sched; rw = {}; rc = {}
        for a in self.app.P["assignments"]:
            rr = s["byres"].get(a["res"]); r = s["tasks"].get(a["task"])
            if not rr or not r: continue
            if rr["type"]=="work":
                h = float(a["work"]) if a.get("work") is not None else r["dur_f"]*self.app.P["hours_per_day"]*a["units"]/100
                rw[a["res"]] = rw.get(a["res"],0)+h
                rc[a["res"]] = rc.get(a["res"],0)+h*rr["std_rate"]+(rr["cost_use"] if h>0 else 0)
            elif rr["type"]=="material": rc[a["res"]] = rc.get(a["res"],0)+a["units"]*rr["std_rate"]+rr["cost_use"]
            else: rc[a["res"]] = rc.get(a["res"],0)+float(a["cost"] if a.get("cost") is not None else rr["cost_use"])
        return rw, rc
    def refresh(self):
        s = self.app.sched; app = self.app; sel = self.tree.selection()
        self.tree.delete(*self.tree.get_children()); rw, rc = self.totals()
        for r in app.P["resources"]:
            ov = r["uid"] in s["over_info"]
            self.tree.insert("","end",iid=str(r["uid"]),text=r["name"],
                values=(tr(r["type"]),r.get("group",""),app.money(r["std_rate"]),
                        f"{r['max_units']:g}%" if r["type"]=="work" else "—",
                        f"{rw.get(r['uid'],0):.1f}" if r["type"]=="work" else "—",app.money(rc.get(r["uid"],0)),
                        f"{len(s['over_info'][r['uid']]['days'])} d" if ov else ""),tags=("over",) if ov else ())
        if sel and self.tree.exists(sel[0]): self.tree.selection_set(sel[0])
        self.info.config(text=tr("{} resources · {} overallocated").format(len(app.P["resources"]),len(s["over_info"])))
        self.hist_draw()
    def hist_draw(self):
        s = self.app.sched; c = self.hist; c.delete("all"); sel = self.tree.selection()
        if not sel: return
        ru = int(sel[0]); rr = s["byres"].get(ru)
        if not rr or rr["type"]!="work": return
        od = s["over"].get(ru,{}); i0,i1 = s["pi"],s["pend"]; n = i1-i0+1
        if n <= 0: return
        bw = 8; W = n*bw+40; H = 190; c.configure(scrollregion=(0,0,W,H))
        mx = max([rr["max_units"]/100.0]+list(od.values())+[1]); sc = (H-40)/mx
        cap = H-20-(rr["max_units"]/100.0)*sc
        for i in range(i0,i1+1):
            v = od.get(i,0)
            if v <= 0: continue
            x = (i-i0)*bw+20
            c.create_rectangle(x,H-20-v*sc,x+bw-1,H-20,fill=BAR_C if v>rr["max_units"]/100.0+1e-9 else BAR_N,width=0)
            if (i-i0)%10==0: c.create_text(x,H-8,text=dstr(s["cal"].date(i))[:5],font=self.app.small_font,fill="#555")
        c.create_line(20,cap,W-10,cap,fill=STAT_L,dash=(4,3))
        c.create_text(24,cap-8,anchor="w",font=self.app.small_font,fill=STAT_L,
                      text=tr("capacity {}%").format(f"{rr['max_units']:g}"))
        c.create_text(24,10,anchor="w",font=self.app.bold_font,
                      text=tr("{} — peak {}%").format(rr["name"],f"{max(od.values(),default=0)*100:.0f}"))
    def add(self):
        d = ResourceDialog(self.app); self.app.root.wait_window(d)
        if d.result: self.app.push_undo(); self.app.P["resources"].append(d.result); self.app.changed()
    def edit(self):
        s = self.tree.selection()
        if not s: return
        r = next((x for x in self.app.P["resources"] if x["uid"]==int(s[0])),None)
        if not r: return
        d = ResourceDialog(self.app,r); self.app.root.wait_window(d)
        if d.result: self.app.push_undo(); self.app.changed()
    def delete(self):
        s = self.tree.selection()
        if not s: return
        ru = int(s[0]); n = sum(1 for a in self.app.P["assignments"] if a["res"]==ru)
        if not ask("Delete resource", tr("Delete resource and its {} assignment(s)?").format(n)): return
        self.app.push_undo()
        self.app.P["resources"] = [r for r in self.app.P["resources"] if r["uid"]!=ru]
        self.app.P["assignments"] = [a for a in self.app.P["assignments"] if a["res"]!=ru]
        self.app.changed()

# ------------------------------------------------------------------ reports view
class ReportsView(ttk.Frame):
    def __init__(self, app, master):
        super().__init__(master); self.app = app
        st = ttk.Frame(self,padding=8); st.pack(fill="x"); self.lbls = {}
        keys = ["Tasks","Milestones","Critical","Complete","Start","Finish","Cost","Baseline cost",
                "PV","EV","AC","SV","CV","SPI","CPI","EAC"]
        for i,k in enumerate(keys):
            r,c = divmod(i,4)
            ttk.Label(st,text=tr(k)+":").grid(row=r,column=c*2,sticky="e",padx=(8,2),pady=1)
            l = ttk.Label(st,text="—"); l.grid(row=r,column=c*2+1,sticky="w"); self.lbls[k] = l
        ttk.Label(self,text=tr("S-curve — cumulative PV (blue) · EV (green) · AC (red)")).pack(anchor="w",padx=8)
        self.curve = tk.Canvas(self,bg="white",height=210,highlightthickness=0); self.curve.pack(fill="x",padx=8)
        self.curve.bind("<Configure>",lambda e: self.draw_curve())
        nb = ttk.Notebook(self); nb.pack(fill="both",expand=True,padx=8,pady=8)
        wf = ttk.Frame(nb); nb.add(wf,text=tr("Warnings"))
        self.wlb = tk.Listbox(wf); self.wlb.pack(fill="both",expand=True)
        self.wlb.bind("<Double-1>",self.jump); self._wu = []
        cf = ttk.Frame(nb); nb.add(cf,text=tr("Critical path"))
        self.crit = ttk.Treeview(cf,columns=("id","start","finish","float"),show="tree headings")
        self.crit.heading("#0",text=tr("Task")); self.crit.column("#0",width=340)
        for c,t,w in (("id","ID",44),("start","Start",90),("finish","Finish",90),("float","Float d",60)):
            self.crit.heading(c,text=tr(t)); self.crit.column(c,width=w,anchor="e")
        self.crit.pack(fill="both",expand=True); self.crit.bind("<Double-1>",lambda e: self.jump_tree(self.crit))
        of = ttk.Frame(nb); nb.add(of,text=tr("Overallocations"))
        self.over = ttk.Treeview(of,columns=("days","peak","max","tasks"),show="tree headings")
        self.over.heading("#0",text=tr("Resource")); self.over.column("#0",width=220)
        for c,t,w in (("days","Days over",80),("peak","Peak",80),("max","Capacity",80),("tasks","Tasks",320)):
            self.over.heading(c,text=tr(t)); self.over.column(c,width=w)
        self.over.pack(fill="both",expand=True)
        cof = ttk.Frame(nb); nb.add(cof,text=tr("Costs"))
        self.costs = ttk.Treeview(cof,columns=("group","work","cost"),show="tree headings")
        self.costs.heading("#0",text=tr("Resource")); self.costs.column("#0",width=240)
        for c,t,w in (("group","Group",130),("work","Work h",90),("cost","Cost",120)):
            self.costs.heading(c,text=tr(t)); self.costs.column(c,width=w,anchor="e")
        self.costs.pack(fill="both",expand=True)
    def refresh(self):
        s = self.app.sched; app = self.app
        ms = sum(1 for u,r in s["tasks"].items() if r["span"]==0 and u not in s["summary"])
        f2 = lambda v: f"{v:.2f}" if v is not None else "—"
        v = {"Tasks":str(len(app.P["tasks"])),"Milestones":str(ms),"Critical":str(s["crit_count"]),
             "Complete":f"{s['pct']:.1f}%","Start":dstr(s["pstart"]),"Finish":dstr(s["finish"]),
             "Cost":app.money(s["cost"]),"Baseline cost":app.money(s["base_cost"]) if app.P.get("baseline") else "—",
             "PV":app.money(s["pv"]),"EV":app.money(s["ev"]),"AC":app.money(s["ac"]),"SV":app.money(s["sv"]),
             "CV":app.money(s["cv"]),"SPI":f2(s["spi"]),"CPI":f2(s["cpi"]),"EAC":app.money(s["eac"])}
        for k,l in self.lbls.items(): l.config(text=v[k])
        self.wlb.delete(0,"end"); self._wu = []
        for u,m in s["warns"]:
            self.wlb.insert("end",f"[{s['id_map'].get(u,'?')}] {s['by'].get(u,{}).get('name','?')}: {m}")
            self._wu.append(u)
        if not s["warns"]: self.wlb.insert("end",tr("No warnings."))
        self.crit.delete(*self.crit.get_children())
        for t in app.P["tasks"]:
            r = s["tasks"][t["uid"]]
            if r["crit"] and t["uid"] not in s["summary"]:
                self.crit.insert("","end",iid=str(t["uid"]),text=t["name"],
                                 values=(s["id_map"][t["uid"]],dstr(r["es"]),dstr(r["ef"]),r["float"]))
        self.over.delete(*self.over.get_children())
        for ru,i in s["over_info"].items():
            self.over.insert("","end",text=s["byres"][ru]["name"],
                values=(len(i["days"]),f"{i['peak']*100:.0f}%",f"{i['max']*100:.0f}%",
                        ", ".join(s["by"][u]["name"] for u in i["tasks"] if u in s["by"])))
        self.costs.delete(*self.costs.get_children()); rw, rc = app.resview.totals()
        for r in app.P["resources"]:
            self.costs.insert("","end",text=r["name"],values=(r.get("group",""),
                              f"{rw.get(r['uid'],0):.1f}",app.money(rc.get(r["uid"],0))))
        fc = sum(t.get("fixed_cost",0) for t in app.P["tasks"])
        if fc: self.costs.insert("","end",text=tr("Task fixed costs"),values=("","",app.money(fc)))
        self.draw_curve()
    def draw_curve(self):
        c = self.curve; c.delete("all"); s = self.app.sched
        W = max(50,c.winfo_width()); H = 210; d = s["curve"]
        if len(d) < 2:
            c.create_text(12,12,anchor="w",text=tr("Set a baseline and record progress to see the S-curve.")); return
        i0 = d[0][0]; i1 = d[-1][0]; vm = max(max(p,e,a) for _,p,e,a in d) or 1
        x = lambda i: 50+(i-i0)/max(1,i1-i0)*(W-90); y = lambda v: H-26-v/vm*(H-46)
        for k in range(5):
            v = vm*k/4; c.create_line(50,y(v),W-30,y(v),fill="#ececec")
            c.create_text(46,y(v),anchor="e",text=self.app.money(v).split(".")[0],font=self.app.small_font)
        for idx,col,lb in ((1,C_PV,"PV"),(2,C_EV,"EV"),(3,C_AC,"AC")):
            pts = [(x(r[0]),y(r[idx])) for r in d]
            c.create_line(*[v for p in pts for v in p],fill=col,width=2)
            c.create_text(pts[-1][0]+4,pts[-1][1],anchor="w",text=lb,fill=col,font=self.app.small_font)
        c.create_text(50,H-10,anchor="w",text=dstr(s["cal"].date(i0)),font=self.app.small_font)
        c.create_text(W-30,H-10,anchor="e",text=dstr(s["cal"].date(i1)),font=self.app.small_font)
        if i0 <= s["status_i"] <= i1:
            c.create_line(x(s["status_i"]),12,x(s["status_i"]),H-26,fill=STAT_L,dash=(4,3))
    def jump(self,e):
        s = self.wlb.curselection()
        if s and s[0] < len(self._wu):
            self.app.nb.select(self.app.tab_g); self.app.gantt.select(self._wu[s[0]])
    def jump_tree(self,t):
        s = t.selection()
        if s: self.app.nb.select(self.app.tab_g); self.app.gantt.select(int(s[0]))

# ------------------------------------------------------------------ calendar view
class CalendarView(ttk.Frame):
    def __init__(self, app, master):
        super().__init__(master); self.app = app
        top = ttk.Frame(self,padding=8); top.pack(fill="x")
        wf = ttk.LabelFrame(top,text=tr("Working week"),padding=8); wf.pack(side="left",fill="y")
        self.dv = []
        for i,n in enumerate(("Mon","Tue","Wed","Thu","Fri","Sat","Sun")):
            v = tk.BooleanVar(value=i in app.P["workweek"])
            ttk.Checkbutton(wf,text=tr(n),variable=v).grid(row=i//4,column=i%4,sticky="w"); self.dv.append(v)
        hf = ttk.LabelFrame(top,text=tr("Hours per day"),padding=8); hf.pack(side="left",fill="y",padx=8)
        self.hpd = ttk.Entry(hf,width=6); self.hpd.pack(); B(hf,"Apply",self.apply,pady=4)
        nf = ttk.LabelFrame(top,text=tr("Holidays from the internet (date.nager.at)"),padding=8)
        nf.pack(side="left",fill="both",expand=True)
        row = ttk.Frame(nf); row.pack(fill="x")
        ttk.Label(row,text=tr("Country")).pack(side="left")
        self.country = ttk.Combobox(row,state="readonly",width=24); self.country.pack(side="left",padx=4)
        ttk.Label(row,text=tr("Year")).pack(side="left")
        self.year = ttk.Spinbox(row,from_=2020,to=2040,width=6); self.year.pack(side="left",padx=4)
        self.year.set(date.today().year)
        B(row,"Fetch year",self.fetch_year,padx=4); B(row,"Fetch project years",self.fetch_project)
        B(row,"Refresh countries",lambda: app.start_job("countries"),padx=4)
        ttk.Label(nf,text=tr("Cached 30 days. Offline: built-in country list and HN holidays keep working.")).pack(anchor="w",pady=(4,0))
        mid = ttk.Frame(self,padding=(8,0)); mid.pack(fill="both",expand=True)
        h2 = ttk.LabelFrame(mid,text=tr("Project holidays"),padding=6); h2.pack(side="left",fill="both",expand=True)
        self.ht = ttk.Treeview(h2,columns=("date","src"),show="tree headings",height=10)
        self.ht.heading("#0",text=tr("Name")); self.ht.column("#0",width=200)
        self.ht.heading("date",text=tr("Date")); self.ht.column("date",width=100)
        self.ht.heading("src",text=tr("Source")); self.ht.column("src",width=140)
        self.ht.pack(fill="both",expand=True)
        bf = ttk.Frame(h2); bf.pack(fill="x",pady=4)
        B(bf,"Add…",self.add_hol); B(bf,"Remove",self.del_hol,padx=4); B(bf,"Clear all",self.clear_hol)
        lf = ttk.LabelFrame(mid,text=tr("Network log"),padding=6); lf.pack(side="left",fill="both",expand=True,padx=(8,0))
        self.netlog = tk.Text(lf,height=10,wrap="word",state="disabled"); self.netlog.pack(fill="both",expand=True)
        self._c = list(COUNTRIES); self.set_countries(COUNTRIES)
    def set_countries(self, items):
        self._c = items; self.country["values"] = [f"{c} — {n}" for c,n in items]
        cur = self.app.S.get("country","HN")
        for i,(c,n) in enumerate(items):
            if c == cur: self.country.current(i); break
        else:
            if items: self.country.current(0)
    def country_code(self):
        i = self.country.current(); return self._c[i][0] if i >= 0 else "HN"
    def refresh(self):
        P = self.app.P
        for i,v in enumerate(self.dv): v.set(i in P["workweek"])
        self.hpd.delete(0,"end"); self.hpd.insert(0,f"{P['hours_per_day']:g}")
        self.ht.delete(*self.ht.get_children())
        for i,h in enumerate(sorted(P["holidays"],key=lambda x: x["date"])):
            self.ht.insert("","end",iid=str(i),text=h["name"],values=(dstr(h["date"]),h.get("src","Manual")))
    def apply(self):
        ww = [i for i,v in enumerate(self.dv) if v.get()]; h = pnum(self.hpd.get(),8)
        if not ww: err("Invalid","Select at least one working day."); return
        if not 1 <= h <= 24: err("Invalid","Hours/day must be 1–24."); return
        self.app.push_undo(); self.app.P["workweek"] = ww; self.app.P["hours_per_day"] = h; self.app.changed()
    def add_hol(self):
        d = simpledialog.askstring(tr("Holiday"),tr("Date (YYYY-MM-DD or DD/MM/YYYY):"),parent=self)
        if not d: return
        dd = dparse(d)
        if not dd: err("Invalid","Cannot parse date."); return
        n = simpledialog.askstring(tr("Holiday"),tr("Name:"),parent=self) or tr("Holiday")
        self.app.push_undo()
        self.app.P["holidays"] = [h for h in self.app.P["holidays"] if h["date"]!=dd.isoformat()]
        self.app.P["holidays"].append({"date":dd.isoformat(),"name":n,"src":"Manual"}); self.app.changed()
    def del_hol(self):
        s = self.ht.selection()
        if not s: return
        hs = sorted(self.app.P["holidays"],key=lambda x: x["date"])
        drop = {hs[int(i)]["date"] for i in s if int(i) < len(hs)}
        self.app.push_undo()
        self.app.P["holidays"] = [h for h in self.app.P["holidays"] if h["date"] not in drop]; self.app.changed()
    def clear_hol(self):
        if not self.app.P["holidays"]: return
        if not ask("Clear holidays","Remove all holidays from the project calendar?"): return
        self.app.push_undo(); self.app.P["holidays"] = []; self.app.changed()
    def fetch_year(self):
        try: y = int(self.year.get())
        except Exception: return
        self.app.start_job("holidays",country=self.country_code(),years=[y])
    def fetch_project(self):
        s = self.app.sched
        self.app.start_job("holidays",country=self.country_code(),years=sorted({s["pstart"].year,s["finish"].year}))

# ------------------------------------------------------------------ settings view
class SettingsView(ttk.Frame):
    def __init__(self, app, master):
        super().__init__(master); self.app = app
        g = ttk.LabelFrame(self,text=tr("Display & scheduling"),padding=8); g.pack(fill="x",padx=8,pady=6)
        L(g,"Interface language",0,0,pady=2)
        self.lang = CB(g,["English","Español"],0,1,12,"Español" if LANG=="es" else "English")
        self.lang.bind("<<ComboboxSelected>>",lambda e: app.set_lang("es" if self.lang.get()=="Español" else "en"))
        self.w = {}
        for i,(k,lb) in enumerate((("display_currency","Display currency"),("date_fmt","Date format"),
                                   ("autosave_sec","Autosave interval (s)"),("critical_slack","Critical if float ≤ (days)"),
                                   ("default_duration","Default duration (days)")), start=1):
            L(g,lb,i,0,pady=2)
            if k == "display_currency": w = CB(g,["HNL","USD","EUR"],i,1,10)
            elif k == "date_fmt": w = CB(g,["%d/%m/%Y","%Y-%m-%d","%m/%d/%Y"],i,1,12)
            else: w = E(g,i,1,12)
            self.w[k] = w
        L(g,"Default link type",6,0); self.dlink = CB(g,list(LINK_TYPES),6,1,6)
        self.lvf = tk.BooleanVar()
        ttk.Checkbutton(g,text=tr("Leveling: only delay tasks with float"),variable=self.lvf).grid(
            row=7,column=0,columnspan=2,sticky="w",pady=4)
        bf = ttk.Frame(g); bf.grid(row=8,column=0,sticky="w",pady=4); B(bf,"Save settings",self.save)
        f = ttk.LabelFrame(self,text=tr("Exchange rates (network)"),padding=8); f.pack(fill="x",padx=8,pady=6)
        self.fxl = ttk.Label(f,text=""); self.fxl.pack(anchor="w")
        fr = ttk.Frame(f); fr.pack(fill="x",pady=4)
        B(fr,"Fetch live rates",lambda: app.start_job("fx"))
        ttk.Label(fr,text=tr("Manual USD→HNL:")).pack(side="left",padx=(12,2))
        self.fxm = ttk.Entry(fr,width=8); self.fxm.pack(side="left"); B(fr,"Set",self.set_fx,padx=4)
        d = ttk.LabelFrame(self,text=tr("Data"),padding=8); d.pack(fill="x",padx=8,pady=6)
        ttk.Label(d,text=tr("Data folder: {}").format(DATA_DIR)).pack(anchor="w")
        dr = ttk.Frame(d); dr.pack(fill="x",pady=4)
        B(dr,"Open folder",app.open_data_folder); B(dr,"Backup .zip…",app.backup,padx=6)
        B(dr,"Restore backup…",app.restore); B(dr,"Reset settings",self.reset,padx=6)
        self.refresh()
    def refresh(self):
        S = self.app.S
        for k,w in self.w.items():
            if isinstance(w,ttk.Combobox): w.set(str(S.get(k,"")))
            else: w.delete(0,"end"); w.insert(0,str(S.get(k,"")))
        self.dlink.set(S.get("default_link","FS")); self.lvf.set(bool(S.get("level_within_float",True)))
        fx = S.get("fx",DEFAULT_SETTINGS["fx"])
        self.fxl.config(text=f"1 USD = {fx['rates'].get('HNL',26.3):.4f} HNL · "
                             f"{fx['rates'].get('EUR',0.92):.4f} EUR — {fx.get('source','')} ({fx.get('date','')})")
        self.fxm.delete(0,"end"); self.fxm.insert(0,f"{fx['rates'].get('HNL',26.3):g}")
    def save(self):
        S = self.app.S
        for k,w in self.w.items():
            v = w.get().strip()
            if k in ("display_currency","date_fmt"): S[k] = v
            else:
                n = pnum(v,None)
                if n is not None: S[k] = n
        S["default_link"] = self.dlink.get(); S["level_within_float"] = bool(self.lvf.get())
        persist_settings(); self.app.changed(); info("Settings","Settings saved.")
    def set_fx(self):
        v = pnum(self.fxm.get(),None)
        if not v or v <= 0: return
        fx = self.app.S.setdefault("fx",copy.deepcopy(DEFAULT_SETTINGS["fx"]))
        fx["rates"]["HNL"] = v; fx["rates"]["USD"] = 1.0; fx["date"] = TODAY(); fx["source"] = "Manual"
        persist_settings(); self.refresh(); self.app.changed()
    def reset(self):
        if not ask("Reset","Restore default settings?"): return
        keep = self.app.S.get("recent",[]); lang = self.app.S.get("lang","en")
        self.app.S.clear(); self.app.S.update(copy.deepcopy(DEFAULT_SETTINGS))
        self.app.S["recent"] = keep; self.app.S["lang"] = lang
        persist_settings(); self.refresh(); self.app.changed()

# ------------------------------------------------------------------ app
FILTERS = ["All tasks","Critical","Milestones","Summary tasks","Incomplete","Completed","Overdue",
           "Due in 7 days","Overallocated","Manual","Has notes","Has deadline"]
CATS = ("Buildings","Structure & civil","Site & infrastructure","Roofing & envelope",
        "Finishes & remodel","MEP & energy","Specialty")

class App:
    def __init__(self, root):
        self.root = root; self.S = SETTINGS; self.P = blank_project(); self.sched = schedule(self.P)
        self.path = None; self.undo_stack = []; self.redo_stack = []; self.dirty = False
        self._auto_id = None; self._closing = False; self.netq = queue.Queue(); self.job_kind = None
        self._zoom = 14; self._collapsed = set()
        fam = tkfont.nametofont("TkDefaultFont")
        self.bold_font = (fam.actual("family"), fam.actual("size"), "bold")
        self.small_font = (fam.actual("family"), max(7, fam.actual("size")-1))
        ttk.Style().configure("Treeview", rowheight=ROW_H)
        self.filter_var = tk.StringVar(value="All tasks"); self.search_var = tk.StringVar()
        self.view_var = tk.StringVar(value=self.S.get("view","Entry"))
        self.lang_var = tk.StringVar(value=LANG)
        self.search_var.trace_add("write", lambda *a: self.gantt.refresh() if hasattr(self,"gantt") else None)
        root.geometry("1500x920"); root.minsize(1120,680)
        self._build_menu(); self._build_toolbar(); self._build_status(); self._build_views(); self._bind()
        self.load_last_or_seed()
        root.protocol("WM_DELETE_WINDOW", self.on_close); root.report_callback_exception = self.tk_error
        self.root.after(150, self.net_poll); self.schedule_autosave()
        self.root.after(400, lambda: self.start_job("fx", silent=True))
    def set_lang(self, lang):
        global LANG
        LANG = lang; self.S["lang"] = lang; self.lang_var.set(lang); persist_settings()
        self._zoom = self.gantt.day_w; self._collapsed = set(self.gantt.collapsed)
        if self._auto_id: self.root.after_cancel(self._auto_id); self._auto_id = None
        for w in self.root.winfo_children(): w.destroy()
        self.root.config(menu=tk.Menu(self.root))
        self.sched = schedule(self.P)
        self._build_menu(); self._build_toolbar(); self._build_status(); self._build_views(); self._bind()
        self.gantt.day_w = self._zoom; self.gantt.collapsed = self._collapsed
        self.refresh_all(); self.schedule_autosave()
    def _bind(self):
        r = self.root
        for k,f in (("<Control-z>",self.undo),("<Control-y>",self.redo),("<Control-s>",self.save_project),
                    ("<Control-o>",self.open_project),("<Control-f>",lambda: self.search_entry.focus_set())):
            r.bind(k, lambda e,fn=f: fn())
        r.bind("<Control-n>", lambda e: self.new_project("Blank project"))
        for k,f in (("<Control-d>",self.dup_task),("<Control-l>",self.link_sel),("<Control-u>",self.unlink_sel),
                    ("<Control-c>",self.copy_sel),("<Control-v>",self.paste_clip),("<Insert>",self.add_task),
                    ("<Delete>",self.del_task),("<F2>",self.task_info),("<Alt-Right>",self.indent),
                    ("<Alt-Left>",self.outdent),("<Alt-Up>",lambda: self.move_dir(-1)),
                    ("<Alt-Down>",lambda: self.move_dir(1))):
            r.bind(k, lambda e,fn=f: self._kb(fn))
        r.bind("<F5>", lambda e: self.changed())
    def _kb(self, fn, *a):
        w = self.root.focus_get()
        if isinstance(w,(tk.Entry,ttk.Entry,tk.Text,ttk.Combobox,ttk.Spinbox,tk.Listbox)): return None
        fn(*a); return "break"
    def money(self, v):
        if v is None: return "—"
        try: v = float(v)
        except Exception: return "—"
        cur = self.P.get("currency","HNL"); disp = self.S.get("display_currency",cur)
        rt = self.S.get("fx",{}).get("rates",{})
        if cur != disp and rt.get(cur) and rt.get(disp): v = v/rt[cur]*rt[disp]
        sym = {"HNL":"L","USD":"$","EUR":"€"}.get(disp, disp+" ")
        return f"{sym} {v:,.2f}"
    def _build_menu(self):
        m = tk.Menu(self.root); self.root.config(menu=m)
        def add(mn, lb, cmd=None, **kw): mn.add_command(label=tr(lb), command=cmd, **kw)
        fm = tk.Menu(m, tearoff=0)
        tm = tk.Menu(fm, tearoff=0); cats = {}
        for k,(cat,_,_) in TEMPLATES.items(): cats.setdefault(cat,[]).append(k)
        for cat in CATS:
            sub = tk.Menu(tm, tearoff=0)
            for k in cats.get(cat,[]): add(sub,k,lambda x=k: self.new_project(x))
            tm.add_cascade(label=tr(cat),menu=sub)
        add(tm,"Blank project",lambda: self.new_project("Blank project"))
        fm.add_cascade(label=tr("New from template"),menu=tm)
        add(fm,"Open…\tCtrl+O",self.open_project)
        self.recent = tk.Menu(fm,tearoff=0); fm.add_cascade(label=tr("Open recent"),menu=self.recent)
        fm.add_separator(); add(fm,"Save\tCtrl+S",self.save_project); add(fm,"Save as…",self.save_as)
        fm.add_separator()
        im = tk.Menu(fm,tearoff=0)
        add(im,"CSV…",self.import_csv_file); add(im,"MS Project XML…",self.import_xml_file)
        add(im,"QTO Honduras project…",self.import_qto_file); add(im,"From URL…",self.import_url)
        fm.add_cascade(label=tr("Import"),menu=im)
        ex = tk.Menu(fm,tearoff=0)
        add(ex,"PDF report…",self.export_pdf); add(ex,"CSV…",self.export_csv_file)
        add(ex,"MS Project XML…",self.export_xml_file); add(ex,"POST JSON to webhook…",self.post_webhook)
        fm.add_cascade(label=tr("Export"),menu=ex)
        fm.add_separator(); add(fm,"Backup .zip…",self.backup); add(fm,"Restore backup…",self.restore)
        fm.add_separator(); add(fm,"Exit",self.on_close); m.add_cascade(label=tr("File"),menu=fm)
        em = tk.Menu(m,tearoff=0)
        add(em,"Undo\tCtrl+Z",self.undo); add(em,"Redo\tCtrl+Y",self.redo); em.add_separator()
        add(em,"Copy tasks\tCtrl+C",self.copy_sel); add(em,"Paste tasks\tCtrl+V",self.paste_clip)
        add(em,"Delete\tDel",self.del_task)
        add(em,"Select all",lambda: self.gantt.tree.selection_set([str(t["uid"]) for t in self.gantt.visible()]))
        m.add_cascade(label=tr("Edit"),menu=em)
        t2 = tk.Menu(m,tearoff=0)
        add(t2,"New task\tIns",self.add_task); add(t2,"New milestone",self.add_milestone)
        add(t2,"Duplicate\tCtrl+D",self.dup_task); t2.add_separator()
        add(t2,"Indent\tAlt+→",self.indent); add(t2,"Outdent\tAlt+←",self.outdent)
        add(t2,"Move up\tAlt+↑",lambda: self.move_dir(-1)); add(t2,"Move down\tAlt+↓",lambda: self.move_dir(1))
        t2.add_separator(); add(t2,"Link selected\tCtrl+L",self.link_sel); add(t2,"Unlink\tCtrl+U",self.unlink_sel)
        t2.add_separator(); add(t2,"Task information…\tEnter",self.task_info)
        add(t2,"Update progress…",self.update_progress); t2.add_separator()
        add(t2,"Set baseline…",self.set_baseline_cmd); add(t2,"Clear baseline",self.clear_baseline)
        add(t2,"Level resources…",self.level); add(t2,"Clear leveling",self.clear_level)
        m.add_cascade(label=tr("Task"),menu=t2)
        pm = tk.Menu(m,tearoff=0)
        add(pm,"Project information…",self.project_info); add(pm,"Status date…",self.set_status_date)
        add(pm,"Working time & holidays",lambda: self.nb.select(self.tab_c)); pm.add_separator()
        add(pm,"Fetch exchange rates",lambda: self.start_job("fx"))
        m.add_cascade(label=tr("Project"),menu=pm)
        vm = tk.Menu(m,tearoff=0)
        for n in VIEWS:
            vm.add_radiobutton(label=tr(n)+tr(" table"),variable=self.view_var,value=n,command=self.apply_view)
        vm.add_separator()
        for lb,w in ZOOMS: add(vm,"Zoom: "+lb,lambda x=w: self.gantt.set_zoom(x))
        add(vm,"Scroll to today",lambda: self.gantt.scroll_to(date.today())); vm.add_separator()
        add(vm,"Expand all",self.expand_all); add(vm,"Collapse all",self.collapse_all)
        sm = tk.Menu(vm,tearoff=0)
        for lb,k in (("Name","name"),("Start date","start"),("Duration","duration"),("Cost","cost"),("% complete","pct")):
            add(sm,lb,lambda x=k: self.sort_by(x))
        vm.add_cascade(label=tr("Sort siblings by"),menu=sm); vm.add_separator()
        lm = tk.Menu(vm,tearoff=0)
        lm.add_radiobutton(label=tr("English"),variable=self.lang_var,value="en",command=lambda: self.set_lang("en"))
        lm.add_radiobutton(label=tr("Spanish"),variable=self.lang_var,value="es",command=lambda: self.set_lang("es"))
        vm.add_cascade(label=tr("Language"),menu=lm)
        m.add_cascade(label=tr("View"),menu=vm)
        hm = tk.Menu(m,tearoff=0)
        add(hm,"Quick-add syntax",self.help_quick); add(hm,"Shortcuts & calculation notes",self.help_keys)
        add(hm,"About",self.about); m.add_cascade(label=tr("Help"),menu=hm)
        self.rebuild_recent()
    def rebuild_recent(self):
        self.recent.delete(0,"end")
        for p in self.S.get("recent",[])[:8]:
            self.recent.add_command(label=os.path.basename(p),command=lambda x=p: self.open_path(x))
        if not self.S.get("recent"): self.recent.add_command(label=tr("(empty)"),state="disabled")
    def _build_toolbar(self):
        f1 = ttk.Frame(self.root,padding=(6,4)); f1.pack(fill="x")
        for lb,cmd in (("New",lambda: self.new_project("Blank project")),("Open",self.open_project),
                       ("Save",self.save_project),("|",None),("Undo",self.undo),("Redo",self.redo),("|",None),
                       ("+ Task",self.add_task),("+ Milestone",self.add_milestone),("Indent",self.indent),
                       ("Outdent",self.outdent),("Up",lambda: self.move_dir(-1)),("Down",lambda: self.move_dir(1)),
                       ("|",None),("Link",self.link_sel),("Unlink",self.unlink_sel),("Info",self.task_info),
                       ("Progress",self.update_progress),("|",None),("Baseline",self.set_baseline_cmd),("Level",self.level)):
            if lb == "|": ttk.Separator(f1,orient="vertical").pack(side="left",fill="y",padx=6)
            else: B(f1,lb,cmd,padx=1,width=max(4,len(tr(lb))+1))
        f2 = ttk.Frame(self.root,padding=(6,0)); f2.pack(fill="x")
        ttk.Label(f2,text=tr("View")).pack(side="left")
        vb = ttk.Combobox(f2,state="readonly",width=10,values=[tr(v) for v in VIEWS]); vb.pack(side="left",padx=4)
        vb.set(tr(self.view_var.get()))
        vb.bind("<<ComboboxSelected>>",lambda e: (self.view_var.set(list(VIEWS)[vb.current()]),self.apply_view()))
        ttk.Label(f2,text=tr("Filter")).pack(side="left")
        fb = ttk.Combobox(f2,state="readonly",width=17,values=[tr(f) for f in FILTERS]); fb.pack(side="left",padx=4)
        fb.set(tr(self.filter_var.get()))
        fb.bind("<<ComboboxSelected>>",lambda e: (self.filter_var.set(FILTERS[fb.current()]),self.gantt.refresh()))
        ttk.Label(f2,text=tr("Search")).pack(side="left")
        self.search_entry = ttk.Entry(f2,width=18,textvariable=self.search_var); self.search_entry.pack(side="left",padx=4)
        B(f2,"Zoom −",lambda: self.gantt.set_zoom(self.gantt.day_w*0.8),padx=(8,1),width=7)
        B(f2,"Zoom +",lambda: self.gantt.set_zoom(self.gantt.day_w*1.25),padx=1,width=7)
        B(f2,"Today",lambda: self.gantt.scroll_to(date.today()),padx=1,width=6)
        ttk.Label(f2,text=tr("Quick add")).pack(side="left",padx=(10,2))
        self.quick_entry = ttk.Entry(f2,width=38); self.quick_entry.pack(side="left")
        self.quick_entry.bind("<Return>",lambda e: self.quick_add())
        B(f2,"Add",self.quick_add,padx=2,width=5); B(f2,"?",self.help_quick,width=2)
        self.langbtn = B(f2,"ES" if LANG=="en" else "EN",lambda: self.set_lang("es" if LANG=="en" else "en"),
                         side="right",width=3)
    def _build_status(self):
        f = ttk.Frame(self.root); f.pack(fill="x",side="bottom")
        self.status_l = ttk.Label(f,text=tr("Ready"),anchor="w",padding=(8,3))
        self.status_l.pack(side="left",fill="x",expand=True)
        self.net_l = ttk.Label(f,text="",anchor="e",padding=(8,3)); self.net_l.pack(side="right")
    def status(self,m): self.status_l.config(text=m)
    def _build_views(self):
        self.nb = ttk.Notebook(self.root); self.nb.pack(fill="both",expand=True,padx=6,pady=6)
        self.tab_g = ttk.Frame(self.nb); self.nb.add(self.tab_g,text=tr("Gantt"))
        self.gantt = GanttView(self,self.tab_g); self.gantt.pack(fill="both",expand=True)
        self.tab_r = ttk.Frame(self.nb); self.nb.add(self.tab_r,text=tr("Resources"))
        self.resview = ResourcesView(self,self.tab_r); self.resview.pack(fill="both",expand=True)
        self.tab_p = ttk.Frame(self.nb); self.nb.add(self.tab_p,text=tr("Reports"))
        self.repview = ReportsView(self,self.tab_p); self.repview.pack(fill="both",expand=True)
        self.tab_c = ttk.Frame(self.nb); self.nb.add(self.tab_c,text=tr("Calendar"))
        self.calview = CalendarView(self,self.tab_c); self.calview.pack(fill="both",expand=True)
        self.tab_s = ttk.Frame(self.nb); self.nb.add(self.tab_s,text=tr("Settings"))
        self.setview = SettingsView(self,self.tab_s); self.setview.pack(fill="both",expand=True)
    def apply_view(self):
        self.S["view"] = self.view_var.get(); self.gantt.set_view(self.view_var.get()); persist_settings()
    def push_undo(self):
        self.undo_stack.append(json.dumps(self.P)); self.undo_stack = self.undo_stack[-80:]; self.redo_stack.clear()
    def undo(self):
        if not self.undo_stack: self.status(tr("Nothing to undo.")); return
        self.redo_stack.append(json.dumps(self.P))
        self.P = normalize_project(json.loads(self.undo_stack.pop())); self.changed(); self.status(tr("Undo."))
    def redo(self):
        if not self.redo_stack: self.status(tr("Nothing to redo.")); return
        self.undo_stack.append(json.dumps(self.P))
        self.P = normalize_project(json.loads(self.redo_stack.pop())); self.changed(); self.status(tr("Redo."))
    def changed(self, recalc=True):
        if recalc: self.sched = schedule(self.P)
        self.dirty = True; self.refresh_all()
    def refresh_all(self):
        s = self.sched
        self.root.title(f"{APP_NAME} — {self.P['name']}{' *' if self.dirty else ''}")
        self.gantt.refresh(); self.resview.refresh(); self.repview.refresh(); self.calview.refresh()
        self.status(tr("{} tasks · finish {} · {} critical · {} · {}% complete · {} overallocated · {} warnings")
                    .format(f"{len(self.gantt.visible())}/{len(self.P['tasks'])}",dstr(s["finish"]),s["crit_count"],
                            self.money(s["cost"]),f"{s['pct']:.0f}",len(s["over_info"]),len(s["warns"])))
    def schedule_autosave(self):
        if self._closing: return
        self._auto_id = self.root.after(max(10,int(self.S.get("autosave_sec",45)))*1000, self.autosave_tick)
    def autosave_tick(self):
        try:
            if self.dirty:
                self.save_project(quiet=True)
                self.net_l.config(text=tr("Autosaved ")+datetime.now().strftime("%H:%M:%S"))
        except Exception as ex: log("autosave",ex)
        self.schedule_autosave()
    def load_last_or_seed(self):
        p = self.S.get("last_project")
        if p and os.path.exists(p):
            if self.open_path(p,push=False): return
        self.P = normalize_project(seed_demo()); self.path = None; self.sched = schedule(self.P); self.refresh_all()
        self.status(tr("Demo project loaded. File → New from template to start your own."))
    def load_project(self,P,path=None):
        self.P = normalize_project(P); self.path = path; self.sched = schedule(self.P)
        self.gantt.collapsed.clear(); self.gantt._init_done = False; self.dirty = False; self.refresh_all()
    def new_project(self,key):
        if self.dirty and not ask("New project","Discard unsaved changes?"): return
        self.push_undo()
        self.load_project(blank_project() if key=="Blank project" else build_template(key))
        self.status(tr("New project: {}").format(tr(key)))
    def open_project(self):
        fp = filedialog.askopenfilename(filetypes=[("Project files","*.pdesk *.json *.xml *.csv"),("All files","*.*")])
        if fp: self.open_path(fp)
    def open_path(self,fp,push=True):
        try:
            with open(fp,"r",encoding="utf-8-sig",errors="replace") as f: P = sniff_project(f.read())
        except Exception as ex:
            err("Open", tr("Cannot open {}:\n{}").format(os.path.basename(fp),ex)); return False
        if push: self.push_undo()
        self.load_project(P, fp if fp.endswith((".pdesk",".json")) else None)
        rec = self.S.setdefault("recent",[])
        if fp in rec: rec.remove(fp)
        rec.insert(0,fp); self.S["recent"] = rec[:8]; persist_settings(); self.rebuild_recent()
        self.status(tr("Opened {} — {} tasks").format(os.path.basename(fp),len(P["tasks"])))
        return True
    def default_path(self): return os.path.join(DATA_DIR,"projects",f"{self.P['id']}.pdesk")
    def save_project(self,quiet=False):
        if not self.path: self.path = self.default_path()
        save_json(self.path,self.P); self.S["last_project"] = self.path
        rec = self.S.setdefault("recent",[])
        if self.path not in rec: rec.insert(0,self.path); self.S["recent"] = rec[:8]
        persist_settings(); self.rebuild_recent(); self.dirty = False
        self.root.title(f"{APP_NAME} — {self.P['name']}")
        if not quiet:
            t = tr("Saved ")+datetime.now().strftime("%H:%M:%S"); self.status(t); self.net_l.config(text=t)
    def save_as(self):
        fp = filedialog.asksaveasfilename(defaultextension=".pdesk",
             initialfile=self.P["name"].replace(" ","_")+".pdesk",
             filetypes=[("ProjectDesk project","*.pdesk"),("JSON","*.json")])
        if fp: self.path = fp; self.save_project()
    def sel_tasks(self): return [self.sched["by"][u] for u in self.gantt.selected_uids() if u in self.sched["by"]]
    def task_passes(self,t,r,f,q):
        s = self.sched
        if q:
            nm = " ".join(s["byres"][a["res"]]["name"] for a in s["asg_by"].get(t["uid"],[]) if a["res"] in s["byres"])
            if q not in (t["name"]+" "+t.get("notes","")+" "+nm).lower(): return False
        if f=="Critical": return r["crit"] and t["uid"] not in s["summary"]
        if f=="Milestones": return r["span"]==0 and t["uid"] not in s["summary"]
        if f=="Summary tasks": return t["uid"] in s["summary"]
        if f=="Incomplete": return t["pct"]<100
        if f=="Completed": return t["pct"]>=100
        if f=="Overdue": return r["ef"]<s["status_d"] and t["pct"]<100
        if f=="Due in 7 days": return s["status_d"]<=r["ef"]<=s["status_d"]+timedelta(days=7)
        if f=="Overallocated":
            ov = set()
            for i in s["over_info"].values(): ov.update(i["tasks"])
            return t["uid"] in ov
        if f=="Manual": return bool(t.get("manual"))
        if f=="Has notes": return bool(t.get("notes"))
        if f=="Has deadline": return bool(t.get("deadline"))
        return True
    def insert_index(self):
        sel = self.sel_tasks()
        if not sel: return len(self.P["tasks"]),1
        t = sel[-1]; return self.P["tasks"].index(t)+1+len(descendants(self.P,t["uid"])), t["level"]
    def add_task(self):
        i,lv = self.insert_index(); self.push_undo()
        t = mk_task(self.P, bi("New task|Nueva tarea"), self.S.get("default_duration",1), lv)
        self.P["tasks"].insert(i,t); self.changed(); self.gantt.select(t["uid"])
    def add_milestone(self):
        i,lv = self.insert_index(); self.push_undo()
        t = mk_task(self.P, bi("Milestone|Hito"), 0, lv); self.P["tasks"].insert(i,t)
        self.changed(); self.gantt.select(t["uid"])
    def quick_add(self):
        s = self.quick_entry.get().strip()
        if not s: return
        self.push_undo(); wk = len(self.P["workweek"]); idx,lv = self.insert_index()
        dur = self.S.get("default_duration",1)
        m = re.search(r"\b(\d+(?:\.\d+)?)\s*(d|w|days?|weeks?|sem)\b",s,re.I)
        if m:
            dur = float(m.group(1))*(wk if m.group(2).lower().startswith(("w","s")) else 1); s = s.replace(m.group(0)," ")
        pct = 0; m = re.search(r"\bp:(\d+)%?",s)
        if m: pct = min(100,float(m.group(1))); s = s.replace(m.group(0)," ")
        preds = []; m = re.search(r"\b(?:after|despues de|después de)\s+([\d,;\s]+(?:FS|SS|FF|SF|[+-]\d+(?:\.\d+)?d?)*)",s,re.I)
        if m:
            idu = {i:u for u,i in self.sched["id_map"].items()}
            for tok in re.split(r"[;,]",m.group(1)):
                pr = parse_pred_token(tok,idu)
                if pr: preds.append(pr)
            s = s.replace(m.group(0)," ")
        asg = []
        for seg in re.findall(r"@([^@]+)",s):
            um = re.search(r"(\d+(?:\.\d+)?)\s*%?",seg); un = float(um.group(1)) if um else 100
            nm = (seg.replace(um.group(0)," ") if um else seg).strip()
            if not nm: continue
            rr = next((r for r in self.P["resources"] if nm.lower() in r["name"].lower()),None)
            if rr is None:
                rr = mk_res(self.P,nm.title(),"work",0,100,tr("Labor"))
                self.P["resources"].append(rr)
            asg.append((rr,un)); s = s.replace("@"+seg," ")
        ms = "!" in s; s = s.replace("!"," ")
        nm = re.sub(r"\s+"," ",s).strip(" ,;") or bi("New task|Nueva tarea")
        if ms: dur = 0
        t = mk_task(self.P,nm,dur,lv,preds,pct); self.P["tasks"].insert(idx,t)
        for rr,un in asg:
            a = mk_asg(self.P,t["uid"],rr["uid"],un)
            if rr["type"]=="cost": a["cost"] = un; a["units"] = 0
            self.P["assignments"].append(a)
        self.quick_entry.delete(0,"end"); self.changed(); self.gantt.select(t["uid"])
        self.status(tr("Added: {} ({}, {} links, {} resources)").format(nm,dur_str(dur),len(preds),len(asg)))
    def task_block(self,t): return [t]+[self.sched["by"][u] for u in descendants(self.P,t["uid"])]
    def dup_task(self):
        sel = self.sel_tasks()
        if not sel: return
        self.push_undo()
        for t in sel:
            blk = self.task_block(t); idx = self.P["tasks"].index(t)+len(blk); rm = {}; cps = []
            for x in blk:
                cp = json.loads(json.dumps(x)); cp["uid"] = new_uid(self.P); rm[x["uid"]] = cp["uid"]; cps.append(cp)
            for cp in cps: cp["preds"] = [dict(p,uid=rm[p["uid"]]) for p in cp["preds"] if p["uid"] in rm]
            self.P["tasks"][idx:idx] = cps
            for x,cp in zip(blk,cps):
                for a in [a for a in self.P["assignments"] if a["task"]==x["uid"]]:
                    self.P["assignments"].append(mk_asg(self.P,cp["uid"],a["res"],a["units"],a.get("work"),a.get("cost")))
        self.changed()
    def del_task(self):
        sel = self.sel_tasks()
        if not sel: return
        drop = set()
        for t in sel: drop.add(t["uid"]); drop.update(descendants(self.P,t["uid"]))
        if not ask("Delete", tr("Delete {} task(s)? Undo is available.").format(len(drop))): return
        self.push_undo()
        self.P["tasks"] = [t for t in self.P["tasks"] if t["uid"] not in drop]
        for t in self.P["tasks"]: t["preds"] = [p for p in t["preds"] if p["uid"] not in drop]
        self.P["assignments"] = [a for a in self.P["assignments"] if a["task"] not in drop]
        if self.P.get("baseline"):
            self.P["baseline"]["tasks"] = {k:v for k,v in self.P["baseline"]["tasks"].items() if int(k) not in drop}
        self.changed()
    def _shift(self,ts,d):
        for t in ts: t["level"] = max(1,t["level"]+d)
    def indent(self):
        sel = self.sel_tasks()
        if not sel: return
        self.push_undo()
        for t in sel:
            i = self.P["tasks"].index(t)
            if i == 0: continue
            prev = self.P["tasks"][i-1]
            if t["level"] > prev["level"]: continue
            self._shift(self.task_block(t),1)
        self.changed()
    def outdent(self):
        sel = self.sel_tasks()
        if not sel: return
        self.push_undo()
        for t in sel:
            if t["level"] > 1: self._shift(self.task_block(t),-1)
        self.changed()
    def move_task_block(self,su,du,below=True):
        by = {t["uid"]:t for t in self.P["tasks"]}; src,dst = by.get(su),by.get(du)
        if not src or not dst: return
        sb = self.task_block(src)
        if dst in sb: self.status(tr("Cannot drop into its own subtasks.")); return
        db = self.task_block(dst); self.push_undo()
        ts = [t for t in self.P["tasks"] if t not in sb]; di = ts.index(dst)
        at = di+len(db) if below else di
        self._shift(sb,dst["level"]-src["level"]); ts[at:at] = sb; self.P["tasks"] = ts
        self.changed(); self.gantt.select(su); self.status(tr("Moved '{}' to level {}.").format(src["name"],src["level"]))
    def move_dir(self,d):
        sel = self.sel_tasks()
        if not sel: return
        t = sel[0]; ts = self.P["tasks"]; i = ts.index(t); blk = self.task_block(t)
        if d < 0:
            if i == 0: return
            prev = ts[i-1]
            if prev["level"] != t["level"]: self.status(tr("Move within sibling tasks.")); return
            pb = self.task_block(prev); st = i-len(pb); self.push_undo()
            self.P["tasks"] = ts[:st]+blk+pb+ts[i+len(blk):]
        else:
            a = i+len(blk)
            if a >= len(ts): return
            nx = ts[a]
            if nx["level"] != t["level"]: self.status(tr("Move within sibling tasks.")); return
            nb = self.task_block(nx); self.push_undo()
            self.P["tasks"] = ts[:i]+nb+blk+ts[a+len(nb):]
        self.changed(); self.gantt.select(t["uid"])
    def link_sel(self):
        u = self.gantt.selected_uids()
        if len(u) < 2: self.status(tr("Select two or more tasks to link (Ctrl+L).")); return
        order = [t["uid"] for t in self.P["tasks"] if t["uid"] in u]; self.push_undo()
        by = self.sched["by"]; lt = self.S.get("default_link","FS")
        for a,b in zip(order,order[1:]):
            if not any(p["uid"]==a for p in by[b]["preds"]): by[b]["preds"].append({"uid":a,"type":lt,"lag":0})
        self.changed(); self.status(tr("Linked {} tasks ({}).").format(len(order),lt))
    def unlink_sel(self):
        u = set(self.gantt.selected_uids())
        if not u: return
        self.push_undo()
        for t in self.P["tasks"]:
            if t["uid"] in u:
                t["preds"] = [] if len(u)==1 else [p for p in t["preds"] if p["uid"] not in u]
        self.changed(); self.status(tr("Links removed."))
    def task_info(self):
        sel = self.sel_tasks()
        if not sel: self.status(tr("Select a task first.")); return
        d = TaskDialog(self,sel[0]); self.root.wait_window(d)
        if d.result: self.push_undo(); self.changed()
    def quick_pct(self,v):
        sel = self.sel_tasks()
        if not sel: return
        self.push_undo()
        for t in sel:
            t["pct"] = float(v); r = self.sched["tasks"][t["uid"]]
            if v>0 and not t.get("actual_start"): t["actual_start"] = r["es"].isoformat()
            if v>=100 and not t.get("actual_finish"): t["actual_finish"] = TODAY()
            if v==0: t["actual_start"] = t["actual_finish"] = None
        self.changed()
    def update_progress(self):
        sel = self.sel_tasks()
        if not sel: self.status(tr("Select tasks to update.")); return
        d = ProgressDialog(self,sel); self.root.wait_window(d)
        if not d.result: return
        self.push_undo()
        for t in sel:
            r = self.sched["tasks"][t["uid"]]; t["pct"] = float(d.result["pct"])
            if t["pct"]>0: t["actual_start"] = d.result["ast"] or t.get("actual_start") or r["es"].isoformat()
            else: t["actual_start"] = t["actual_finish"] = None
            t["actual_finish"] = (d.result["af"] or t.get("actual_finish") or TODAY()) if t["pct"]>=100 else None
        self.changed()
    def set_baseline_cmd(self):
        if self.P.get("baseline") and not ask("Set baseline","A baseline exists. Overwrite it with the current schedule?"): return
        self.push_undo(); set_baseline(self.P,self.sched); self.changed(); self.status(tr("Baseline set for the entire project."))
    def clear_baseline(self):
        if not self.P.get("baseline"): return
        if not ask("Clear baseline","Remove the saved baseline?"): return
        self.push_undo(); self.P["baseline"] = None; self.changed()
    def level(self):
        w = bool(self.S.get("level_within_float",True))
        if not ask("Level resources", tr("Delay lower-priority tasks to resolve overallocations.\nOnly tasks with float: {}.\n\nProceed? (Undo available)").format(tr("yes") if w else tr("no"))): return
        self.push_undo(); moved,unres = level_resources(self.P,w); self.changed()
        m = tr("Leveling finished: {} task(s) delayed.").format(len(moved))
        if unres:
            m += tr("\nUnresolved: {} (all conflicting tasks are critical/manual).").format(
                ", ".join(self.sched["byres"][u]["name"] for u in unres if u in self.sched["byres"]))
        info("Level resources", m)
    def clear_level(self):
        self.push_undo(); n = 0
        for t in self.P["tasks"]:
            if t.get("level_floor"): t["level_floor"] = None; n += 1
        self.changed(); self.status(tr("Leveling cleared on {} task(s).").format(n))
    def project_info(self):
        d = ProjectInfoDialog(self); self.root.wait_window(d)
        if d.result: self.push_undo(); self.P.update(d.result); self.changed()
    def set_status_date(self):
        v = simpledialog.askstring(tr("Status date…").rstrip("…"),tr("Date (YYYY-MM-DD or DD/MM/YYYY):"),
                                   initialvalue=self.P.get("status_date",TODAY()),parent=self.root)
        d = dparse(v or "")
        if d: self.push_undo(); self.P["status_date"] = d.isoformat(); self.changed()
    def expand_all(self): self.gantt.collapsed.clear(); self.gantt.refresh()
    def collapse_all(self): self.gantt.collapsed = set(self.sched["summary"]); self.gantt.refresh()
    def sort_by(self,key):
        s = self.sched
        def kf(t):
            r = s["tasks"][t["uid"]]
            return {"name":t["name"].lower(),"start":r["es_i"],"duration":-r["dur_f"],
                    "cost":-r["cost"],"pct":-t["pct"]}.get(key,0)
        self.push_undo()
        def rec(items):
            g = []; i = 0
            while i < len(items):
                t = items[i]; j = i+1
                while j < len(items) and items[j]["level"] > t["level"]: j += 1
                g.append((t,rec(items[i+1:j]))); i = j
            g.sort(key=lambda x: kf(x[0])); out = []
            for t,ch in g: out.append(t); out.extend(ch)
            return out
        self.P["tasks"] = rec(self.P["tasks"]); self.changed(); self.status(tr("Sorted by {} (within outline).").format(tr(key)))
    def copy_sel(self):
        sel = self.sel_tasks()
        if not sel: return
        u = {t["uid"] for t in sel}
        tops = [t for t in sel if self.sched["parent"].get(t["uid"]) not in u]
        blocks = []; cov = set()
        for t in tops:
            blk = self.task_block(t)
            if any(x["uid"] in cov for x in blk): continue
            cov.update(x["uid"] for x in blk); bu = {x["uid"] for x in blk}
            ru = {a["res"] for a in self.P["assignments"] if a["task"] in bu}
            blocks.append({"tasks":blk,"assignments":[a for a in self.P["assignments"] if a["task"] in bu],
                           "resources":[r for r in self.P["resources"] if r["uid"] in ru]})
        self.root.clipboard_clear(); self.root.clipboard_append("PDESK1:"+json.dumps(blocks))
        self.status(tr("Copied {} task(s).").format(len(cov)))
    def paste_clip(self):
        try: txt = self.root.clipboard_get()
        except Exception: return
        if not txt.startswith("PDESK1:"):
            try:
                P = import_csv(txt); self.push_undo(); idx,lv = self.insert_index()
                for t in P["tasks"]: t["uid"] = new_uid(self.P)
                self.P["tasks"][idx:idx] = P["tasks"]; self.changed()
                self.status(tr("Pasted {} tasks from text.").format(len(P["tasks"])))
            except Exception: self.status(tr("Clipboard has no tasks."))
            return
        try: blocks = json.loads(txt[7:])
        except Exception: self.status(tr("Clipboard data invalid.")); return
        self.push_undo(); idx,lv = self.insert_index()
        base = blocks[0]["tasks"][0]["level"] if blocks and blocks[0]["tasks"] else 1
        delta = lv-base; new = []
        for b in blocks:
            rm = {}; rr = {}
            for r in b["resources"]:
                ex = next((x for x in self.P["resources"] if x["name"]==r["name"] and x["type"]==r["type"]),None)
                if ex: rr[r["uid"]] = ex["uid"]
                else:
                    cp = dict(r); cp["uid"] = new_uid(self.P); rr[r["uid"]] = cp["uid"]; self.P["resources"].append(cp)
            st = len(new)
            for t in b["tasks"]:
                cp = json.loads(json.dumps(t)); cp["uid"] = new_uid(self.P)
                cp["level"] = max(1,cp["level"]+delta); rm[t["uid"]] = cp["uid"]; new.append(cp)
            for cp in new[st:]: cp["preds"] = [dict(p,uid=rm[p["uid"]]) for p in cp["preds"] if p["uid"] in rm]
            for a in b["assignments"]:
                if a["task"] in rm and a["res"] in rr:
                    self.P["assignments"].append(mk_asg(self.P,rm[a["task"]],rr[a["res"]],a["units"],a.get("work"),a.get("cost")))
        self.P["tasks"][idx:idx] = new; self.changed(); self.status(tr("Pasted {} task(s).").format(len(new)))
    def import_csv_file(self):
        fp = filedialog.askopenfilename(filetypes=[("CSV","*.csv *.txt"),("All","*.*")])
        if not fp: return
        try:
            with open(fp,"r",encoding="utf-8-sig",errors="replace") as f: P = import_csv(f.read())
            self.push_undo(); self.load_project(P); self.status(tr("Imported {} tasks from CSV.").format(len(P["tasks"])))
        except Exception as ex: err("Import CSV",str(ex))
    def import_xml_file(self):
        fp = filedialog.askopenfilename(filetypes=[("MS Project XML","*.xml"),("All","*.*")])
        if not fp: return
        try:
            with open(fp,"r",encoding="utf-8-sig",errors="replace") as f: P = import_xml(f.read())
            self.push_undo(); self.load_project(P)
            self.status(tr("Imported {} tasks from MS Project XML.").format(len(P["tasks"])))
        except Exception as ex: err("Import XML",str(ex))
    def import_qto_file(self):
        fp = filedialog.askopenfilename(filetypes=[("QTO project","*.json"),("All","*.*")])
        if not fp: return
        d = QTOSeqDialog(self); self.root.wait_window(d)
        if not d.result: return
        try:
            with open(fp,"r",encoding="utf-8-sig",errors="replace") as f: P,n = import_qto(f.read(), d.result=="seq")
            self.push_undo(); self.load_project(P)
            self.status(tr("Imported {} tasks from QTO ({} chapters).").format(len(P["tasks"]),n))
        except Exception as ex: err("QTO import",str(ex))
    def import_url(self):
        u = simpledialog.askstring(tr("Import from URL"),tr("URL of a project file (JSON, MS Project XML or CSV):"),
                                   initialvalue="https://",parent=self.root)
        if u and u.startswith("http"): self.start_job("url_import",url=u)
    def export_csv_file(self):
        fp = filedialog.asksaveasfilename(defaultextension=".csv",initialfile="tasks.csv",filetypes=[("CSV","*.csv")])
        if not fp: return
        try: export_csv(self.P,fp); self.status(tr("CSV exported: ")+fp)
        except Exception as ex: err("Export CSV",str(ex))
    def export_xml_file(self):
        fp = filedialog.asksaveasfilename(defaultextension=".xml",initialfile="project.xml",
                                          filetypes=[("MS Project XML","*.xml")])
        if not fp: return
        try: export_xml(self.P,fp); self.status(tr("MS Project XML exported: ")+fp)
        except Exception as ex: err("Export XML",str(ex))
    def export_pdf(self):
        d = PDFDialog(self); self.root.wait_window(d)
        if not d.result: return
        self.S["pdf"] = d.result; persist_settings()
        fp = filedialog.asksaveasfilename(defaultextension=".pdf",initialfile=self.P["name"].replace(" ","_")+".pdf",
                                          filetypes=[("PDF","*.pdf")])
        if not fp: return
        try:
            e = build_pdf(self.P,fp,d.result,self.money)
            self.status(tr("PDF exported ({}): {}").format(e,fp))
            info("PDF", tr("PDF written with {} engine:\n{}").format(e,fp))
        except Exception as ex:
            log("pdf",traceback.format_exc()); err("Export PDF",str(ex))
    def post_webhook(self):
        u = simpledialog.askstring(tr("POST to webhook"),tr("The full project JSON will be POSTed to this URL:"),
                                   initialvalue="https://",parent=self.root)
        if u and u.startswith("http"): self.start_job("post",url=u)
    def backup(self):
        fp = filedialog.asksaveasfilename(defaultextension=".zip",
             initialfile=f"projectdesk_backup_{datetime.now():%Y%m%d_%H%M%S}.zip",filetypes=[("ZIP","*.zip")])
        if not fp: return
        try:
            self.save_project(quiet=True)
            with zipfile.ZipFile(fp,"w",zipfile.ZIP_DEFLATED) as z:
                sp = os.path.join(DATA_DIR,"settings.json")
                if os.path.exists(sp): z.write(sp,"settings.json")
                pd = os.path.join(DATA_DIR,"projects")
                for fn in os.listdir(pd):
                    if fn.endswith((".pdesk",".json")): z.write(os.path.join(pd,fn),"projects/"+fn)
            self.status(tr("Backup created: ")+fp)
        except Exception as ex: err("Backup",str(ex))
    def restore(self):
        fp = filedialog.askopenfilename(filetypes=[("ZIP","*.zip")])
        if not fp: return
        if not ask("Restore","Replace settings and projects from this backup?"): return
        try:
            with zipfile.ZipFile(fp) as z:
                for n in z.namelist():
                    if ".." in n or n.startswith(("/","\\")): continue
                    if n=="settings.json" or (n.startswith("projects/") and n.endswith((".pdesk",".json"))):
                        dst = os.path.join(DATA_DIR,n.replace("/",os.sep))
                        os.makedirs(os.path.dirname(dst),exist_ok=True)
                        with open(dst,"wb") as f: f.write(z.read(n))
            load_settings(); self.S = SETTINGS; self.set_lang(LANG)
            self.undo_stack.clear(); self.redo_stack.clear(); self.load_last_or_seed()
            self.status(tr("Backup restored."))
        except Exception as ex: err("Restore",str(ex))
    def open_data_folder(self):
        try:
            if sys.platform.startswith("win"): os.startfile(DATA_DIR)
            else:
                import subprocess
                subprocess.Popen(["open" if sys.platform=="darwin" else "xdg-open", DATA_DIR])
        except Exception: info("Data folder",DATA_DIR)
    def net_log(self,m):
        line = f"[{datetime.now():%H:%M:%S}] {m}"; log(line)
        try:
            w = self.calview.netlog; w.configure(state="normal"); w.insert("end",line+"\n"); w.see("end")
            w.configure(state="disabled")
        except Exception: pass
    def start_job(self,kind,silent=False,**kw):
        if self.job_kind:
            if not silent: info("Network","A network job is already running.")
            return
        if kind == "post": kw["payload"] = json.dumps(self.P)
        self.job_kind = kind; self.net_l.config(text=tr("Network: {}…").format(kind))
        if not silent: self.net_log(f"{kind}…")
        def work():
            q = self.netq
            try:
                if kind == "fx":
                    c = cache_get("fx",6*3600)
                    if c: q.put(("fx",c,"cache")); return
                    rates = None; src = None
                    try:
                        t,_ = http_get("https://open.er-api.com/v6/latest/USD"); d = json.loads(t)
                        if d.get("result")=="success":
                            rates = {k:float(v) for k,v in d["rates"].items()}; src = "open.er-api.com"
                    except Exception as ex: q.put(("log",f"er-api: {type(ex).__name__}"))
                    if rates is None:
                        t,_ = http_get("https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@latest/v1/currencies/usd.json")
                        rates = {k.upper():float(v) for k,v in json.loads(t)["usd"].items()}; src = "currency-api (jsDelivr)"
                    d = {"rates":rates,"date":TODAY(),"source":src}; cache_set("fx",d); q.put(("fx",d,src))
                elif kind == "countries":
                    c = cache_get("countries",30*86400)
                    if c: q.put(("countries",c,"cache")); return
                    t,_ = http_get("https://date.nager.at/api/v3/AvailableCountries")
                    it = sorted([(x["countryCode"],x["name"]) for x in json.loads(t)],key=lambda x: x[1])
                    cache_set("countries",it); q.put(("countries",it,"date.nager.at"))
                elif kind == "holidays":
                    out = []
                    for y in kw["years"]:
                        k = f"hol_{kw['country']}_{y}"; c = cache_get(k,30*86400)
                        if c is None:
                            t,_ = http_get(f"https://date.nager.at/api/v3/PublicHolidays/{y}/{kw['country']}")
                            c = [{"date":h["date"],"name":h.get("localName") or h.get("name",""),
                                  "src":f"date.nager.at ({kw['country']})"} for h in json.loads(t)]
                            cache_set(k,c); q.put(("log",f"{kw['country']} {y}: {len(c)}"))
                        else: q.put(("log",f"{kw['country']} {y}: cache ({len(c)})"))
                        out.extend(c)
                    q.put(("holidays",out))
                elif kind == "url_import":
                    t,_ = http_get(kw["url"],timeout=15); q.put(("import",t,kw["url"]))
                elif kind == "post":
                    _,code = http_get(kw["url"],timeout=15,data=kw["payload"].encode("utf-8"),ctype="application/json")
                    q.put(("posted",code,kw["url"]))
            except Exception as ex: q.put(("error",kind,f"{type(ex).__name__}: {ex}"))
            finally: q.put(("done",kind))
        threading.Thread(target=work,daemon=True).start()
    def net_poll(self):
        if self._closing: return
        try:
            while True:
                m = self.netq.get_nowait()
                try: self._net(m)
                except Exception: log("net handler",traceback.format_exc())
        except queue.Empty: pass
        self.root.after(150,self.net_poll)
    def _net(self,m):
        k = m[0]
        if k == "log": self.net_log(m[1])
        elif k == "done": self.job_kind = None; self.net_l.config(text="")
        elif k == "error":
            self.net_log(f"{m[1]} — {m[2]}")
            if m[1] != "fx":
                messagebox.showwarning(tr("Network"),tr("{} failed:\n{}\nCached/built-in data remains in use.").format(m[1],m[2]))
        elif k == "fx":
            self.S["fx"] = m[1]; persist_settings(); self.setview.refresh(); self.changed(recalc=False)
            self.net_log(f"FX {m[2]}: 1 USD = {m[1]['rates'].get('HNL',0):.4f} HNL")
        elif k == "countries":
            self.calview.set_countries(m[1]); self.net_log(f"{len(m[1])} countries ({m[2]})")
        elif k == "holidays":
            self.push_undo(); hol = {h["date"]:h for h in self.P["holidays"]}; add = 0
            for h in m[1]:
                if h["date"] not in hol: add += 1
                hol[h["date"]] = h
            self.P["holidays"] = sorted(hol.values(),key=lambda x: x["date"]); self.changed()
            self.net_log(f"+{add} holidays"); self.status(tr("{} holidays added to the calendar.").format(add))
        elif k == "import":
            try:
                P = sniff_project(m[1])
                if ask("Import from URL", tr("Replace current project with '{}' ({} tasks)?").format(P["name"],len(P["tasks"]))):
                    self.push_undo(); self.load_project(P); self.net_log(f"imported {m[2]}")
            except Exception as ex: err("Import from URL", tr("Not a recognized project file:\n{}").format(ex))
        elif k == "posted":
            self.net_log(f"POST {m[2]} → HTTP {m[1]}"); self.status(tr("Project POSTed (HTTP {}).").format(m[1]))
    def help_quick(self):
        info("Quick-add syntax", bi(
 "Type a task and press Enter:\n\n  Excavate footings 4d after 3,5FS+2d @Mason 200% @Excavator p:30\n\n"
 "  4d / 2w        duration (days / working weeks)\n  after 3,5SS+2  predecessors by row ID, type FS/SS/FF/SF, lag ±days\n"
 "  @Name 150%     crew size % or material quantity (resource created if missing)\n"
 "  p:30           percent complete\n  !              milestone\n\n"
 "Everything else becomes the task name. Templates: File → New from template.|"+
 "Escriba una tarea y presione Enter:\n\n  Excavar zapatas 4d después de 3,5FS+2d @Albañil 200% @Retroexcavadora p:30\n\n"
 "  4d / 2sem      duración (días / semanas laborales)\n  después de 3,5SS+2  predecesoras por ID de fila, tipo FS/SS/FF/SF, desfase ±días\n"
 "  @Nombre 150%   cuadrilla en % o cantidad de material (se crea el recurso si no existe)\n"
 "  p:30           porcentaje de avance\n  !              hito\n\n"
 "Lo demás será el nombre de la tarea. Plantillas: Archivo → Nuevo desde plantilla."))
    def help_keys(self):
        info("Shortcuts & calculation notes", bi(
 "Ctrl+N/O/S new/open/save · Ctrl+Z/Y undo/redo · Ins new task · Del delete · Enter/F2 information\n"
 "Alt+←/→ outdent/indent · Alt+↑/↓ move · Ctrl+L/U link/unlink · Ctrl+C/V copy/paste tasks\n"
 "Ctrl+F search · F5 recalculate · Ctrl+wheel zoom\n"
 "Drag bar = move (sets start constraint); drag edges = duration; Shift-drag bar→bar = link;\n"
 "drag table rows = reorder/reparent.\n\n"
 "CPM forward/backward pass over the working calendar (weekends, holidays, hours/day).\n"
 "Finish dates are inclusive; FS successors of milestones start the same day; lag is in working days.\n"
 "Critical = total float ≤ threshold. EV/AC default to cost × % complete unless actuals are entered.\n"
 "Crew rates = jornal ÷ 8 h; equipment day rental ÷ 8 h. Materials are total quantities per task.\n"
 "QTO import: duration = quantity ÷ crew daily output (rendimiento).|"+
 "Ctrl+N/O/S nuevo/abrir/guardar · Ctrl+Z/Y deshacer/rehacer · Ins nueva tarea · Supr eliminar · Enter/F2 información\n"
 "Alt+←/→ quitar/sangrar · Alt+↑/↓ mover · Ctrl+L/U vincular/desvincular · Ctrl+C/V copiar/pegar tareas\n"
 "Ctrl+F buscar · F5 recalcular · Ctrl+rueda zoom\n"
 "Arrastrar barra = mover (fija restricción de inicio); bordes = duración; Shift+arrastrar barra→barra = vincular;\n"
 "arrastrar filas = reordenar/cambiar nivel.\n\n"
 "CPM con pasada hacia adelante y atrás sobre el calendario laboral (fines de semana, feriados, horas/día).\n"
 "Fechas de fin inclusivas; el sucesor FS de un hito inicia el mismo día; el desfase es en días laborales.\n"
 "Crítica = holgura total ≤ umbral. VG/CR por defecto = costo × % avance salvo que se registren reales.\n"
 "Tarifas de cuadrilla = jornal ÷ 8 h; alquiler de equipo por día ÷ 8 h. Materiales = cantidad total por tarea.\n"
 "Importación QTO: duración = cantidad ÷ rendimiento diario de la cuadrilla."))
    def about(self):
        info("About", f"{APP_NAME} {VERSION}\n\n" + bi(
 "Construction scheduling · crews & materials · baselines · earned value\nMS Project XML / CSV / QTO interop · PDF · network calendars & FX|"
 "Cronograma de construcción · cuadrillas y materiales · líneas base · valor ganado\nInteroperabilidad MS Project XML / CSV / QTO · PDF · calendarios y TC en red")
 + f"\n\n{DATA_DIR}\n{len(TEMPLATES)} " + bi("construction templates|plantillas de construcción")
 + "\npyinstaller --onefile --noconsole --name ProjectDesk projectdesk.py")
    def tk_error(self,exc,val,tb):
        log("Tk error:","".join(traceback.format_exception(exc,val,tb)))
        try:
            if self.dirty: self.save_project(quiet=True)
        except Exception: pass
        err("Unexpected error", tr("{}: {}\n\nThe event was logged to projectdesk.log. Your work has been autosaved.")
            .format(exc.__name__,val))
    def on_close(self):
        self._closing = True
        try:
            if self._auto_id: self.root.after_cancel(self._auto_id)
            self.save_project(quiet=True); persist_settings()
        except Exception: pass
        self.root.destroy()

# ------------------------------------------------------------------ entry
def main():
    global DATA_DIR, LOG, LANG
    ap = argparse.ArgumentParser(description=f"{APP_NAME} {VERSION}")
    ap.add_argument("--data-dir",default=None); ap.add_argument("--lang",choices=["en","es"],default=None)
    ap.add_argument("--version",action="store_true"); ap.add_argument("file",nargs="?",default=None)
    a = ap.parse_args()
    if a.version:
        try: print(f"{APP_NAME} {VERSION}")
        except Exception: pass
        return
    DATA_DIR = resolve_data_dir(a.data_dir)
    try:
        LOG = logging.getLogger("projectdesk"); LOG.setLevel(logging.INFO)
        fh = logging.FileHandler(os.path.join(DATA_DIR,"projectdesk.log"),encoding="utf-8")
        fh.setFormatter(logging.Formatter("%(asctime)s %(message)s")); LOG.addHandler(fh)
    except Exception: LOG = None
    load_settings()
    if a.lang: LANG = a.lang; SETTINGS["lang"] = a.lang
    try:
        import ctypes; ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception: pass
    def hook(t,v,tb):
        log("fatal:","".join(traceback.format_exception(t,v,tb))); sys.__excepthook__(t,v,tb)
    sys.excepthook = hook
    root = tk.Tk(); app = App(root)
    if a.file and os.path.exists(a.file): app.open_path(os.path.abspath(a.file))
    root.mainloop()

if __name__ == "__main__":
    main()
