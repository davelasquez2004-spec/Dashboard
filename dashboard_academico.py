# -*- coding: utf-8 -*-
"""
Dashboard de Seguimiento Académico UCC  (v3 – flujo guiado)
===========================================================
Instalación:
    pip install streamlit pandas plotly openpyxl reportlab
Ejecución:
    streamlit run dashboard_academico.py

Flujo: 1) modalidad -> 2) ciclo -> 3) programa -> informe.

Lógica de cumplimiento (según la Lista de seguimiento):
- Hay 3 revisiones (Fase 1, 2 y 3) y CADA UNA vale 100 %.
- El cumplimiento acumulado es el PROMEDIO de las fases ya revisadas del aula
  (ej.: F1 = 100 % y F2 = 50 %  ->  75 %).
- Cada criterio pertenece a una fase (M1 -> F1, M2 -> F2, M3 -> F3). "Calificó/Retroalimentó Mx":
  en VIRTUAL se evalúa en la misma fase x; en EXTENDIDA, en la fase siguiente (salvo M3).
- Una fase está REVISADA en un aula si tiene criterios diligenciados; una fase sin revisar
  no cuenta como 0 %.
- Tema claro: el script crea .streamlit/config.toml si no existe (reinicie la app la primera vez).
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import http.cookiejar
import os
import re
import time
import unicodedata
import urllib.error
import urllib.request
import warnings
import zipfile
from datetime import datetime
from io import BytesIO
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

TEMA_CLARO = """[theme]
base = "light"
primaryColor = "#5f8f1f"
backgroundColor = "#ffffff"
secondaryBackgroundColor = "#f1f5f9"
textColor = "#1f2937"
"""
TEMA_ANTERIOR = """[theme]
base = "light"
primaryColor = "#1d4ed8"
backgroundColor = "#ffffff"
secondaryBackgroundColor = "#f1f5f9"
textColor = "#1f2937"
"""
try:  # tema claro institucional (se aplica al reiniciar la app)
    _cfg = Path.cwd() / ".streamlit" / "config.toml"
    if not _cfg.exists() or _cfg.read_text(encoding="utf-8") == TEMA_ANTERIOR:
        _cfg.parent.mkdir(exist_ok=True)
        _cfg.write_text(TEMA_CLARO, encoding="utf-8")
except Exception:
    pass

st.set_page_config(page_title="Seguimiento Académico UCC", page_icon="🎓",
                   layout="wide", initial_sidebar_state="expanded")

# ----------------------------------------------------------------------------
# Configuración
# ----------------------------------------------------------------------------
# Fuente principal: enlace de SharePoint "Cualquier persona con el vínculo · Puede ver". El dashboard lo
# descarga solo y lo refresca cada 5 minutos, sin subir nada. Se puede reemplazar sin tocar el código con
# st.secrets["excel_url"] (.streamlit/secrets.toml) o con la variable de entorno DASHBOARD_EXCEL_URL.
ENLACE_SHAREPOINT = ("https://ucceduco-my.sharepoint.com/:x:/g/personal/campusvirtual_bog_ucc_edu_co/"
                     "cQrozCZpgt3iQapzRaNVLDQxEgUD5wlwErZwMWQoHCfZffDhqg")
MINUTOS_CACHE = 5
# Respaldo: archivo en la carpeta de SharePoint/OneDrive SINCRONIZADA en este computador (se lee solo, sin subirlo).
# Se puede cambiar sin editar el código con la variable de entorno DASHBOARD_EXCEL_RUTA.
RUTA_EXCEL = (r"C:\Users\elearning.bog\Universidad Cooperativa de Colombia"
              r"\E-learning Bogotá - Lista de seguimiento\Lista de seguimiento VF.xlsm")
ARCHIVO_POR_DEFECTO = "seguimiento_academico.xlsx"   # respaldo local junto al script (opcional)
TODOS = "Todos los programas"
PROGRAMAS = {  # Org Acad (sin el prefijo 01) -> nombre del programa
    "ADC": "Administración de Empresas", "CBASICAS": "Ciencias Básicas", "CIC": "Comercio Internacional",
    "COC": "Contaduría", "COV": "Contaduría Virtual", "CSC": "Comunicación Social", "DRC": "Derecho",
    "DRV": "Derecho Virtual", "ECC": "Economía", "IAC": "Ingeniería Ambiental", "IEC": "Ingeniería Electrónica",
    "IEV": "Ingeniería Electrónica Virtual", "IIC": "Ingeniería Industrial", "IIV": "Ingeniería Industrial Virtual",
    "IIF": "Ingeniería Industrial Funza", "ISC": "Ingeniería de Sistemas", "ISV": "Ingeniería de Sistemas Virtual",
    "ISF": "Ingeniería de Sistemas Funza", "ITC": "Ingeniería de Telecomunicaciones", "MCC": "Mercadeo",
    "MRC": "Mercadeo por Competencias", "ODC": "Odontología", "PSC": "Psicología",
    "TAC": "Tecnología en Control y Automatización Industrial",
    "TIC": "Tecnología en Desarrollo y Administración de Aplicaciones Informáticas",
}
NOMBRES_MOD = {"Extendida": "Aulas extendidas (presenciales)", "Virtual": "Aulas virtuales"}
COLORES_ESTADO = {"Si": "#16a34a", "Incompleto": "#f59e0b", "No": "#dc2626"}
MAPA_ESTADO = {"si": "Si", "s": "Si", "no": "No", "incompleto": "Incompleto",
               "incompleta": "Incompleto", "parcial": "Incompleto", "intermedio": "Incompleto"}
ALIAS = {  # nombres normalizados (minúsculas, sin tildes); coincidencia exacta
    "id": ["id curso", "id del curso", "nrc", "crn"],
    "curso": ["descripcion", "nombre del curso", "nombre curso", "curso", "materia", "asignatura"],
    "profesor": ["nombre completo", "nombre del profesor", "nombre profesor", "profesor", "docente"],
    "programa": ["org acad", "organizacion academica", "programa academico", "programa", "facultad", "escuela"],
    "seccion": ["seccion", "grupo"],
    "asignacion": ["asignacion profesor", "asignacion"],
}
# Niveles de cumplimiento (cada aula cae en uno solo). clave -> (icono, título, color)
NIVELES = {  # clave -> (icono, título, color de acento, color de fondo)
    "completas": ("✅", "Aulas completas", "#15803d", "#f0fdf4"),
    "avance": ("🟡", "Aulas en avance", "#d97706", "#fffbeb"),
    "criticas": ("🔴", "Aulas críticas", "#dc2626", "#fef2f2"),
    "vacias": ("⚫", "Aulas vacías", "#64748b", "#f1f5f9"),
}
TXT_NIVEL = {"completas": "Completa (100%)", "avance": "En avance (50% a 99%)",
             "criticas": "Crítica (menos de 50%)", "vacias": "Vacía (0%)"}
# Nombres claros para las columnas de las tablas
COL = {"Profesor": "Profesor", "Curso": "Curso", "Seccion": "Sección", "Programa": "Programa",
       "Ciclo": "Ciclo", "Modalidad": "Modalidad", "ID_Curso": "ID del curso",
       "Cumplimiento": "Cumplimiento (%)", "Pendientes": "Qué falta por corregir",
       "Criterios_No": "Criterios NO cumplidos (cantidad)",
       "Criterios_Inc": "Criterios incompletos (cantidad)",
       "Observacion": "Observación del revisor", "Ultima_Revision": "Fecha de última revisión",
       "Hasta fase": "Revisada hasta la fase", "Acum_100": "Promedio de las fases revisadas (%)",
       "Nivel_txt": "Nivel de cumplimiento"}

CSS = """
<style>
@keyframes fadeUp {from {opacity:0; transform:translateY(14px);} to {opacity:1; transform:none;}}
.hero {background:linear-gradient(120deg,#1e3a8a,#2563eb); padding:1.6rem 2rem; border-radius:18px;
       margin-bottom:1.2rem; animation:fadeUp .6s ease; box-shadow:0 4px 14px rgba(30,58,138,.25);}
.hero h1 {margin:0; font-size:1.9rem; color:#ffffff !important;}
.hero p {margin:.4rem 0 0; color:#dbeafe !important; font-size:1.05rem;}
.kpi {background:var(--bg); border:1px solid rgba(15,23,42,.08); border-top:6px solid var(--c);
      border-radius:16px; padding:1rem 1.2rem; box-shadow:0 2px 10px rgba(15,23,42,.08);
      animation:fadeUp .6s ease; min-height:190px;}
.kpi.act {box-shadow:0 0 0 3px var(--c), 0 6px 16px rgba(15,23,42,.18);}
.kpi-t {font-size:1.05rem; font-weight:700; color:#111827 !important;}
.kpi-d {font-size:.82rem; color:#4b5563 !important; min-height:2.4em;}
.kpi-v {font-size:2.6rem; font-weight:800; line-height:1.2;}
.kpi-s {font-size:.8rem; color:#6b7280 !important;}
.pill {display:inline-block; padding:.3rem .8rem; margin:.15rem .3rem .15rem 0; border-radius:999px;
       background:#eff6ff; border:1px solid #bfdbfe; color:#1e293b !important; font-size:.9rem;}
[data-testid="stFileUploader"] section {border:2px dashed #2563eb; border-radius:14px;
      background:rgba(37,99,235,.05);}
.block-container {padding-top:1.6rem;}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

CSS_EXTRA = """
<style>
:root {--verde:#5f8f1f; --verde-osc:#4a7516; --lima:#bed630; --verde-cl:#eef6d8; --verde-borde:#c5db8a;}
.hero {display:flex; align-items:center; justify-content:space-between; gap:1.2rem; flex-wrap:wrap;
       background:linear-gradient(120deg,#0b2a43 0%,#0e5d7a 100%); border-bottom:5px solid var(--lima);
       padding:1.3rem 2rem; border-radius:18px; margin-bottom:1.2rem; box-shadow:0 4px 14px rgba(11,42,67,.25);}
.hero h1 {margin:0; font-size:1.6rem; color:#ffffff !important;}
.hero p {margin:.35rem 0 0; color:#d6e9f2 !important; font-size:1rem;}
.hero > div:first-child {flex:1 1 55%; min-width:280px;}
.hero-logos {display:flex; align-items:center; gap:.8rem; background:#ffffff; border-radius:14px; padding:.45rem .9rem; flex:none;}
.paso {display:flex; align-items:center; gap:.7rem; font-size:1.2rem; font-weight:700; margin:1.3rem 0 .5rem;}
.paso .n {background:var(--verde); color:#fff; border-radius:50%; width:2rem; height:2rem; font-size:1rem;
          display:flex; align-items:center; justify-content:center; flex:none;}
/* Opciones (radio) como cajas verdes; la elegida se oscurece (versión nueva y antigua de Streamlit) */
[data-testid="stRadioGroup"], [data-testid="stRadio"] [role="radiogroup"] {gap:.6rem !important; flex-wrap:wrap;}
[data-testid="stRadioOption"], label[data-baseweb="radio"] {background:var(--verde-cl); border:1.5px solid var(--verde-borde);
      border-radius:12px; padding:.65rem 1.2rem; margin:0 !important; cursor:pointer; transition:all .15s ease;}
[data-testid="stRadioOption"] > div > div:first-child, label[data-baseweb="radio"] > div:first-child {display:none !important;}
[data-testid="stRadioOption"]:hover, label[data-baseweb="radio"]:hover {background:#e0eeb8; border-color:var(--verde);}
[data-testid="stRadioOption"][data-selected="true"], label[data-baseweb="radio"]:has(input:checked) {
      background:var(--verde); border-color:var(--verde-osc); box-shadow:0 3px 10px rgba(74,117,22,.35);}
[data-testid="stRadioOption"][data-selected="true"] *, label[data-baseweb="radio"]:has(input:checked) * {
      color:#ffffff !important; font-weight:700;}
/* Listas desplegables */
[data-baseweb="select"] > div, [data-baseweb="select"] > div > div {background:#f6faea !important;}
[data-baseweb="select"] > div {border:1.5px solid var(--verde-borde) !important; border-radius:12px !important;
      min-height:2.8rem;}
[data-baseweb="select"] > div:hover, [data-baseweb="select"] > div:focus-within {border-color:var(--verde) !important;
      box-shadow:0 0 0 3px rgba(95,143,31,.18);}
[data-baseweb="tag"] {background:var(--verde) !important;} [data-baseweb="tag"] * {color:#fff !important;}
li[role="option"]:hover, li[aria-selected="true"] {background:var(--verde-cl) !important;}
/* Botones y pestañas */
.stButton > button[kind="primary"] {background:var(--verde); border-color:var(--verde); color:#fff; border-radius:10px;}
.stButton > button[kind="primary"]:hover {background:var(--verde-osc); border-color:var(--verde-osc);}
.stButton > button[kind="secondary"], .stDownloadButton > button {border:1.5px solid var(--verde); color:var(--verde-osc);
      border-radius:10px; background:#fff;}
.stButton > button[kind="secondary"]:hover, .stDownloadButton > button:hover {background:var(--verde-cl); border-color:var(--verde-osc);}
button[role="tab"][aria-selected="true"], button[role="tab"][aria-selected="true"] p {color:var(--verde-osc) !important; font-weight:700;}
[data-baseweb="tab-highlight"] {background:var(--verde) !important;}
</style>
"""
st.markdown(CSS_EXTRA, unsafe_allow_html=True)


# ----------------------------------------------------------------------------
# Utilidades
# ----------------------------------------------------------------------------
def norm(txt) -> str:
    t = unicodedata.normalize("NFKD", str(txt)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"\s+", " ", t).strip()


def buscar_col(cols, alias, usados=()):
    disp = [(c, norm(c)) for c in cols if c not in usados]
    for a in alias:
        for c, n in disp:
            if n == a:
                return c
    return None


def partes_nombre(cols, usados=()):
    """Nombre, 2º nombre, apellido y 2º apellido (los '2º' pueden escribirse de varias formas)."""
    reglas = (lambda n: n == "nombre", lambda n: n.startswith("2") and n.endswith("nombre"),
              lambda n: n == "apellido", lambda n: n.startswith("2") and n.endswith("apellido"))
    out = [next((c for c in cols if c not in usados and r(norm(c))), None) for r in reglas]
    return [c for c in out if c]


def estado(v):
    return None if v is None or pd.isna(v) else MAPA_ESTADO.get(norm(v))


def fase_de_criterio(nombre: str, modalidad: str = "Extendida") -> int:
    """M1->F1, M2->F2, M3->F3.
    'Calificó / Retroalimentó Mx':  Virtual -> se evalúa en la misma fase (Fx);
                                    Extendida -> en la fase siguiente (Fx+1, máx. F3), como en las fórmulas del Excel."""
    n = norm(nombre)
    m = re.search(r"(?<![a-z])m\s*([123])(?![0-9])", n)
    if not m:
        return 1
    k = int(m.group(1))
    if modalidad != "Virtual" and n.startswith(("calific", "retroalim")):
        return min(k + 1, 3)
    return k


def a_pct(s: pd.Series) -> pd.Series:
    x = pd.to_numeric(s.astype(str).str.replace("%", "").str.replace(",", ".").str.strip(), errors="coerce")
    return x * 100 if x.notna().any() and x.max() <= 1.0 else x


def ciclo_txt(s: pd.Series) -> pd.Series:
    n = pd.to_numeric(s, errors="coerce")
    return n.round().astype("Int64").astype("string").where(n.notna(), s.astype("string").str.strip())


def clave_id(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce").round().astype("Int64").astype("string")


def leer_hoja(xls: pd.ExcelFile, nombre: str):
    """Lee la hoja detectando la fila de encabezados (la fila con más textos)."""
    muestra = xls.parse(nombre, header=None, nrows=15)
    conteo = muestra.apply(lambda r: sum(isinstance(v, str) for v in r), axis=1)
    h = int(conteo.idxmax()) if len(conteo) else 0
    df = xls.parse(nombre, header=h)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def obtener_enlace() -> str:
    try:
        v = st.secrets.get("excel_url")      # secrets.toml puede no existir
    except Exception:
        v = None
    return v or os.environ.get("DASHBOARD_EXCEL_URL") or ENLACE_SHAREPOINT


UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/124.0 Safari/537.36")


def url_descarga(url: str) -> str:
    """Un enlace público de SharePoint entrega el archivo directo al añadir download=1."""
    u = urlparse(url.strip())
    q = dict(parse_qsl(u.query))
    q["download"] = "1"
    return urlunparse(u._replace(query=urlencode(q)))


def candidatos_descarga(url: str):
    """Distintas formas de pedirle a SharePoint el archivo de un enlace 'Cualquier persona'."""
    url = url.strip()
    u = urlparse(url)
    out = [("enlace + download=1", url_descarga(url))]
    m = re.match(r"^/:\w:/[a-z]/((?:personal|sites|teams)/[^/]+)/([^/?]+)", u.path)
    if m:
        out.append(("download.aspx?share=", f"{u.scheme}://{u.netloc}/{m.group(1)}/_layouts/15/download.aspx?share={m.group(2)}"))
    cod = base64.urlsafe_b64encode(url.encode()).decode().rstrip("=")
    out.append(("API de shares", f"{u.scheme}://{u.netloc}/_api/v2.0/shares/u!{cod}/driveitem/content"))
    return out


def _abrir(opener, url: str):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "*/*", "Accept-Language": "es-CO,es;q=0.9"})
    try:
        with opener.open(req, timeout=40) as r:
            return r.status, r.geturl(), r.headers.get("Content-Type", ""), r.read()
    except urllib.error.HTTPError as e:
        return e.code, url, e.headers.get("Content-Type", ""), e.read()


@st.cache_data(ttl=MINUTOS_CACHE * 60, show_spinner="Descargando el Excel desde SharePoint…")
def descargar_excel(url: str):
    """Prueba varias formas de descarga (con cookies, como un navegador) hasta obtener un archivo Excel."""
    diag = []
    for nombre, cand in candidatos_descarga(url):
        opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))
        try:
            if nombre != "API de shares":      # visita previa: SharePoint entrega cookies de invitado
                try:
                    _abrir(opener, url.strip())
                except Exception:
                    pass
            estado, final, tipo, datos = _abrir(opener, cand)
        except Exception as e:
            diag.append(f"• {nombre}: error de conexión ({e})")
            continue
        if datos.startswith(b"PK"):            # .xlsx/.xlsm son ZIP; HTML = pidió inicio de sesión o error
            return datos, datetime.now(), nombre
        f = urlparse(final)
        diag.append(f"• {nombre}: HTTP {estado}, tipo «{tipo or 'desconocido'}», terminó en {f.netloc}{f.path[:70]}")
    raise ValueError("\n".join(diag))


def leer_local(ruta: str):
    """Lee el archivo sincronizado. Devuelve (bytes, fecha_modificación) o (None, motivo)."""
    p = Path(ruta)
    if not p.exists():
        return None, "no_existe"
    for _ in range(4):  # Excel/OneDrive pueden bloquearlo unos segundos mientras guardan
        try:
            return p.read_bytes(), datetime.fromtimestamp(p.stat().st_mtime)
        except OSError:
            time.sleep(0.7)
    return None, "bloqueado"


def quitar_fase(c: str) -> str:
    return re.sub(r"\s*\[F\d\]$", "", c)


def pendientes(row, cs):
    no = [quitar_fase(c) for c in cs if row[c] == "No"]
    inc = [quitar_fase(c) for c in cs if row[c] == "Incompleto"]
    return " | ".join(p for p in (("NO cumple: " + ", ".join(no)) if no else "",
                                  ("INCOMPLETO: " + ", ".join(inc)) if inc else "") if p)


# ----------------------------------------------------------------------------
# Carga y procesamiento (cacheado)
# ----------------------------------------------------------------------------
def procesar_hoja(raw: pd.DataFrame, modalidad: str, canon: dict):
    df = raw.dropna(how="all").copy()
    cols = list(df.columns)
    usados = {cols[0]}  # Columna A = ciclo

    def tomar(alias):
        c = buscar_col(cols, alias, usados)
        if c:
            usados.add(c)
        return c

    c_id, c_cur, c_pro = tomar(ALIAS["id"]), tomar(ALIAS["curso"]), tomar(ALIAS["profesor"])
    c_prg, c_sec, c_asg = tomar(ALIAS["programa"]), tomar(ALIAS["seccion"]), tomar(ALIAS["asignacion"])
    c_idp = tomar(["id"])
    c_clase = tomar(["no clase", "n clase", "nro clase", "numero de clase"])
    c_mail = tomar(["correo-e", "correo e", "correo", "email", "e-mail"])
    partes = [] if c_pro else partes_nombre(cols, usados)
    usados.update(partes)

    # Criterios = columnas con mayoría de valores Si / No / Incompleto (se detectan por contenido)
    crit = []
    for c in cols:
        if c in usados or df[c].notna().sum() == 0:
            continue
        est = df[c].map(estado)
        if est.notna().sum() / df[c].notna().sum() >= 0.6:
            df[c] = est
            crit.append(c)
    if not crit:
        raise ValueError("no se detectaron columnas de criterios (Si/No/Incompleto)")

    # Nombre canónico del criterio (unifica mayúsculas/typos entre hojas) + fase a la que pertenece
    ren, fase_c = {}, {}
    for c in crit:
        key = norm(c).replace("calificaco", "califico")
        nombre = canon.setdefault(key, re.sub(r"\s+", " ", c).strip().replace("Calificacó", "Calificó"))
        k = fase_de_criterio(c, modalidad)
        ren[c] = f"{nombre} [F{k}]"
        fase_c[ren[c]] = k

    # % reportados, observaciones y fechas por fase
    rep, obs, fec, rep_total = {}, {}, {}, None
    for c in cols:
        if c in ren or c in usados:
            continue
        n = norm(c)
        m = re.search(r"(?<![a-z])(?:fase|f|m)\s*([123])(?![0-9])", n)
        if "%" in n and m:
            rep[int(m.group(1))] = a_pct(df[c])
        elif "%" in n and "cumplimiento" in n:
            rep_total = a_pct(df[c])
        elif m and "observ" in n:
            obs.setdefault(int(m.group(1)), df[c])
        elif m and "fecha" in n:
            fec.setdefault(int(m.group(1)), pd.to_datetime(df[c], errors="coerce"))

    df = df.rename(columns=ren)
    crit = list(ren.values())

    def t(c, defecto):
        if not c:
            return pd.Series(defecto, index=df.index, dtype="string")
        return df[c].astype("string").str.strip().fillna(defecto)

    if c_pro:
        prof = df[c_pro].astype("string").str.strip().fillna("")
    elif partes:
        prof = df[partes].astype("string").fillna("").apply(lambda r: " ".join(x.strip() for x in r if x.strip()), axis=1)
    else:
        prof = pd.Series("", index=df.index)
    prof = prof.astype(str).str.title().replace("", "Sin asignar")

    cod_prg = t(c_prg, "").str.upper().str.replace(r"^\d+", "", regex=True).str.strip()
    programa = cod_prg.map(lambda c: f"{PROGRAMAS[c]} ({c})" if c in PROGRAMAS else None).fillna(
        t(c_prg, "Sin especificar")).astype("string")
    out = pd.DataFrame({
        "Modalidad": modalidad, "Ciclo": ciclo_txt(df[cols[0]]),
        "Curso": t(c_cur or c_id, "Sin nombre"), "ID_Curso": t(c_id, ""), "Seccion": t(c_sec, ""),
        "Profesor": prof, "Programa": programa, "Programa_cod": cod_prg, "Asignacion": t(c_asg, "—"),
        "ID_Profesor": clave_id(df[c_idp]) if c_idp else pd.Series(pd.NA, index=df.index, dtype="string"),
        "Nro_Clase": t(c_clase, "").str.replace(r"\.0$", "", regex=True), "Correo": t(c_mail, "").str.lower(),
    }, index=df.index)

    nan = float("nan")
    avisos_hoja = []
    for k in (1, 2, 3):
        cs = [c for c in crit if fase_c[c] == k]
        sub = df[cs]
        rev = sub.notna().any(axis=1) if cs else pd.Series(False, index=df.index)
        si, no, inc = ((sub == v).sum(axis=1) for v in ("Si", "No", "Incompleto"))
        out[f"Rev_F{k}"] = rev
        out[f"No_F{k}"], out[f"Inc_F{k}"] = no, inc
        fr = ((si + 0.5 * inc) / len(cs)).where(rev) if cs else pd.Series(nan, index=df.index)
        out[f"Frac_F{k}"] = fr
        rk = rep.get(k, pd.Series(nan, index=df.index))
        if k in rep and fr.max() >= 0.999 and 0 < rk.max() < 99:
            rk = rk * 100 / rk.max()  # Excel antiguo (F1=50, F2=20, F3=30): se lleva cada fase a escala 0-100
        if k in rep and cs and rev.any():  # ¿el % del Excel coincide con lo que dicen sus criterios?
            ok = rev & rk.notna()
            sin_valor = (rev & rk.isna()).sum() / rev.sum()
            difiere = ((rk[ok] / 100 - fr[ok]).abs() > 0.02).mean() if ok.any() else 1.0
            if sin_valor > 0.2 or difiere > 0.2:
                avisos_hoja.append(
                    f"**Hoja {modalidad} · «% Fase {k}»** no coincide con los criterios de esa fase (fórmula con #REF!, "
                    f"rango desplazado o un criterio fuera del rango). La fórmula debería sumar desde "
                    f"«{quitar_fase(cs[0])}» hasta «{quitar_fase(cs[-1])}» ({len(cs)} criterios, 1/{len(cs)} cada uno).")
                rk = pd.Series(nan, index=df.index)
        out[f"Rep_F{k}"] = rk
        out[f"Obs_F{k}"] = obs[k].astype("string").str.strip().replace("", pd.NA) if k in obs else pd.NA
        out[f"Fecha_F{k}"] = fec.get(k, pd.NaT)
        out[f"Pend_F{k}"] = sub.apply(lambda r, cs=cs: pendientes(r, cs), axis=1) if cs else ""
    out["Rep_Total"] = rep_total if rep_total is not None else nan
    out = pd.concat([out, df[crit]], axis=1)

    out = out[out["Ciclo"].notna() & ~((out["Curso"] == "Sin nombre") & (out["ID_Curso"] == ""))]
    diag = {"Hoja": modalidad, "Filas": len(out), "Curso": c_cur, "Profesor": c_pro or partes,
            "Programa": c_prg, "% reportados": [f"F{k}" for k in rep],
            "Criterios por fase": {f"F{k}": sum(v == k for v in fase_c.values()) for k in (1, 2, 3)},
            "avisos": avisos_hoja}
    return out.reset_index(drop=True), crit, fase_c, diag


@st.cache_data(show_spinner="Procesando archivo…")
def cargar_datos(data: bytes):
    xls = pd.ExcelFile(BytesIO(data))
    hojas = {norm(n): n for n in xls.sheet_names}
    buscar = lambda clave: next((v for k, v in hojas.items() if clave in k), None)
    avisos, avisos_excel, diag, partes, crit_mod, fase_crit, canon = [], [], [], [], {}, {}, {}
    for clave, modalidad in (("virtual", "Virtual"), ("extendida", "Extendida")):
        nombre = buscar(clave)
        if not nombre:
            avisos.append(f"No se encontró una hoja de aulas {clave}s.")
            continue
        try:
            d, crit, fc, dg = procesar_hoja(leer_hoja(xls, nombre), modalidad, canon)
            partes.append(d)
            avisos_excel += dg.pop("avisos", [])
            crit_mod[modalidad] = crit
            fase_crit.update(fc)
            diag.append(dg)
        except Exception as e:
            avisos.append(f"Hoja '{nombre}': {e}.")
    if not partes:
        return pd.DataFrame(), {"avisos": avisos, "diag": diag, "criterios": {}, "fase_crit": {}}
    cursos = pd.concat(partes, ignore_index=True)
    ref = cursos["Seccion"].where(cursos["Seccion"] != "", cursos["ID_Curso"])
    cursos["Etiqueta"] = cursos["Curso"].str.slice(0, 34) + " (" + ref + ") · " + cursos["Ciclo"]
    cursos["Etiqueta"] += cursos.groupby("Etiqueta").cumcount().map(lambda i: "" if i == 0 else f" #{i + 1}")
    return cursos, {"avisos": avisos, "avisos_excel": avisos_excel, "diag": diag, "criterios": crit_mod,
                    "fase_crit": fase_crit}


def calcular(base: pd.DataFrame, usar_excel: bool, fase: int) -> pd.DataFrame:
    """Cada fase vale 100 %. fase=1..3 -> cumplimiento de esa fase; fase=0 -> PROMEDIO de las fases revisadas."""
    df = base.copy()
    for k in (1, 2, 3):
        calc = df[f"Frac_F{k}"] * 100
        pct = df[f"Rep_F{k}"].fillna(calc) if usar_excel else calc
        df[f"Pct_F{k}"] = pct.clip(0, 100).where(df[f"Rev_F{k}"])  # fase sin revisar -> NaN (no es un 0 real)
    fases = [1, 2, 3] if fase == 0 else [fase]
    df["Revisado"] = df[[f"Rev_F{k}" for k in fases]].any(axis=1)
    df["Cumplimiento"] = df[[f"Pct_F{k}" for k in fases]].mean(axis=1).where(df["Revisado"]).round(1)
    df["Criterios_No"] = sum(df[f"No_F{k}"] for k in fases)
    df["Criterios_Inc"] = sum(df[f"Inc_F{k}"] for k in fases)
    if len(fases) == 1:
        df["Pendientes"] = df[f"Pend_F{fases[0]}"]
    else:
        df["Pendientes"] = df.apply(lambda r: " ‖ ".join(f"Fase {k}: {r[f'Pend_F{k}']}" for k in fases
                                                         if r[f"Pend_F{k}"]), axis=1)
    vig = pd.Series(0, index=df.index)
    for k in (1, 2, 3):
        vig = vig.where(~df[f"Rev_F{k}"], k)
    df["Hasta fase"] = vig.map({0: "Sin revisar", 1: "Fase 1", 2: "Fase 2", 3: "Fase 3"})
    df["Acum_100"] = df[["Pct_F1", "Pct_F2", "Pct_F3"]].mean(axis=1).round(1)  # promedio de fases revisadas
    obs = pd.Series(pd.NA, index=df.index, dtype="object")
    for k in (1, 2, 3):
        ref = (vig == k) if fase == 0 else pd.Series(fase == k, index=df.index)
        obs = obs.where(~ref, df[f"Obs_F{k}"].astype(object))
    df["Observacion"] = obs
    df["Ultima_Revision"] = df[[f"Fecha_F{k}" for k in fases]].max(axis=1)
    c = df["Cumplimiento"]
    df["Nivel"] = np.select([c >= 99.95, c >= 50, c > 0], ["completas", "avance", "criticas"], default="vacias")
    df["Nivel_txt"] = df["Nivel"].map(TXT_NIVEL)
    return df


def estado_fases(d: pd.DataFrame):
    """Estado de cada fase en el conjunto de aulas elegido + fase actual revisada."""
    n = len(d)
    cov = {k: int(d[f"Rev_F{k}"].sum()) for k in (1, 2, 3)}
    ultima = max([k for k in cov if cov[k] > 0], default=0)
    completas = [k for k in cov if n and cov[k] >= 0.95 * n]
    actual = max(completas) if completas else ultima
    filas = {}
    for k in (1, 2, 3):
        r = cov[k]
        if n and r >= 0.95 * n:
            filas[k] = ("✅", "Revisada")
        elif r > 0:
            filas[k] = ("🔄", f"En revisión ({r} de {n} aulas)")
        elif k == ultima + 1:
            filas[k] = ("🔄", "En revisión (aún sin aulas revisadas)")
        else:
            filas[k] = ("⏳", "Pendiente")
    return cov, actual, filas


# ----------------------------------------------------------------------------
# Helpers de interfaz
# ----------------------------------------------------------------------------
def mostrar_df(df, **kw):
    try:
        st.dataframe(df, width="stretch", hide_index=True, **kw)
    except Exception:  # versiones antiguas de Streamlit
        st.dataframe(df, use_container_width=True, hide_index=True, **kw)


def mostrar_fig(fig):
    fig.update_layout(margin=dict(l=10, r=10, t=50, b=10), legend_title_text="")
    try:
        st.plotly_chart(fig, width="stretch")
    except Exception:
        st.plotly_chart(fig, use_container_width=True)


def tabla_aulas(d: pd.DataFrame, extra=()):
    cols = ["Profesor", "Curso", "Seccion", "Programa", "Cumplimiento", "Pendientes", *extra,
            "Criterios_No", "Criterios_Inc", "Observacion", "Ultima_Revision"]
    return d.sort_values(["Cumplimiento", "Profesor"])[cols].rename(columns=COL)


CFG_TABLA = {
    COL["Cumplimiento"]: st.column_config.ProgressColumn(COL["Cumplimiento"], min_value=0, max_value=100,
                                                         format="%.1f%%"),
    COL["Ultima_Revision"]: st.column_config.DateColumn(COL["Ultima_Revision"], format="DD/MM/YYYY"),
    COL["Acum_100"]: st.column_config.ProgressColumn(COL["Acum_100"], min_value=0, max_value=100, format="%.1f"),
}


def a_excel(hojas: dict) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for nombre, d in hojas.items():
            d.to_excel(w, sheet_name=nombre[:31], index=False)
            ws = w.sheets[nombre[:31]]
            for i, c in enumerate(d.columns, 1):
                largo = max([len(str(c))] + [len(str(v)) for v in d[c].head(200)])
                ws.column_dimensions[ws.cell(1, i).column_letter].width = min(60, largo + 2)
    return buf.getvalue()


def resumen_profesor(d: pd.DataFrame, por="Profesor") -> pd.DataFrame:
    return d.groupby(por).agg(**{
        "Aulas revisadas": ("Curso", "size"),
        "Cumplimiento promedio (%)": ("Cumplimiento", "mean"),
        "Aulas completas (100%)": ("Nivel", lambda s: int((s == "completas").sum())),
        "Aulas críticas o vacías (menos de 50%)": ("Nivel", lambda s: int(s.isin(["criticas", "vacias"]).sum())),
        "Criterios NO cumplidos (total)": ("Criterios_No", "sum"),
        "Criterios incompletos (total)": ("Criterios_Inc", "sum"),
    }).reset_index().round({"Cumplimiento promedio (%)": 1}).sort_values("Cumplimiento promedio (%)")


# ----------------------------------------------------------------------------
# Certificados de profesores (PDF)
# ----------------------------------------------------------------------------
FIRMAS = [("Claudia Liliana Muñoz Peña", "Subdirectora Académica"),
          ("Jeisson Alejandro Gonzalez Díaz", "Coordinador Innovación Educativa")]
REMITENTE = "campusvirtual.bog@ucc.edu.co"   # buzón desde el que se envían los correos (lo usa el script local)
UMBRAL_VERDE, UMBRAL_AMARILLO = 4.5, 3.0     # valoración (0 a 5) que define el color del resultado final
VALOR = {"Si": 5.0, "Incompleto": 3.0, "No": 0.0}   # misma escala de siempre: 5 completo, 3 parcial, 0 no se evidenció
# Cada componente agrupa criterios del Excel (por nombre, sin importar la fase M1/M2/M3)
COMPONENTES = {
    "Extendida": [
        ("Programa de curso actualizado", r"^programa de curso"),
        ("Video de bienvenida al curso", r"^video de bienvenida"),
        ("Foros", r"^foro"),
        ("Cronograma", r"^cronograma"),
        ("Video de introducción a los momentos", r"^introduccion"),
        ("Actividades de aprendizaje", r"^actividades"),
        ("Eventos evaluativos", r"^momento evalu"),
        ("Resúmenes de los momentos", r"^resumen"),
        ("Notas del profesor", r"^notas del profesor"),
        ("Calificación y retroalimentación", r"^(califico|retroalimento)"),
    ],
    "Virtual": [
        ("Notas del profesor", r"^notas del profesor"),
        ("Publicación de grabaciones", r"^publicacion de grabaciones"),
        ("Mi profesor", r"^mi profesor"),
        ("Cronograma", r"^cronograma"),
        ("Foros (presentación y asesoría)", r"^foro"),
        ("Calificación de actividades", r"^califico"),
        ("Retroalimentación a los estudiantes", r"^retroalimento"),
    ],
}
TEXTOS_CERT = {
    "Extendida": {
        "tabla": "Tabla 1. Consolidado de la interventoría a las aulas extendidas",
        "aulas": "aulas extendidas",
        "p1": "La evaluación del profesor es una oportunidad para reconocer y fortalecer su papel en la "
              "implementación del aula extendida, una estrategia que acompaña el aprendizaje independiente y "
              "potencia la experiencia educativa. Este proceso está en sintonía con nuestro Modelo Educativo "
              "Crítico con Enfoque de Competencias, que busca impulsar la excelencia académica y el desarrollo "
              "integral de cada estudiante.",
    },
    "Virtual": {
        "tabla": "Tabla 1. Consolidado de la interventoría a las aulas virtuales",
        "aulas": "aulas virtuales",
        "p1": "La evaluación del profesor es una oportunidad para reconocer y fortalecer su papel en la "
              "orientación de cursos virtuales, donde el aula virtual es el principal espacio de encuentro, "
              "seguimiento y acompañamiento del aprendizaje. Este proceso está en sintonía con nuestro Modelo "
              "Educativo Crítico con Enfoque de Competencias, que busca impulsar la excelencia académica y el "
              "desarrollo integral de cada estudiante.",
    },
}
# Logos institucionales incrustados (se usan Imagen1.png / Imagen2.jpg junto a este archivo si existen)
LOGO1_B64 = (
    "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"
    "EIooooQiiiihCKKKKEL/2Q=="
)
LOGO2_B64 = (
    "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"
    "T4V3dQ3M2fTcmclI30pwgHqo8B+NUe46XXXHXVFS1KKlKVxKieZ9dSemGOnA6ZmH0OT3DM7x/lWGmgbYcAvaZcp1wfLs+W884fpq"
    "PD2dB7KZkBKVYyk4PEVYml9CRn4LdxviVELG+1G3iEpHQqPMn+VdtNr0HdXnrbHatbr7fBbcdSe0Tnv3eIqr0GguMYgwVcj7XzzJ"
    "vxX3JVwxnUcQCdikNnybBCKiSrsEc+foin2DXhEabjxW47QIQ2kISCSTgDAzTitzpI3RQtjdtAAPsmxIJuEWDQo6FOVxJpLvoH1U"
    "qku+gr1V1u1fEv2FYLvP6T3P9ce94qmA5Gn95/Se5/rj3vFUwHI1p8Pht5BeYK3x5OZ6rT3wbvk8uf7RV/Qiro+aKpf4N3yeXP8A"
    "aKv6EVc/zRWeYr5qTmvQOi34XDyWXNpnyr3r6xHu0VFRUq2mfKvevrEe7RUVFYDifm5eZSk3iOQNFRmipgkkKlmy/jtfsn1jnuV1"
    "E6lmy/5X7J9Y57ldSGFeci5jqEpD4g5rUeRXhMJ8hf6fm1cf8Jr3xSXUb7KkdCCD6jW1SZx2Cn9yxiCSkFRyeZPtqz9hqEnXM9ZG"
    "SIIGe8FwZ/lVe3eGuBf50BaSgsSHG8K6AKJH3Y+2pfsguaLftMYaW5uImR1xwT0PmqT7Tu/fWRYU8RYm0vyF7KEp/pmsVb+0tak6"
    "WaSCQFyE57vRNVna2W3r3Dad/s1PJSr1Zq3NaW5Vy0bJbaBW41h5GO9PPHszVNBSkOBSVYUkhQUOh6H7ah/4hxOgxiOd4u02Pscw"
    "rPT5sU227XS5WjZSpNqdcZ7eS2w640SFBsgkgEcslKR93Wsqw5su0TWrhbXlRZbCgtpxvzVJVn788j35rZdvm2TXWll2q7MtvFxv"
    "s5MZwgZP0h15jII5VHLPsI0NY74m6KTMlpZUFsx5cgrabI4gkfOx/tZr0Po7pFQHD7tIII3W4LN9I9Gq6ur454X2aLb9ljtVjWWX"
    "ImWCFKlNdm+6whbiCMFKikEj7TXQyKQ3hSQUkYI4Y5Ed9Lx40zLw46w2K7xMLGBpNyN/FHkUKLFChKIqS76CvVSqS7yI7+FdbtXx"
    "ILsICwVeR/4nuf648f8ArVTIda6upmDH1reWiMFE99B9YcUDXKBwQefXFafBnG0jeB0XmGuB7xIP/R6rTnwbiDs6uRH94q/oRV0f"
    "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"
    "iMHiKFChCFChQoQv/9k="
)


def nombre_base(c: str) -> str:
    return norm(quitar_fase(c)).replace("calificaco", "califico")


def datos_certificados(d: pd.DataFrame, modalidad: str, criterios: list) -> pd.DataFrame:
    """Un registro por profesor: valoración (0 a 5, sin redondear) de cada componente y resultado final.
    Un profesor queda 'listo' solo si TODAS sus aulas tienen las 3 fases revisadas."""
    cols_comp = {n: [c for c in criterios if re.match(rx, nombre_base(c)) and c in d.columns]
                 for n, rx in COMPONENTES[modalidad]}
    cols_comp = {n: cs for n, cs in cols_comp.items() if cs}
    todas = sorted({c for cs in cols_comp.values() for c in cs})
    puntos = d[todas].apply(lambda s: s.map(VALOR)).astype(float)
    completo = d[["Rev_F1", "Rev_F2", "Rev_F3"]].all(axis=1)
    idp = d["ID_Profesor"].fillna("").astype(str)
    clave = idp.where(idp != "", "N:" + d["Profesor"].astype(str))
    filas = []
    for _, g in d.assign(_k=clave).groupby("_k", sort=False):
        comps = []
        for n, cs in cols_comp.items():
            v = puntos.loc[g.index, cs].to_numpy(dtype=float)
            v = v[~np.isnan(v)]
            comps.append((n, float(v.mean()) if v.size else None))
        vals = [x for _, x in comps if x is not None]
        prom = float(np.mean(vals)) if vals else None
        n_ok = int(completo.loc[g.index].sum())
        clases = [re.sub(r"\.0$", "", x) for x in g["Nro_Clase"].astype(str) if x.strip() and x != "<NA>"]
        correos = [x for x in g["Correo"].astype(str) if "@" in x]
        progs = g["Programa"].astype(str)
        filas.append({
            "Profesor": g["Profesor"].mode().iat[0], "ID": idp.loc[g.index].iloc[0],
            "Correo": correos[0] if correos else "", "Programa": progs.mode().iat[0],
            "Programa_cod": g["Programa_cod"].astype(str).mode().iat[0],
            "Programas": ", ".join(dict.fromkeys(progs)), "N_aulas": len(g), "N_completas": n_ok,
            "Clases": ", ".join(dict.fromkeys(clases)), "Componentes": comps,
            "Promedio": prom, "Porcentaje": None if prom is None else prom / 5 * 100,
            "Listo": n_ok == len(g) and prom is not None,
        })
    return pd.DataFrame(filas)


def _logo(archivo: str, b64: str):
    ruta = Path(__file__).resolve().parent / archivo
    return str(ruta) if ruta.exists() else BytesIO(base64.b64decode(b64))


def generar_pdf(c: dict, modalidad: str, ciclo: str) -> bytes:
    from xml.sax.saxutils import escape
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import inch
    from reportlab.platypus import Image as RLImage, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    tx = TEXTOS_CERT[modalidad]
    buf = BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=0.75 * inch, rightMargin=0.75 * inch,
                            topMargin=0.5 * inch, bottomMargin=1 * inch,
                            title=f"Resultado evaluación - {c['Profesor']}", author="Universidad Cooperativa de Colombia")
    st_ = getSampleStyleSheet()
    s_tit = ParagraphStyle("t", parent=st_["Heading1"], fontSize=14, spaceAfter=25, alignment=1,
                           textColor=colors.darkblue, fontName="Helvetica-Bold")
    s_info = ParagraphStyle("i", parent=st_["Normal"], fontSize=11, spaceAfter=10, leftIndent=0)
    s_txt = ParagraphStyle("x", parent=st_["Normal"], fontSize=10, spaceAfter=12, alignment=4)
    s_tab = ParagraphStyle("tt", parent=st_["Normal"], fontSize=12, spaceAfter=10, alignment=1,
                           textColor=colors.darkblue, fontName="Helvetica-Bold")
    s_fir = ParagraphStyle("f", parent=st_["Normal"], fontSize=10, spaceAfter=8, alignment=1, fontName="Helvetica-Bold")
    s_cel = ParagraphStyle("c", parent=st_["Normal"], fontSize=11, leading=13)

    el = []
    titulo = Paragraph("RESULTADO SISTEMA DE EVALUACIÓN DE PROFESORES<br/>UNIVERSIDAD COOPERATIVA DE COLOMBIA", s_tit)
    try:
        enc = Table([[RLImage(_logo("Imagen1.png", LOGO1_B64), width=0.8 * inch, height=0.8 * inch), titulo,
                      RLImage(_logo("Imagen2.jpg", LOGO2_B64), width=0.8 * inch, height=0.8 * inch)]],
                    colWidths=[1 * inch, 5 * inch, 1 * inch])
        enc.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
        el.append(enc)
    except Exception:
        el.append(titulo)
    el.append(Spacer(1, 10))

    info = (f"<b>Profesor:</b> {escape(c['Profesor'])}<br/><b>ID:</b> {escape(c['ID'] or '—')}<br/>"
            f"<b>Ciclo:</b> {escape(str(ciclo))}<br/><b>Programa:</b> {escape(c['Programas'])}<br/>"
            f"<b>Total de cursos:</b> {c['N_aulas']}<br/>"
            f"<b>Números de clase:</b> {escape(c['Clases'] or '—')}<br/>"
            f"<b>Fecha de reporte:</b> {datetime.now():%d/%m/%Y}")
    el += [Paragraph(info, s_info), Spacer(1, 2), Paragraph(tx["p1"], s_txt)]
    el.append(Paragraph(
        f"Para llevar a cabo esta evaluación, se consideraron los aspectos más importantes que garantizan el buen "
        f"uso de las {tx['aulas']} en los cursos orientados por el profesor, revisados en tres fases a lo largo del "
        "ciclo. La escala de valoración va de 0 a 5: 0 indica que no se evidenció el uso de las herramientas; 3, que "
        "se utilizaron parcialmente; y 5, que se cumplió de manera completa con los módulos y recursos. La "
        "valoración de cada ítem es el promedio de los criterios revisados en todos sus cursos. ¡Cada paso cuenta "
        "para seguir creciendo juntos hacia una educación más innovadora y efectiva!", s_txt))
    el += [Spacer(1, 2), Paragraph(tx["tabla"], s_tab)]

    filas = [["Ítem evaluado", "Valoración", "Porcentaje"]]
    for n, v in c["Componentes"]:
        filas.append([Paragraph(escape(n), s_cel), "No aplica" if v is None else f"{v:.1f}",
                      "—" if v is None else f"{v / 5 * 100:.1f}%"])
    tabla = Table(filas, colWidths=[3.8 * inch, 1 * inch, 1 * inch])
    tabla.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 11),
        ("ALIGN", (0, 1), (0, -1), "LEFT"), ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4), ("GRID", (0, 0), (-1, -1), 0.5, colors.grey)]))
    el += [tabla, Spacer(1, 10)]

    prom = c["Promedio"] or 0.0
    fondo = (colors.Color(0.8, 1, 0.8) if prom >= UMBRAL_VERDE else
             colors.Color(1, 1, 0.8) if prom >= UMBRAL_AMARILLO else colors.Color(1, 0.8, 0.8))
    total = Table([["Porcentaje de cumplimiento", f"{prom:.1f}", f"{prom / 5 * 100:.1f}%"]],
                  colWidths=[3.8 * inch, 1 * inch, 1 * inch])
    total.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("FONTNAME", (0, 0), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 11), ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4), ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("BACKGROUND", (1, 0), (2, 0), fondo)]))
    el += [total, Spacer(1, 50)]
    firmas = Table([[Paragraph(f"{escape(n)}<br/>{escape(r)}", s_fir) for n, r in FIRMAS]],
                   colWidths=[3.5 * inch, 3.5 * inch])
    firmas.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "TOP"),
                                ("TOPPADDING", (0, 0), (-1, -1), 20), ("BOTTOMPADDING", (0, 0), (-1, -1), 10)]))
    el.append(firmas)
    doc.build(el)
    return buf.getvalue()


def _slug(txt: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "_", norm(txt).upper()).strip("_") or "SIN_NOMBRE"


def zip_certificados(listos: pd.DataFrame, modalidad: str, ciclo: str, progreso=None) -> bytes:
    """ZIP con una carpeta por programa y un PDF por profesor (nombre: Evaluacion_NOMBRE_ID_123.pdf)."""
    buf, usados, resumen = BytesIO(), set(), []
    registros = listos.to_dict("records")
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for i, r in enumerate(registros, 1):
            archivo = f"Evaluacion_{_slug(r['Profesor'])}_ID_{r['ID'] or '0'}.pdf"
            ruta = f"{_slug(r['Programa'])}/{archivo}"
            while ruta in usados:
                ruta = ruta.replace(".pdf", "_2.pdf")
            usados.add(ruta)
            z.writestr(ruta, generar_pdf(r, modalidad, ciclo))
            resumen.append({"Programa": r["Programa"], "Profesor": r["Profesor"], "ID": r["ID"], "Correo": r["Correo"],
                            "Aulas": r["N_aulas"], "Valoracion_0_a_5": round(r["Promedio"], 1),
                            "Porcentaje": round(r["Porcentaje"], 1), "Archivo": ruta})
            if progreso:
                progreso(i / len(registros))
        z.writestr("listado_certificados.csv", pd.DataFrame(resumen).to_csv(index=False).encode("utf-8-sig"))
    return buf.getvalue()


# ----------------------------------------------------------------------------
# Paquete de envío por correo (lo lee el script local enviar_certificados.py)
# ----------------------------------------------------------------------------
# Diccionario de nombres para elegir Estimado/Estimada (el Excel no trae género).
NOMBRES_F = set("""
    adriana agustina alejandra alexandra ana andrea angela angelica angie anika antonella araceli astrid
    aurora beatriz berta bianca camila carla carmen carolina catalina cecilia celeste cielo clara claudia
    constanza consuelo cristina daniela deisy derly diana dolores edelmira elena eliana elisa elizabeth
    emilia esperanza estefania eugenia felisa fernanda florencia gabriela gema gina gisela gloria guadalupe
    helen hilda hortensia indira ines ingrid irma isabel jannet jazmin jeannette jessica johanna juana
    juanita juliana karen karina laura leidy leonor leticia lida liliam liliana lina lizeth lucia ludivia
    luisa luz magdalena malena manuela marcela margarita maria mariana maribel marina marisol maritza
    marlen marta martha martina mary maryily melissa mercedes milagros monica myriam nancy natalia nataly
    nathalia nayibe noelia nora nuria olga olivia paloma paola patricia paula piedad pilar quiteria raquel
    renata rocio romina rosa rosario salome sandra sara sary silvia sofia sonia soraida susana tamara
    tatiana teodora teresa trinidad ursula valentina valeria vanessa veronica vicenta victoria viviana
    ximena xiomara yadira yasmin yazmin yeimmi yesica yessenia yina yohana yolanda yudi yuliana yurani
    yurany yurleidis yurley zaira zulema
""".split())
NOMBRES_M = set("""
    adrian agustin alberto alejandro alexander alfredo alvaro andres anibal armando benjamin blas bruno
    camilo carlos cesar christian cristhian cristian daniel danny david diego edgar eduardo edwin elias
    elkin elquin emiliano emiro enrique epimenio ernesto esteban facundo fausto federico felipe fernando
    francisco franco freddy fredys gabriel german gonzalo guillermo gustavo helmer helver henry heriberto
    herlinto hernan hugo ignacio isaac isidro ivan jaime jairo javier jesus jhon jimmy joaquin john
    jonathan jorge jose juan julian julio kevin lazaro leonardo leonel lucas luis maick manuel marcelo
    marco marcos mariano martin matias mauricio maximiliano miguel narciso nelson nemias nicolas nicolay
    nixon octavio omar orlando oscar pablo patricio pedro quique rafael ramiro ramon raul rene ricardo
    roberto rodrigo ronald ruben samuel santiago santos sebastian sergio simon tadeo teodoro tomas ulises
    valentin vicente victor walter wilder wilfredo william wilmar wilson xavier yago yamil yeferson yeison
    yerson yilber yilman yilmar yilson yimer yonatan yorber yorbis yorjan yorlan yorlen yorley yorman
    yorvin yorwin yovani yuber yulian yurgen zacarias
""".split())
TRATOS = ["Estimado Profesor", "Estimada Profesora", "Estimado/a Profesor/a"]
TIPO_AULA = {"Extendida": "Aulas Extendidas", "Virtual": "Aulas Virtuales Trimestrales"}


def trato_profesor(primer_nombre: str):
    """(tratamiento, seguro). seguro=False -> el nombre no está en el diccionario y conviene revisarlo."""
    n = norm(primer_nombre)
    if n in NOMBRES_F:
        return TRATOS[1], True
    if n in NOMBRES_M:
        return TRATOS[0], True
    if n.endswith("a"):
        return TRATOS[1], False
    if n.endswith("o"):
        return TRATOS[0], False
    return TRATOS[2], False


def primer_nombre(nombre: str) -> str:
    return (str(nombre).split() or [""])[0].capitalize()


def trato_jefe(nombre: str) -> str:
    n = norm(primer_nombre(nombre))
    return f"{'Estimada' if n in NOMBRES_F else 'Estimado' if n in NOMBRES_M else 'Estimado/a'} {primer_nombre(nombre)},"


def zip_paquete_envio(listos: pd.DataFrame, modalidad: str, ciclo: str, tratos: dict, progreso=None) -> bytes:
    """ZIP con: certificados/<programa>/*.pdf, jefes/*.zip, envio_profesores.csv, envio_jefes.csv y config_envio.json."""
    import json
    tipo = TIPO_AULA[modalidad]
    registros = listos.to_dict("records")
    pdfs, filas_prof, usados = [], [], set()
    for i, r in enumerate(registros, 1):
        archivo = f"Evaluacion_{_slug(r['Profesor'])}_ID_{r['ID'] or '0'}.pdf"
        ruta = f"{_slug(r['Programa'])}/{archivo}"
        while ruta in usados:
            ruta = ruta.replace(".pdf", "_2.pdf")
        usados.add(ruta)
        pdfs.append((ruta, generar_pdf(r, modalidad, ciclo)))
        primer = primer_nombre(r["Profesor"])
        trato = tratos.get(r["ID"]) or trato_profesor(primer)[0]
        filas_prof.append({"ID": r["ID"], "Profesor": r["Profesor"], "Correo": r["Correo"], "Saludo": f"{trato} {primer},",
                           "Programa": r["Programa"], "Archivo": f"certificados/{ruta}",
                           "Valoracion_0_a_5": round(r["Promedio"], 1), "Porcentaje": round(r["Porcentaje"], 1)})
        if progreso:
            progreso(i / (len(registros) + 1))
    buf, filas_jefe = BytesIO(), []
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for ruta, datos in pdfs:
            z.writestr(f"certificados/{ruta}", datos)
        for j in JEFES:  # un ZIP por jefe con los certificados de sus programas
            propios = [(rt, d) for (rt, d), r in zip(pdfs, registros) if r["Programa_cod"] in j["programas"]]
            if not propios:
                continue
            inner = BytesIO()
            with zipfile.ZipFile(inner, "w", zipfile.ZIP_DEFLATED) as zi:
                for rt, d in propios:
                    zi.writestr(rt, d)
            nombre_zip = f"jefes/{_slug(j['nombre'])}_{modalidad.lower()}_{ciclo}.zip"
            z.writestr(nombre_zip, inner.getvalue())
            progs = sorted({r["Programa"] for r in registros if r["Programa_cod"] in j["programas"]})
            filas_jefe.append({"Jefe": j["nombre"], "Correo": j["correo"], "Saludo": trato_jefe(j["nombre"]),
                               "Programas": "; ".join(progs), "N_profesores": len(propios), "Archivo": nombre_zip})
        z.writestr("envio_profesores.csv", pd.DataFrame(filas_prof).to_csv(index=False).encode("utf-8-sig"))
        z.writestr("envio_jefes.csv", pd.DataFrame(filas_jefe).to_csv(index=False).encode("utf-8-sig"))
        z.writestr("config_envio.json", json.dumps({
            "modalidad": modalidad, "ciclo": str(ciclo), "tipo_aula": tipo, "remitente": REMITENTE,
            "asunto_profesores": f"Certificado usabilidad {tipo.lower()}",
            "asunto_jefes": f"Certificados de usabilidad {tipo.lower()} · ciclo {ciclo}",
            "generado": datetime.now().strftime("%d/%m/%Y %H:%M"),
            "n_profesores": len(filas_prof), "n_jefes": len(filas_jefe)}, ensure_ascii=False, indent=2).encode("utf-8"))
        z.writestr("LEEME.txt", (f"Paquete de envío · {tipo} · ciclo {ciclo}\n\n1. Descomprima este ZIP (o déjelo así).\n"
                                 "2. En su computador (Windows, Outlook clásico abierto con el buzón " + REMITENTE + "):\n"
                                 "   python enviar_certificados.py \"ruta\\a\\este_paquete.zip\"\n"
                                 "3. El script envía primero una PRUEBA a su correo y solo continúa si usted escribe ENVIAR.\n").encode("utf-8"))
    if progreso:
        progreso(1.0)
    return buf.getvalue()


# ----------------------------------------------------------------------------
# Acceso con contraseña (antes de leer cualquier dato)
# ----------------------------------------------------------------------------
# Roles:
#   admin -> Coordinación E-learning / Subdirección académica: ve todos los programas, certificados y ajustes.
#   jefe  -> Jefe de programa: ve únicamente los programas que tiene asignados (sin certificados ni ajustes).
# Claves: la del admin puede definirse en .streamlit/secrets.toml (password = "...") o en DASHBOARD_PASSWORD;
# si no, se usa la huella SHA-256. Cada jefe tiene su propia clave guardada como huella PBKDF2 (no se puede leer);
# para cambiarla sin tocar el código, en secrets.toml:  [jefes]  "correo@ucc.edu.co" = "nueva_clave"
HASH_CLAVE = "a427ec27fe146a0770e0646f4f4c689ea95b8a34b6a623eb1f3e2d714ea4e2c3"
JEFES = [
    {"nombre": "Rubén Alexander Becerra Méndez", "correo": "ruben.becerra@ucc.edu.co", "programas": ["ADC"],
     "sal": "4f656b5e25aea942",
     "hash": "d09617e93bc1723a19d8f36ea79029c8a9f3e7567051de470e5aa90ee43290d2"},
    {"nombre": "Ángela María Samper Ortegón", "correo": "angela.sampero@ucc.edu.co", "programas": ["CIC", "ECC"],
     "sal": "04fed312dd7dbe41",
     "hash": "e1c6d864884f7b92e5892ea16fa71622a60cf08ce5805b398ea9350b75bc8cc1"},
    {"nombre": "Derly Milena Rodríguez Vargas", "correo": "derly.rodriguezv@ucc.edu.co", "programas": ["COC", "COV"],
     "sal": "6973fdb606e01165",
     "hash": "f44fc186945b50c8b9b596ce4818a8fe23c3295509ebba028a02204706a61b95"},
    {"nombre": "Bruno Pous Oviedo Nuñez", "correo": "bruno.oviedo@ucc.edu.co", "programas": ["CSC"],
     "sal": "8a74c75e4b59b06f",
     "hash": "32777b3d76e22bdc9385c6b3f909f466929561fa4c0805ba70d0dd0d09dec23a"},
    {"nombre": "Elkin Mauricio Forero", "correo": "elkin.forero@ucc.edu.co", "programas": ["DRC", "DRV"],
     "sal": "32fcea959e532383",
     "hash": "4581c6a263637ad8de5864121322349aa1a8f3b0d83f4ae127d8889b0e584d44"},
    {"nombre": "Karen Rocío Pérez Silva", "correo": "karen.perezs@ucc.edu.co", "programas": ["IAC"],
     "sal": "a1a6427de616ce25",
     "hash": "82704d37e21f51c31dfd03c1d42bd2fc5bc85da03f055f8bb28abcebd2cce120"},
    {"nombre": "Luis Enrique Gutiérrez Castaño", "correo": "luis.gutierrez@ucc.edu.co", "programas": ["IEC", "IEV"],
     "sal": "647e52dfa7bd5056",
     "hash": "47dafd96a2060afcd4ed09760422f7aacbb89ab390379fd088c60faffec5688a"},
    {"nombre": "Sandra Patricia Rodríguez Acevedo", "correo": "sandra.rodriguezac@ucc.edu.co", "programas": ["IIC", "IIV", "IIF"],
     "sal": "cc246a949dda0061",
     "hash": "89fd0755e7cd54253e88b24648d059e2a3f636345de27612dbb76b169c4ca899"},
    {"nombre": "Leonardo Molina Romero", "correo": "leonardo.molina@ucc.edu.co", "programas": ["ISC", "ISV", "ISF"],
     "sal": "443465cb1801ecd7",
     "hash": "daa7bcea83a2641220176c90ec4adab60e1ec1150578f187bf60f5b1820e53f7"},
    {"nombre": "Jannet Ortiz Aguilar", "correo": "jannet.ortiz@ucc.edu.co", "programas": ["ITC"],
     "sal": "39da87681443b345",
     "hash": "07de4e97c8ce608fc85bd5c287ae3c4a25684177d2b0894670ddbec1e8b78674"},
    {"nombre": "Sandra Cristina Castro Becerra", "correo": "sandra.castro@ucc.edu.co", "programas": ["MCC", "MRC"],
     "sal": "5fc05930527cc16d",
     "hash": "a2b4122c863e8c703f761caf1e84081bab845ea043a6913a90d0cd3c99264819"},
    {"nombre": "Martha Gladys López Fajardo", "correo": "martha.lopez@ucc.edu.co", "programas": ["ODC"],
     "sal": "4f004140ebbac6a9",
     "hash": "2ae3ea252618a8cd66c3b2b1780bd9b707846c0fde61da8985905cdf8d8c643d"},
    {"nombre": "Lizeth Katherine Bohorquez Gomez", "correo": "lizeth.bohorquezg@ucc.edu.co", "programas": ["PSC"],
     "sal": "fb93e61a8f3f2ef8",
     "hash": "093d478af4e747cfb15c5a7f62aaa222085973662ee25c9ee0ab5232e2e40f3c"},
    {"nombre": "Daniel Ricardo Barrera Rojas", "correo": "daniel.barrera@ucc.edu.co", "programas": ["TAC", "TIC"],
     "sal": "afbada0ce1e121ef",
     "hash": "ac6cfe3245147bdbb21b76536d3fb9a95f53bc042a611f33f6a226031c41eb22"},
]


def hash_clave(clave: str, sal: str) -> str:
    return hashlib.pbkdf2_hmac("sha256", clave.encode(), bytes.fromhex(sal), 120_000).hex()


def verificar_clave(clave: str) -> bool:
    try:
        secreto = st.secrets.get("password")
    except Exception:
        secreto = None
    secreto = secreto or os.environ.get("DASHBOARD_PASSWORD")
    if secreto:
        return hmac.compare_digest(clave.encode(), str(secreto).encode())
    return hmac.compare_digest(hashlib.sha256(clave.encode()).hexdigest(), HASH_CLAVE)


def verificar_jefe(j: dict, clave: str) -> bool:
    try:
        cambio = (st.secrets.get("jefes") or {}).get(j["correo"])
    except Exception:
        cambio = None
    if cambio:
        return hmac.compare_digest(clave.encode(), str(cambio).encode())
    return hmac.compare_digest(hash_clave(clave, j["sal"]), j["hash"])


USUARIO_ADMIN = "Coordinación / Subdirección académica"
CSS_LOGIN = """
<style>
.stApp {background:radial-gradient(circle at 14% 16%, rgba(255,255,255,.07) 0 11%, transparent 11.3%),
        radial-gradient(circle at 90% 80%, rgba(255,255,255,.06) 0 19%, transparent 19.3%),
        linear-gradient(160deg,#0a2540,#061a2e);}
[data-testid="stHeader"] {background:transparent;}
[data-testid="stForm"] {background:#ffffff; border:none; border-radius:18px; padding:2rem 2.2rem;
        box-shadow:0 14px 44px rgba(0,0,0,.5);}
[data-testid="stForm"] label p {color:#1f2937 !important; font-size:.78rem; font-weight:700; letter-spacing:.05em;
        text-transform:uppercase;}
[data-testid="stForm"] input {background:#ffffff !important; color:#111827 !important;}
[data-testid="stForm"] [data-baseweb="input"] {background:#f6faea !important; border:1.5px solid #c5db8a; border-radius:12px;}
[data-testid="stForm"] [data-baseweb="select"] * {color:#111827 !important;}
[data-testid="stForm"] [data-testid="stFormSubmitButton"] {width:100%;}
[data-testid="stForm"] [data-testid="stFormSubmitButton"] button {background:#bed630; color:#1f2937; border:none;
        font-weight:800; border-radius:12px; padding:.6rem 0; width:100%;}
[data-testid="stForm"] [data-testid="stFormSubmitButton"] button:hover {background:#a9c21f;}
.login-top {display:flex; justify-content:space-between; align-items:center; margin-bottom:.6rem;}
.login-top img {height:62px;}
.login-tit {color:#0b2a43 !important; font-weight:800; font-size:1.3rem; margin:.2rem 0 .1rem;}
.login-sub {color:#5b6b7a !important; font-size:.9rem; margin-bottom:1rem;}
.login-pie {text-align:center; color:#9fb3c8; font-size:.8rem; margin-top:1.2rem;}
</style>
"""


def logo_html(archivo: str, b64: str, alto: int = 56) -> str:
    ruta = Path(__file__).resolve().parent / archivo
    datos = ruta.read_bytes() if ruta.exists() else base64.b64decode(b64)
    mime = "image/png" if archivo.lower().endswith("png") else "image/jpeg"
    return f'<img src="data:{mime};base64,{base64.b64encode(datos).decode()}" style="height:{alto}px">'


def logos_html(alto: int = 56) -> str:
    return logo_html("Imagen1.png", LOGO1_B64, alto) + logo_html("Imagen2.jpg", LOGO2_B64, alto)


def pedir_clave():
    if st.session_state.get("rol"):
        return
    st.markdown(CSS_LOGIN, unsafe_allow_html=True)
    _, centro, _ = st.columns([1, 1.15, 1])
    with centro:
        st.write("")
        with st.form("login"):
            st.markdown(f'<div class="login-top">{logos_html(62)}</div>'
                        '<div class="login-tit">Seguimiento académico</div>'
                        '<div class="login-sub">Universidad Cooperativa de Colombia · Campus Bogotá</div>',
                        unsafe_allow_html=True)
            nombre = st.selectbox("Usuario", [USUARIO_ADMIN] + [j["nombre"] for j in JEFES])
            clave = st.text_input("Contraseña", type="password")
            entrar = st.form_submit_button("Ingresar")
        if entrar:
            jefe = next((j for j in JEFES if j["nombre"] == nombre), None)
            if jefe is not None and verificar_jefe(jefe, clave):
                st.session_state.update(rol="jefe", usuario=jefe["nombre"], programas=jefe["programas"])
                st.rerun()
            if jefe is None and verificar_clave(clave):
                st.session_state.update(rol="admin", usuario="Coordinación / Subdirección", programas=None)
                st.rerun()
            time.sleep(1)  # frena intentos repetidos
            st.error("Usuario o contraseña incorrectos.")
        st.markdown('<div class="login-pie">Acceso restringido · Educación Digital UCC</div>', unsafe_allow_html=True)
    st.stop()

pedir_clave()
rol = st.session_state["rol"]
es_admin = rol == "admin"
usuario = st.session_state["usuario"]

# ----------------------------------------------------------------------------
# Bienvenida y carga del archivo
# ----------------------------------------------------------------------------
st.markdown('<div class="hero"><div><h1>Bienvenido al dashboard de seguimiento académico de la UCC</h1>'
            '<p>Siga los tres pasos para ver el informe: modalidad, ciclo y programa.</p></div>'
            f'<div class="hero-logos">{logos_html(54)}</div></div>', unsafe_allow_html=True)


def paso(n: int, texto: str):
    st.markdown(f'<div class="paso"><span class="n">{n}</span><span>{texto}</span></div>', unsafe_allow_html=True)

ruta_excel = os.environ.get("DASHBOARD_EXCEL_RUTA", RUTA_EXCEL)
with st.sidebar:
    st.header("📂 Datos")
    if st.button("🔄 Actualizar datos", help="Vuelve a descargar el Excel ahora. Si no, se actualiza solo "
                                             f"cada {MINUTOS_CACHE} minutos."):
        st.cache_data.clear()
    archivo = None
    if es_admin:
        with st.expander("Usar otro archivo (opcional)"):
            archivo = st.file_uploader("Sube un Excel de seguimiento", type=["xlsx", "xlsm"])

contenido, origen, avisos_fuente, detalle = None, "", [], ""
if archivo is not None:
    contenido, origen = archivo.getvalue(), f"Archivo subido: {archivo.name}"
else:
    enlace = obtener_enlace()
    if enlace:
        try:
            contenido, t, via = descargar_excel(enlace)
            origen = f"SharePoint · descargado {t:%d/%m/%Y %H:%M}"
        except Exception as e:
            avisos_fuente.append("No se pudo descargar el Excel desde SharePoint.")
            detalle = str(e)
    if contenido is None:
        contenido, info = leer_local(ruta_excel)
        if contenido is not None:
            origen = f"Excel sincronizado (copia local) · modificado {info:%d/%m/%Y %H:%M}"
        elif info == "bloqueado":
            avisos_fuente.append("El Excel local está en uso o sincronizándose.")
        elif Path(ARCHIVO_POR_DEFECTO).exists():
            contenido, origen = Path(ARCHIVO_POR_DEFECTO).read_bytes(), f"Archivo local: {ARCHIVO_POR_DEFECTO}"
if contenido is None:
    for a in avisos_fuente:
        st.error(a)
    st.info("No fue posible obtener el Excel. Pulse «🔄 Actualizar datos» en unos segundos o suba el archivo "
            "manualmente desde la barra lateral («Usar otro archivo»).")
if avisos_fuente and (contenido is None or detalle):
    if contenido is not None:
        st.warning(avisos_fuente[0] + " Se está usando la copia local; los datos podrían no estar al día.")
    if detalle and es_admin:
        with st.expander("🔍 Ver detalle técnico de la descarga"):
            st.code(detalle)
if contenido is None:
    st.stop()
with st.sidebar:
    st.caption(f"✅ {origen}")
    st.caption(f"👤 {usuario} · {'Administrador' if es_admin else 'Jefe de programa'}")
    if st.button("🔒 Cerrar sesión"):
        st.session_state.clear()
        st.rerun()

try:
    base, meta = cargar_datos(contenido)
except Exception as e:
    st.error(f"No se pudo leer el archivo: {e}")
    st.stop()
for a in meta["avisos"]:
    st.warning(a)
if es_admin and meta.get("avisos_excel"):  # avisos técnicos sobre las fórmulas del Excel (solo admin)
    with st.expander(f"🧮 {len(meta['avisos_excel'])} aviso(s) sobre fórmulas del Excel · "
                     "no afectan los resultados del dashboard"):
        st.caption("El dashboard detectó porcentajes del Excel que no cuadran con los criterios y los recalculó "
                   "directamente desde los criterios. Al corregir las fórmulas en el Excel, estos avisos desaparecen.")
        for a in meta["avisos_excel"]:
            st.markdown("- " + a)
if base.empty:
    st.error("No se encontraron aulas. Revise el panel de diagnóstico de la barra lateral.")
    st.stop()

if not es_admin:  # el jefe de programa solo ve sus programas
    base = base[base["Programa_cod"].isin(st.session_state.get("programas") or [])]
    if base.empty:
        st.warning("No hay aulas registradas para sus programas en el archivo actual.")
        st.stop()
    st.info(f"👋 Hola, **{usuario}**. Está viendo únicamente: " + ", ".join(sorted(map(str, base["Programa"].unique()))) + ".")
fuente = "Columnas del Excel"
if es_admin:
    with st.sidebar:
        with st.expander("⚙️ Ajustes avanzados"):
            fuente = st.radio("Fuente de los % por fase", ["Columnas del Excel", "Recalculados desde los criterios"],
                              help="El Excel no cuenta 'Sí' con tilde ni 'Intermedio' como cumplidos; al recalcular, "
                                   "'Sí' = Si e 'Intermedio' = Incompleto (medio punto).")
        with st.expander("🧪 Diagnóstico de columnas"):
            st.json(meta["diag"])
usar_excel = fuente.startswith("Columnas")

# ----------------------------------------------------------------------------
# Pasos 1-3: modalidad -> ciclo -> programa
# ----------------------------------------------------------------------------
paso(1, "Seleccione la modalidad a revisar")
opciones_mod = [m for m in ("Extendida", "Virtual") if m in set(base["Modalidad"])]
mod = st.radio("Modalidad", opciones_mod, index=None, horizontal=True, label_visibility="collapsed",
               format_func=lambda m: NOMBRES_MOD.get(m, m))
if mod is None:
    st.info("👆 Elija una modalidad para continuar.")
    st.stop()

base_m = base[base["Modalidad"] == mod]
n_ciclo = base_m["Ciclo"].value_counts()
paso(2, "Seleccione el ciclo a revisar")
ciclo = st.selectbox("Ciclo", sorted(n_ciclo.index, reverse=True), index=None, key=f"ciclo_{mod}",
                     placeholder="Elija un ciclo", label_visibility="collapsed",
                     format_func=lambda c: f"{c}  ·  {n_ciclo[c]} aulas")
if ciclo is None:
    st.info("👆 Elija un ciclo para ver el informe.")
    st.stop()

base_c = base_m[base_m["Ciclo"] == ciclo]
paso(3, "Seleccione el programa (opcional)")
prog = st.selectbox("Programa", [TODOS] + sorted(map(str, base_c["Programa"].unique())),
                    key=f"prog_{mod}_{ciclo}", label_visibility="collapsed",
                    format_func=lambda x: ("Todos los programas" if es_admin else "Todos mis programas") if x == TODOS else x)
d_p = base_c if prog == TODOS else base_c[base_c["Programa"] == prog]
prog_txt = ("todos los programas" if es_admin else "todos sus programas") if prog == TODOS else f"el programa {prog}"
st.divider()

# ----------------------------------------------------------------------------
# Estado de las fases
# ----------------------------------------------------------------------------
cov, actual, est_f = estado_fases(d_p)
if actual == 0:
    st.warning(f"Las {len(d_p)} aulas de {prog_txt} aún no tienen ninguna fase revisada en el ciclo {ciclo}.")
    st.stop()
pills = "".join(f'<span class="pill">{ico} <b>Fase {k}:</b> {txt}</span>' for k, (ico, txt) in est_f.items())
st.markdown(f"#### 📅 Fase actual revisada: Fase {actual}", help="Última fase con revisión en (casi) todas las aulas.")
st.markdown(pills, unsafe_allow_html=True)

revisadas = [k for k in (1, 2, 3) if cov[k] > 0]
if len(revisadas) > 1:
    opc = [f"Fase {k}" for k in revisadas] + ["Todas las fases revisadas (acumulado)"]
    eleg = st.radio("Fase que desea analizar", opc, horizontal=True, index=opc.index(f"Fase {actual}")
                    if actual in revisadas else 0, key=f"fase_{mod}_{ciclo}_{prog}")
    fase_vista = 0 if eleg.startswith("Todas") else int(eleg[-1])
else:
    fase_vista = revisadas[0]
fase_txt = "todas las fases revisadas" if fase_vista == 0 else f"Fase {fase_vista}"
fase_ref = fase_txt if fase_vista == 0 else f"la {fase_txt}"

df = calcular(d_p, usar_excel, fase_vista)
dr = df[df["Revisado"]].copy()
sin_rev = df[~df["Revisado"]]
if dr.empty:
    st.warning(f"No hay aulas revisadas en {fase_ref} para {prog_txt}.")
    st.stop()

# ----------------------------------------------------------------------------
# Mensaje informativo + tarjetas (KPI)
# ----------------------------------------------------------------------------
prom = dr["Cumplimiento"].mean()
cuenta = dr["Nivel"].value_counts()
st.info(f"📌 En **{prog_txt}** hay **{len(dr)} aula{'s' if len(dr) != 1 else ''}** revisada{'s' if len(dr) != 1 else ''} en **{fase_ref}** (ciclo {ciclo}) con un "
        f"cumplimiento promedio de **{prom:.1f}%**. "
        + (f"Otras {len(sin_rev)} aulas todavía no se han revisado en esta fase." if len(sin_rev) else
           "Todas las aulas del ciclo ya fueron revisadas en esta fase."))

sig = (mod, ciclo, prog, fase_vista)
if st.session_state.get("sig") != sig:           # al cambiar la selección se limpia el detalle
    st.session_state["sig"], st.session_state["nivel"] = sig, None

DESC = {"completas": f"Cumplen el 100% de los criterios de {fase_ref}",
        "avance": f"Cumplen entre 50% y 99% de los criterios de {fase_ref}",
        "criticas": "Cumplen menos del 50% (sin contar las aulas vacías)",
        "vacias": "0% de cumplimiento: ningún criterio cumplido"}
cols_k = st.columns(4)
for col, (clave, (ico, titulo, color, fondo)) in zip(cols_k, NIVELES.items()):
    n = int(cuenta.get(clave, 0))
    act = " act" if st.session_state.get("nivel") == clave else ""
    with col:
        st.markdown(f'<div class="kpi{act}" style="--c:{color}; --bg:{fondo}">'
                    f'<div class="kpi-t">{ico} {titulo}</div><div class="kpi-d">{DESC[clave]}</div>'
                    f'<div class="kpi-v" style="color:{color}">{n}</div>'
                    f'<div class="kpi-s">{n / len(dr):.0%} de las aulas revisadas</div></div>',
                    unsafe_allow_html=True)
        st.button("Ver estas aulas ▸", key=f"btn_{clave}", on_click=lambda c=clave: st.session_state.update(nivel=c))

nivel = st.session_state.get("nivel")
if nivel is None:
    st.caption("👆 Haga clic en «Ver estas aulas» de una tarjeta para ver el detalle de esos cursos.")
else:
    ico, titulo = NIVELES[nivel][:2]
    sel = dr[dr["Nivel"] == nivel]
    st.subheader(f"{ico} {titulo}: {len(sel)} aulas · {prog_txt} · ciclo {ciclo} · {fase_txt}")
    if sel.empty:
        st.success("No hay aulas en este nivel.")
    else:
        mostrar_df(tabla_aulas(sel, extra=(["Hasta fase"] if fase_vista == 0 else [])), column_config=CFG_TABLA)
if len(sin_rev):
    with st.expander(f"🕓 {len(sin_rev)} aula(s) sin revisión en {fase_ref}"):
        mostrar_df(sin_rev[["Profesor", "Curso", "Seccion", "Programa"]].rename(columns=COL))
st.divider()

_tabs = st.tabs(["📊 Análisis por criterio", "👩‍🏫 Cumplimiento por profesor", "📥 Exportar"]
                + (["📜 Certificados"] if es_admin else []))
tab1, tab2, tab3 = _tabs[:3]
tab4 = _tabs[3] if es_admin else None

# ----------------------------------------------------------------------------
# Análisis por criterio
# ----------------------------------------------------------------------------
with tab1:
    fc = meta["fase_crit"]
    crits = [c for m in dr["Modalidad"].unique() for c in meta["criterios"].get(m, [])]
    crits = sorted(dict.fromkeys(crits), key=lambda c: fc[c])
    if fase_vista:
        crits = [c for c in crits if fc[c] == fase_vista]
    crits = [c for c in crits if c in dr.columns and dr[c].notna().any()]
    if not crits:
        st.info("No hay criterios evaluados con la selección actual.")
    else:
        ids = ["Modalidad", "Ciclo", "Etiqueta", "Curso", "Profesor", "Programa"]
        largo = dr.melt(id_vars=ids, value_vars=crits, var_name="Criterio", value_name="Estado").dropna(subset=["Estado"])
        cnt = largo.groupby(["Criterio", "Estado"]).size().reset_index(name="Cursos")
        cnt["% de cursos"] = cnt["Cursos"] / cnt.groupby("Criterio")["Cursos"].transform("sum") * 100
        fig = px.bar(cnt, x="% de cursos", y="Criterio", color="Estado", orientation="h", hover_data=["Cursos"],
                     color_discrete_map=COLORES_ESTADO,
                     category_orders={"Estado": ["Si", "Incompleto", "No"], "Criterio": crits[::-1]},
                     title=f"% de cursos por estado en cada criterio · {fase_txt} · {prog_txt}")
        fig.update_layout(height=max(380, 30 * len(crits) + 120), yaxis_title=None, xaxis_range=[0, 100])
        mostrar_fig(fig)

        st.subheader("¿Qué cursos carecen de un criterio específico?")
        c1, c2, c3 = st.columns([2, 2, 2])
        criterio = c1.selectbox("Criterio", crits)
        estados = c2.multiselect("Estados a revisar", ["No", "Incompleto", "Si"], default=["No", "Incompleto"])
        agrupar = c3.radio("Agrupar gráfico por", ["Programa", "Profesor"], horizontal=True)
        sub = largo[(largo["Criterio"] == criterio) & largo["Estado"].isin(estados)]
        if sub.empty:
            st.success(f"Todos los cursos revisados cumplen con «{criterio}».")
        else:
            g = sub.groupby([agrupar, "Estado"]).size().reset_index(name="Cursos")
            orden = g.groupby(agrupar)["Cursos"].sum().nlargest(20).index
            fig = px.bar(g[g[agrupar].isin(orden)], x="Cursos", y=agrupar, color="Estado", orientation="h",
                         color_discrete_map=COLORES_ESTADO, title=f"«{criterio}» por {agrupar.lower()} (top 20)")
            fig.update_layout(yaxis={"categoryorder": "total ascending"}, yaxis_title=None)
            mostrar_fig(fig)
            mostrar_df(sub[["Profesor", "Curso", "Programa", "Estado"]].rename(columns={"Estado": "Estado del criterio"}))

# ----------------------------------------------------------------------------
# Cumplimiento por profesor (depende del programa elegido arriba)
# ----------------------------------------------------------------------------
with tab2:
    vista = "Profesor"
    if prog == TODOS:
        vista = st.radio("Agrupar por", ["Profesor", "Programa"], horizontal=True)
    st.caption(f"Cumplimiento en {fase_ref} · {prog_txt} · ciclo {ciclo}")
    res = resumen_profesor(dr, vista)
    peor = res.head(20).sort_values("Cumplimiento promedio (%)", ascending=False)
    fig = px.bar(peor, x="Cumplimiento promedio (%)", y=vista, orientation="h", color="Cumplimiento promedio (%)",
                 color_continuous_scale=["#dc2626", "#f59e0b", "#16a34a"], range_color=[0, 100],
                 title=f"Menor cumplimiento promedio por {vista.lower()} (máx. 20)")
    fig.update_layout(height=max(350, 28 * len(peor) + 120), yaxis_title=None, xaxis_range=[0, 100],
                      coloraxis_showscale=False)
    mostrar_fig(fig)
    mostrar_df(res, column_config={"Cumplimiento promedio (%)": st.column_config.ProgressColumn(
        "Cumplimiento promedio (%)", min_value=0, max_value=100, format="%.1f%%")})

    st.subheader(f"Detalle de aulas por {vista.lower()}")
    elegido = st.selectbox(f"Seleccione un {vista.lower()}", res[vista].tolist())
    mostrar_df(tabla_aulas(dr[dr[vista] == elegido]), column_config=CFG_TABLA)

# ----------------------------------------------------------------------------
# Exportar
# ----------------------------------------------------------------------------
with tab3:
    st.subheader("Exportar reporte de aulas")
    st.caption("Elija qué incluir. Si deja un filtro vacío, se incluyen todas las opciones.")
    sg = f"{mod}_{ciclo}_{prog}"
    e1, e2, e3 = st.columns(3)
    m_sel = e1.multiselect("Modalidad", opciones_mod, default=[mod], key=f"em_{sg}",
                           format_func=lambda m: NOMBRES_MOD.get(m, m)) or opciones_mod
    d_e = base[base["Modalidad"].isin(m_sel)]
    ciclos_e = sorted(d_e["Ciclo"].unique(), reverse=True)
    c_sel = e2.multiselect("Ciclo", ciclos_e, default=[ciclo] if ciclo in ciclos_e else [],
                           key=f"ec_{sg}_{'-'.join(m_sel)}", placeholder="Todos") or ciclos_e
    d_e = d_e[d_e["Ciclo"].isin(c_sel)]
    progs_e = sorted(map(str, d_e["Programa"].unique()))
    p_sel = e3.multiselect("Programa", progs_e, default=[prog] if prog in progs_e else [],
                           key=f"ep_{sg}_{'-'.join(m_sel)}_{'-'.join(c_sel)}", placeholder="Todos") or progs_e
    d_e = d_e[d_e["Programa"].isin(p_sel)]

    e4, e5 = st.columns(2)
    op_f = ["Todas las fases revisadas (acumulado)", "Fase 1", "Fase 2", "Fase 3"]
    f_sel = e4.selectbox("Fase a evaluar", op_f, index=fase_vista, key=f"ef_{sg}_{fase_vista}")
    fase_e = op_f.index(f_sel)
    n_sel = e5.multiselect("Niveles de cumplimiento a incluir", list(NIVELES), key="en",
                           default=["avance", "criticas", "vacias"], format_func=lambda k: TXT_NIVEL[k])

    ex_all = calcular(d_e, usar_excel, fase_e)
    ex = ex_all[ex_all["Revisado"] & ex_all["Nivel"].isin(n_sel)].sort_values(["Cumplimiento", "Profesor"])
    st.caption(f"{len(ex)} aula(s) cumplen los filtros elegidos.")
    if ex.empty:
        st.info("No hay aulas para exportar con esos filtros.")
    else:
        reporte = ex[["Modalidad", "Ciclo", "Programa", "Profesor", "Curso", "ID_Curso", "Seccion", "Nivel_txt",
                      "Cumplimiento", "Pendientes", "Criterios_No", "Criterios_Inc", "Hasta fase", "Acum_100",
                      "Observacion", "Ultima_Revision"]].rename(columns=COL)
        reporte["Modalidad"] = reporte["Modalidad"].map(NOMBRES_MOD)
        resumen = resumen_profesor(ex)
        sin = ex_all[~ex_all["Revisado"]][["Modalidad", "Ciclo", "Programa", "Profesor", "Curso", "Seccion"]].rename(columns=COL)
        mostrar_df(reporte, column_config=CFG_TABLA)
        sello = datetime.now().strftime("%Y%m%d_%H%M")
        b1, b2, _ = st.columns([1, 1, 3])
        b1.download_button("⬇️ Descargar Excel",
                           a_excel({"Aulas": reporte, "Resumen por profesor": resumen, "Sin revisar": sin}),
                           f"reporte_aulas_{sello}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        b2.download_button("⬇️ Descargar CSV", reporte.to_csv(index=False).encode("utf-8-sig"),
                           f"reporte_aulas_{sello}.csv", "text/csv")

# ----------------------------------------------------------------------------
# Certificados (PDF por profesor) · solo Coordinación / Subdirección
# ----------------------------------------------------------------------------
if not es_admin:
    st.stop()
with tab4:
    st.subheader("📜 Crear certificados de profesores")
    st.caption(f"Se genera un PDF por profesor con el resultado de sus {NOMBRES_MOD[mod].lower()} del ciclo {ciclo}. "
               "Solo se certifica a quienes tienen **todas** sus aulas con las 3 fases revisadas.")
    try:
        import reportlab  # noqa: F401
        reportlab_ok = True
    except ImportError:
        reportlab_ok = False
        st.error("Falta la librería para crear PDF. Instálela con:  pip install reportlab")
    if reportlab_ok:
        progs_c = sorted(map(str, base_c["Programa"].unique()))
        sel_p = st.multiselect("Programas a certificar", progs_c, default=[prog] if prog != TODOS else [],
                               placeholder="Todos los programas", key=f"cp_{mod}_{ciclo}_{prog}") or progs_c
        cert = datos_certificados(base_c[base_c["Programa"].isin(sel_p)], mod, meta["criterios"].get(mod, []))
        listos, pend_c = cert[cert["Listo"]], cert[~cert["Listo"]]
        m1, m2, m3 = st.columns(3)
        m1.metric("✅ Certificados listos", len(listos))
        m2.metric("🕓 Pendientes (fases sin revisar)", len(pend_c))
        m3.metric("📧 Listos sin correo registrado", int((listos["Correo"] == "").sum()) if len(listos) else 0)

        if listos.empty:
            st.info("Todavía no hay profesores con todas sus aulas revisadas en las 3 fases para esta selección.")
        else:
            vista = listos[["Programa", "Profesor", "ID", "N_aulas", "Promedio", "Porcentaje", "Correo"]].rename(columns={
                "N_aulas": "N.º de aulas", "Promedio": "Valoración general (0 a 5)", "Porcentaje": "Cumplimiento (%)"})
            vista = vista.round({"Valoración general (0 a 5)": 1, "Cumplimiento (%)": 1}).sort_values(["Programa", "Profesor"])
            mostrar_df(vista, column_config={"Cumplimiento (%)": st.column_config.ProgressColumn(
                "Cumplimiento (%)", min_value=0, max_value=100, format="%.1f%%")})

            sig = (mod, ciclo, tuple(sel_p), usar_excel)
            if st.button(f"📦 Generar {len(listos)} certificados (ZIP)", type="primary"):
                barra = st.progress(0.0, text="Creando PDF…")
                datos_zip = zip_certificados(listos, mod, ciclo, lambda p: barra.progress(p, text="Creando PDF…"))
                barra.empty()
                st.session_state["zip_cert"] = (sig, datos_zip)
            guardado = st.session_state.get("zip_cert")
            if guardado and guardado[0] == sig:
                st.success("Listo. El ZIP trae una carpeta por programa y el listado con los correos.")
                st.download_button("⬇️ Descargar certificados (ZIP)", guardado[1],
                                   f"certificados_{mod.lower()}_{ciclo}_{datetime.now():%Y%m%d_%H%M}.zip",
                                   "application/zip")
            st.divider()
            st.markdown(f"#### ✉️ Paquete de envío por correo · {NOMBRES_MOD[mod]} · ciclo {ciclo}")
            st.caption("Crea los PDF, un ZIP por jefe de programa y los listados que lee el script local "
                       "`enviar_certificados.py`. El correo sale desde su computador con Outlook: aquí no se guarda "
                       "ninguna contraseña. Aulas extendidas y virtuales se empaquetan por separado; para el otro envío "
                       "cambie la modalidad arriba.")
            base_tr = listos[["ID", "Profesor"]].copy()
            base_tr["Primer"] = base_tr["Profesor"].map(primer_nombre)
            base_tr["Sugerido"] = base_tr["Primer"].map(lambda n: trato_profesor(n)[0])
            base_tr["Seguro"] = base_tr["Primer"].map(lambda n: trato_profesor(n)[1])
            dud = base_tr[~base_tr["Seguro"]].drop_duplicates("Primer")
            tratos = dict(zip(base_tr["ID"], base_tr["Sugerido"]))
            if len(dud):
                with st.expander(f"🔎 Revisar {len(dud)} saludo(s) dudoso(s) (nombres que no están en el diccionario)"):
                    st.caption("Estimado/Estimada se elige con un diccionario de nombres. Estos nombres no estaban: "
                               "confirme o corrija el saludo. Aplica a todos los profesores con ese primer nombre.")
                    ed = st.data_editor(dud[["Primer", "Profesor", "Sugerido"]].rename(columns={"Sugerido": "Saludo"}),
                                        hide_index=True, disabled=["Primer", "Profesor"], key=f"saludos_{mod}_{ciclo}",
                                        column_config={"Saludo": st.column_config.SelectboxColumn("Saludo", options=TRATOS,
                                                                                                   required=True)})
                    elegido = dict(zip(ed["Primer"], ed["Saludo"]))
                    tratos = {i: (elegido.get(p, s_)) for i, p, s_ in zip(base_tr["ID"], base_tr["Primer"], base_tr["Sugerido"])}
            jefes_vista = pd.DataFrame([{"Jefe de programa": j["nombre"], "Correo": j["correo"],
                                         "Profesores con certificado": int(listos["Programa_cod"].isin(j["programas"]).sum())}
                                        for j in JEFES])
            jefes_vista = jefes_vista[jefes_vista["Profesores con certificado"] > 0]
            st.markdown(f"**{len(listos)} correos a profesores** (los que no tienen correo registrado el script los omite y los "
                        f"deja anotados) y **{len(jefes_vista)} correos a jefes de programa**, cada uno con el ZIP de sus programas.")
            mostrar_df(jefes_vista)
            sig_p = (mod, ciclo, tuple(sel_p), usar_excel, tuple(sorted(tratos.items())))
            if st.button(f"📦 Generar paquete de envío ({NOMBRES_MOD[mod].split(' (')[0].lower()})"):
                barra = st.progress(0.0, text="Creando certificados y paquete…")
                datos_p = zip_paquete_envio(listos, mod, ciclo, tratos, lambda p: barra.progress(p, text="Creando certificados y paquete…"))
                barra.empty()
                st.session_state["paquete_envio"] = (sig_p, datos_p)
            guardado_p = st.session_state.get("paquete_envio")
            if guardado_p and guardado_p[0] == sig_p:
                st.success("Paquete listo. Descárguelo y ejecute `enviar_certificados.py` en su computador.")
                st.download_button("⬇️ Descargar paquete de envío (ZIP)", guardado_p[1],
                                   f"paquete_envio_{mod.lower()}_{ciclo}_{datetime.now():%Y%m%d_%H%M}.zip", "application/zip")
            with st.expander("👁️ Ver un certificado de ejemplo antes de generar todos"):
                ej = st.selectbox("Profesor", listos.index, format_func=lambda i: f"{listos.at[i, 'Profesor']} · {listos.at[i, 'Programa']}")
                st.download_button("⬇️ Descargar este certificado (PDF)", generar_pdf(listos.loc[ej].to_dict(), mod, ciclo),
                                   f"Evaluacion_{_slug(listos.at[ej, 'Profesor'])}.pdf", "application/pdf")
        if len(pend_c):
            with st.expander(f"🕓 {len(pend_c)} profesor(es) sin certificado todavía"):
                p = pend_c[["Programa", "Profesor", "N_aulas", "N_completas"]].copy()
                p["Aulas con las 3 fases revisadas"] = p["N_completas"].astype(str) + " de " + p["N_aulas"].astype(str)
                mostrar_df(p[["Programa", "Profesor", "Aulas con las 3 fases revisadas"]].sort_values(["Programa", "Profesor"]))
