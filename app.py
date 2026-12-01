"""
Usuarios del SIA · Tablero de cuentas por Unidad Operativa y Rol
Alimentación para el Bienestar · Dirección Comercial

Ejecutar:   streamlit run app.py

Origen de los datos (en este orden):
  1. OneDrive / SharePoint: si en los secretos (.streamlit/secrets.toml o "Secrets" en
     Streamlit Community Cloud) existe [usuarios_sia] link = "...", el Excel se descarga de ahí
     y se vuelve a descargar solo cada [usuarios_sia] minutos (10 por omisión).
  2. El archivo "Usuarios_SIA_Detalle.xlsx" junto a este archivo.

Se lee la hoja "Usuarios SIA" (o la primera que tenga la columna "ID Usuario"); la fila de
encabezados se busca sola. Diseño estilo Mosaic con la paleta institucional.
"""
import base64
import io
from contextlib import contextmanager
from datetime import datetime
from html import escape
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit
from zoneinfo import ZoneInfo

import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st

# ──────────────────────────────────────────────────────────────
# CONFIGURACIÓN
# ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Usuarios SIA · Alimentación para el Bienestar",
    page_icon=":material/group:",
    layout="wide",
    initial_sidebar_state="collapsed",
)

CARPETA = Path(__file__).parent
ARCHIVO = CARPETA / "Usuarios_SIA_Detalle.xlsx"
SECRETO = "usuarios_sia"   # sección de los secretos con el vínculo de OneDrive de este Excel

try:
    ZONA = ZoneInfo("America/Mexico_City")
except Exception:  # noqa: BLE001  (Windows sin el paquete tzdata)
    ZONA = None


def ahora():
    return datetime.now(ZONA) if ZONA else datetime.now()


MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
         "agosto", "septiembre", "octubre", "noviembre", "diciembre"]

# Paleta institucional gob.mx
GUINDA, GUINDA_MED = "#611232", "#9D2449"
VERDE_MED, VERDE_CLARO = "#235B4E", "#3E8E7E"
ORO, ORO_CLARO = "#A57F2C", "#BC955C"
AZUL = "#2E6B9E"
P626, P7420, P1255_60, P1255 = "#1E5B4F", "#9B2247", "#CFB579", "#A57F2C"
P627, P7421, P7402 = "#002F2A", "#611232", "#E6D194"
CLAROS = {P1255_60, P7402}
BANDA, DORADO = "#4A0E25", "#BC955C"

LOGO = f"""<svg width="46" height="46" viewBox="0 0 120 120" aria-label="Alimentación para el Bienestar" role="img">
<defs>
 <linearGradient id="lg-c" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#EAD39B"/><stop offset="1" stop-color="#C9A563"/></linearGradient>
 <linearGradient id="lg-o" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#C99A3F"/><stop offset="1" stop-color="#8F6A22"/></linearGradient>
 <clipPath id="lg-k"><rect x="28" y="8" width="64" height="84"/></clipPath>
</defs>
<g clip-path="url(#lg-k)">
 <rect x="28" y="8" width="64" height="84" fill="url(#lg-c)"/>
 <path stroke="{BANDA}" stroke-width="2.4"
  d="M60 60 L20 40 M60 60 L20 10 M60 60 L42 0 M60 60 L60 0 M60 60 L78 0 M60 60 L100 10 M60 60 L100 40"/>
 <circle cx="60" cy="58" r="17" fill="url(#lg-o)" stroke="{BANDA}" stroke-width="2.6"/>
 <g stroke="{BANDA}" stroke-width="2.6">
  <path d="M20 56 C40 58 54 70 60 96 L20 96 Z" fill="url(#lg-c)"/><path d="M100 56 C80 58 66 70 60 96 L100 96 Z" fill="url(#lg-c)"/>
  <path d="M20 66 C38 68 52 78 60 96 L20 96 Z" fill="#B88A3A"/><path d="M100 66 C82 68 68 78 60 96 L100 96 Z" fill="#B88A3A"/>
  <path d="M20 76 C36 78 50 86 60 96 L20 96 Z" fill="url(#lg-c)"/><path d="M100 76 C84 78 70 86 60 96 L100 96 Z" fill="url(#lg-c)"/>
  <path d="M20 85 C34 87 48 91 60 96 L20 96 Z" fill="#B88A3A"/><path d="M100 85 C86 87 72 91 60 96 L100 96 Z" fill="#B88A3A"/>
 </g>
</g>
<path d="M14 93 Q60 116 106 89 Q62 106 14 93 Z" fill="url(#lg-o)"/>
</svg>"""

# Íconos de línea (trazos de Lucide, licencia ISC)
ICONOS = {
    "usuarios": '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/>'
                '<path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>',
    "activo": '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/>'
              '<polyline points="16 11 18 13 22 9"/>',
    "inactivo": '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/>'
                '<line x1="17" x2="22" y1="8" y2="13"/><line x1="22" x2="17" y1="8" y2="13"/>',
    "unidad": '<path d="M6 22V4a2 2 0 0 1 2-2h8a2 2 0 0 1 2 2v18Z"/><path d="M6 12H4a2 2 0 0 0-2 2v6a2 2 0 0 0 2 2h2"/>'
              '<path d="M18 9h2a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2h-2"/><path d="M10 6h4"/><path d="M10 10h4"/>'
              '<path d="M10 14h4"/><path d="M10 18h4"/>',
    "rol": '<path d="M20 13c0 5-3.5 7.5-7.66 8.95a1 1 0 0 1-.67-.01C7.5 20.5 4 18 4 13V6a1 1 0 0 1 1-1c2 0 4.5-1.2 '
           '6.24-2.72a1.17 1.17 0 0 1 1.52 0C14.51 3.81 17 5 19 5a1 1 0 0 1 1 1z"/><path d="m9 12 2 2 4-4"/>',
    "region": '<path d="M20 10c0 4.993-5.539 10.193-7.399 11.799a1 1 0 0 1-1.202 0C9.539 20.193 4 14.993 4 10a8 '
              '8 0 0 1 16 0"/><circle cx="12" cy="10" r="3"/>',
    "calendario": '<path d="M8 2v4"/><path d="M16 2v4"/><rect width="18" height="18" x="3" y="4" rx="2"/><path d="M3 10h18"/>',
    "idea": '<path d="M15 14c.2-1 .7-1.7 1.5-2.5 1-.9 1.5-2.2 1.5-3.5A6 6 0 0 0 6 8c0 1 .2 2.2 1.5 3.5.7.7 1.3 1.5 1.5 2.5"/>'
            '<path d="M9 18h6"/><path d="M10 22h4"/>',
    "alerta": '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3"/><path d="M12 9v4"/>'
              '<path d="M12 17h.01"/>',
    "flecha": '<path d="m6 9 6 6 6-6"/>',
    "buscar": '<circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>',
    "filtro": '<polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3"/>',
}


def svg(nombre, tam=18):
    return (f'<svg width="{tam}" height="{tam}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" '
            f'stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">{ICONOS[nombre]}</svg>')


TEMAS = {
    "claro": dict(
        fondo="#f3f4f6", card="#ffffff", sutil="#f9fafb", linea="#f3f4f6", borde="#e5e7eb",
        texto="#1f2937", texto2="#4b5563", texto3="#6b7280", tenue="#9ca3af",
        acento=GUINDA_MED, acento_rgb="157 36 73", ok="#239f52", alerta="#e63939", otros="#d1d5db",
        paleta=[GUINDA_MED, VERDE_MED, ORO, AZUL, VERDE_CLARO, GUINDA, "#7A5C1E", "#B5547A", "#5F6B6D"],
        verde=VERDE_MED, oro=ORO, azul=AZUL, banda=BANDA, dorado=DORADO,
        calor=["#F6F1E7", ORO_CLARO, GUINDA_MED, GUINDA],
        sombra="0 1px 1px 0 rgb(0 0 0 / .05), 0 1px 2px 0 rgb(0 0 0 / .02)",
    ),
    "oscuro": dict(
        fondo="#111827", card="#1f2937", sutil="#263142", linea="#2d3748", borde="#374151",
        texto="#f3f4f6", texto2="#d1d5db", texto3="#9ca3af", tenue="#6b7280",
        acento="#E0698C", acento_rgb="224 105 140", ok="#4bd37d", alerta="#ff7474", otros="#4b5563",
        paleta=["#E0698C", "#4FB39A", "#D9AE55", "#6AA6DE", "#8FD3C2", "#C77D93", "#B8955A", "#E59AB3", "#94A3B8"],
        verde="#4FB39A", oro="#D9AE55", azul="#6AA6DE", banda=BANDA, dorado=DORADO,
        calor=["#263142", "#7A5C1E", "#C77D93", "#E0698C"],
        sombra="0 1px 2px 0 rgb(0 0 0 / .35)",
    ),
}


def md(texto, destino=st):
    destino.markdown(texto, unsafe_allow_html=True)


# El tema se guarda en la URL (?tema=oscuro)
if "oscuro" not in st.session_state:
    st.session_state["oscuro"] = st.query_params.get("tema") == "oscuro"
oscuro = st.session_state["oscuro"]
st.query_params["tema"] = "oscuro" if oscuro else "claro"
T = TEMAS["oscuro" if oscuro else "claro"]
COLOR_ESTADO = {"Activo": T["ok"], "Inactivo": T["alerta"]}

# ──────────────────────────────────────────────────────────────
# ESTILO
# ──────────────────────────────────────────────────────────────
VARIABLES = ":root{" + "".join(f"--{k.replace('_', '-')}:{v};" for k, v in T.items() if isinstance(v, str)) + "}"
CSS = """
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, .stApp, [class*="css"], button, input, textarea, select {
  font-family: 'Inter', system-ui, -apple-system, 'Segoe UI', sans-serif; }
.stApp { background: var(--fondo); color: var(--texto2); }
.block-container { padding-top: .5rem !important; padding-bottom: 3rem; max-width: 1440px; }
#MainMenu, footer, [data-testid="stToolbar"], [data-testid="stDecoration"] { display: none !important; }
header[data-testid="stHeader"] { background: transparent; pointer-events: none; }
/* Sin desplazamiento horizontal en la página: la banda del encabezado se extiende a los lados y no debe
   crear espacio para deslizarse a la derecha */
html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] { overflow-x: hidden !important; }
h1, h2, h3, h4 { font-family: 'Inter', sans-serif !important; color: var(--texto); letter-spacing: -.01em; }
.stApp p, .stApp label { color: var(--texto2); }
[data-testid="stIconMaterial"] { color: var(--texto3); }
[data-testid="stCaptionContainer"] { color: var(--texto3); }
[data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"], [data-testid="stExpandSidebarButton"] {
  display: none !important; }

/* Interruptor (modo oscuro) */
[data-testid="stCheckbox"] label > div:not([data-testid]) { background: var(--borde) !important; }
[data-testid="stCheckbox"][data-selected="true"] label > div:not([data-testid]) { background: var(--acento) !important; }
[data-testid="stCheckbox"] label > div:not([data-testid]) > div { background: #fff !important; }
[data-testid="stCheckbox"] p, [data-testid="stCheckbox"] span[role="img"] { color: var(--texto2) !important; }

/* Entradas */
[data-testid="stSelectbox"] div[role="group"][data-rac], [data-testid="stMultiSelect"] div[role="group"][data-rac],
[data-testid="stTextInputRootElement"] {
  background: var(--sutil) !important; border: 1px solid var(--borde) !important; border-radius: 8px !important; }
[data-testid="stSelectbox"] input, [data-testid="stMultiSelect"] input, [data-testid="stTextInputField"] {
  color: var(--texto) !important; background: transparent !important; caret-color: var(--acento); }
[data-testid="stSelectbox"] input::placeholder, [data-testid="stMultiSelect"] input::placeholder {
  color: var(--tenue) !important; opacity: 1; }
[data-testid$="Dropdown"] { background: var(--card) !important; border: 1px solid var(--borde) !important;
  border-radius: 8px !important; box-shadow: 0 8px 24px rgb(0 0 0 / .18) !important; }
[data-testid$="Dropdown"] [role="listbox"] { background: var(--card) !important; }
[data-testid$="Dropdown"] [role="option"] { color: var(--texto2) !important; background: transparent !important; }
[data-testid$="Dropdown"] [role="option"][data-focused="true"],
[data-testid$="Dropdown"] [role="option"]:hover { background: var(--sutil) !important; color: var(--texto) !important; }
[data-testid$="Dropdown"] [role="option"][aria-selected="true"] { color: var(--acento) !important; font-weight: 600; }

/* Banner: recuadros <details> que despliegan su listado */
.banner { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 24px; align-items: start; margin-bottom: 24px; }
details.kpi-det > summary { list-style: none; cursor: pointer; border-radius: 12px; transition: box-shadow .15s; }
details.kpi-det > summary::-webkit-details-marker { display: none; }
details.kpi-det > summary:hover, details.kpi-det[open] > summary { box-shadow: inset 0 0 0 1px rgb(var(--acento-rgb) / .45); }
details.kpi-det .kpi > div:nth-child(2) { flex: 1; min-width: 0; }
details.kpi-det .flecha { color: var(--tenue); transition: transform .2s; margin-top: 2px; }
details.kpi-det[open] .flecha { transform: rotate(180deg); color: var(--acento); }
details.kpi-det .l, details.kpi-det .pista { white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
details.kpi-det .l { font-size: 1rem; letter-spacing: .02em; }
details.kpi-det .v { font-size: 3rem; }
details.kpi-det .kpi { gap: 12px; padding: 18px 16px; }
details.kpi-det .ico { width: 50px; height: 50px; background: var(--c); color: var(--ci); }
details.kpi-det .pista { font-size: .78rem; color: var(--acento); font-weight: 500; margin-top: 4px; }
details.kpi-det.m-card { border: 1.5px solid var(--c) !important; }
details.kpi-det .nombres { margin: 0 20px 16px 20px; border-top: 1px solid var(--linea); }
details.kpi-det .s { font-size: .95rem; }
details.kpi-det .nombres li.vacio { color: var(--tenue); font-style: italic; border-bottom: none; }
.stElementContainer:has(> [data-testid="stHtml"] > script:only-child) { display: none; }

/* Buscador de listados y tablas */
.buscador { display: flex; align-items: center; gap: 8px; margin: 12px 20px 4px 20px; padding: 6px 10px;
  background: var(--sutil); border: 1px solid var(--borde); border-radius: 8px; color: var(--tenue); }
.buscador:focus-within { border-color: var(--acento); }
.buscador input { flex: 1; min-width: 0; border: none; outline: none; background: transparent; font-size: .95rem;
  color: var(--texto); caret-color: var(--acento); }
.buscador input::placeholder { color: var(--tenue); opacity: 1; }
.buscador .cuenta { font-size: .78rem; white-space: nowrap; }
.tabla-busca .buscador { margin: 0 0 10px 0; }
.tabla tr.vacio td { color: var(--tenue); font-style: italic; text-align: center; }

/* Encabezado de cada sección */
.seccion { display: flex; align-items: flex-start; gap: 12px; margin: 40px 0 16px 0; scroll-margin-top: 70px; }
.seccion h2 { font-size: 1.3rem !important; font-weight: 700 !important; margin: 0; padding: 0 !important; }
.seccion p { margin: 0; font-size: .84rem; color: var(--texto3); }
.seccion .paso { width: 30px; height: 30px; border-radius: 50%; display: grid; place-items: center; flex-shrink: 0;
  background: var(--acento); color: #fff; font-size: .9rem; font-weight: 700;
  box-shadow: 0 0 0 2px var(--fondo), 0 0 0 3.5px var(--acento); }

/* Encabezado institucional */
.st-key-hero { position: relative; background: var(--banda); padding: 22px 0 26px 0 !important; margin-bottom: 28px;
  box-shadow: 0 0 0 100vmax var(--banda); clip-path: inset(-100vmax -100vmax 0 -100vmax); flex-wrap: nowrap !important; }
/* Línea dorada a todo lo ancho con una sombra (no ocupa espacio, así la página no se puede deslizar a la derecha) */
.st-key-hero::after { content: ""; position: absolute; left: 0; right: 0; bottom: 0; height: 4px;
  background: var(--dorado); box-shadow: 0 0 0 100vmax var(--dorado); clip-path: inset(0 -100vmax); }
.st-key-hero > .stElementContainer { flex: 1 1 auto; min-width: 0; }
.hero .marca { display: flex; align-items: center; gap: 12px; margin-bottom: 18px; }
.hero .marca svg { flex-shrink: 0; }
.hero .marca .sep { width: 1px; align-self: stretch; background: rgb(255 255 255 / .45); }
.hero .marca .gob { font-size: 2.4rem; letter-spacing: .01em; color: #fff; line-height: 1; white-space: nowrap; }
.hero .marca .gob b { font-weight: 800; }
.hero h1 { font-size: 2.3rem !important; font-weight: 700 !important; color: #fff !important; margin: 4px 0 0 0;
  padding: 0 !important; line-height: 1.2; }
.hero .gerencia { margin: 6px 0 0 0; font-size: 1.45rem; font-weight: 600; color: rgb(255 255 255 / .95); line-height: 1.25; }
.hero .subgerencia { margin: 4px 0 0 0; font-size: 1.1rem; font-weight: 700; color: var(--dorado); line-height: 1.3; }
.hero .fecha { margin: 14px 0 8px 0; font-size: .82rem; color: rgb(255 255 255 / .75); }
.st-key-controles { flex: 0 0 auto; align-items: flex-end; }
.st-key-controles [data-testid="stCheckbox"] p, .st-key-controles [data-testid="stCheckbox"] span[role="img"],
.st-key-controles [data-testid="stIconMaterial"] { color: #fff !important; }
.st-key-controles [data-testid="stCheckbox"] label > div:not([data-testid]) { background: rgb(255 255 255 / .3) !important; }
.st-key-controles [data-testid="stCheckbox"][data-selected="true"] label > div:not([data-testid]) {
  background: var(--dorado) !important; }
.st-key-actualizar button { height: 42px; background: transparent !important; border: 1px solid rgb(255 255 255 / .35) !important;
  color: #fff !important; border-radius: 999px !important; font-size: .8rem; }
.st-key-actualizar button:hover { border-color: var(--dorado) !important; color: var(--dorado) !important; }
.st-key-actualizar button * { color: inherit !important; }

/* Tarjetas */
.m-card, div[class*="st-key-card_"] { background: var(--card); border-radius: 12px; border: none !important;
  box-shadow: var(--sombra); }
div[class*="st-key-card_"] { padding: 0 20px 16px 20px !important; gap: .5rem; }
.card-h { margin: 0 -20px 8px -20px; padding: 16px 20px; border-bottom: 1px solid var(--linea); flex-wrap: wrap;
  display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; }
.card-h > div:first-child { flex: 1 1 180px; min-width: 0; }
.card-h h2 { font-size: 1rem !important; font-weight: 600 !important; margin: 0; padding: 0; color: var(--texto); }
.card-h p { font-size: .8rem; color: var(--tenue); margin: 2px 0 0 0; }
.card-h .extras { display: flex; flex-wrap: wrap; justify-content: flex-end; gap: 6px; }
.card-h .extra { font-size: .75rem; font-weight: 600; color: var(--acento); white-space: nowrap;
  background: rgb(var(--acento-rgb) / .1); border-radius: 999px; padding: 2px 10px; }
[data-testid="stPlotlyChart"] { background: transparent; }

/* KPIs */
.kpis { display: grid; grid-template-columns: repeat(4, 1fr); gap: 24px; margin: 8px 0 8px 0; }
.kpi { padding: 20px; display: flex; gap: 14px; align-items: flex-start; }
.kpi .ico { width: 40px; height: 40px; border-radius: 10px; flex-shrink: 0; display: grid; place-items: center;
  background: rgb(var(--acento-rgb) / .1); color: var(--acento); }
.kpi .l { font-size: .72rem; font-weight: 600; color: var(--tenue); text-transform: uppercase; letter-spacing: .04em; }
.kpi .row { display: flex; align-items: flex-start; flex-wrap: wrap; gap: 4px 8px; margin-top: 2px; }
.kpi .v { font-size: 1.75rem; font-weight: 700; color: var(--texto); line-height: 1.2; }
.kpi .s { font-size: .78rem; color: var(--texto3); margin-top: 2px; }
.badge { font-size: .75rem; font-weight: 600; border-radius: 999px; padding: 1px 8px; white-space: nowrap; margin-top: 6px; }
.badge.ok { color: var(--ok); background: rgb(62 201 114 / .18); }
.badge.neutro { color: var(--texto3); background: var(--sutil); }

/* Listado de nombres */
.nombres { list-style: none; margin: 0; padding: 0 4px 0 0; max-height: 320px; overflow-y: auto; }
.nombres li { padding: 6px 2px; border-bottom: 1px solid var(--borde); font-size: .82rem; color: var(--texto); }
.nombres li:last-child { border-bottom: none; }
.nombres::-webkit-scrollbar { width: 6px; }
.nombres::-webkit-scrollbar-thumb { background: var(--borde); border-radius: 999px; }
.lb-mas { font-size: .78rem; color: var(--tenue); padding-top: 8px; margin-top: 4px; border-top: 1px dashed var(--borde); }

/* Tabla */
.tabla-wrap { overflow-x: auto; }
.tabla-wrap.scroll { overflow-y: auto; }
.tabla { width: 100%; border-collapse: collapse; font-size: .875rem; }
.tabla thead th { font-size: .7rem; text-transform: uppercase; color: var(--tenue); font-weight: 600;
  background: var(--sutil); padding: 8px; text-align: left; border: none; white-space: nowrap; }
.tabla-wrap.scroll thead th { position: sticky; top: 0; z-index: 1; }
.tabla thead th:first-child { border-radius: 6px 0 0 6px; }
.tabla thead th:last-child { border-radius: 0 6px 6px 0; }
.tabla td { padding: 10px 8px; border: none; border-bottom: 1px solid var(--linea); color: var(--texto2); font-weight: 500; }
.tabla tr:last-child td { border-bottom: none; }
.tabla td.fuerte { color: var(--texto); }
.tabla .num { text-align: right; white-space: nowrap; }
.tabla .cen { text-align: center; }
.tabla small { display: block; color: var(--tenue); font-size: .74rem; font-weight: 500; }

.chip { display: inline-flex; align-items: center; gap: 5px; font-size: .74rem; font-weight: 500; color: var(--texto2);
  border: 1px solid var(--borde); border-radius: 999px; padding: 1px 8px; margin: 1px 4px 1px 0; white-space: nowrap; }
.chip i { width: 7px; height: 7px; border-radius: 50%; }
.chip b { color: var(--texto); font-weight: 600; }

.guia { display: flex; gap: 10px; align-items: flex-start; background: rgb(188 149 92 / .12);
  border-radius: 8px; padding: 10px 14px; font-size: .82rem; color: var(--texto2); margin: 0 0 6px 0; }
.guia svg { color: var(--oro); flex-shrink: 0; margin-top: 1px; }
.guia b { color: var(--texto); }

/* Leyenda de las donas */
div[class*="st-key-leyenda_"] { gap: 0 !important; margin-top: 4px; }
div[class*="st-key-leyitem_"] { position: relative; gap: 0 !important; border-bottom: 1px solid var(--linea);
  border-radius: 6px; transition: background .15s; }
div[class*="st-key-leyitem_"]:last-child { border-bottom: none; }
div[class*="st-key-leyitem_"]:hover { background: var(--sutil); }
div[class*="st-key-leyitem_"]:hover .n { color: var(--acento); }
div[class*="st-key-leyitem_"][class*="__sel"] { background: rgb(var(--acento-rgb) / .08); }
div[class*="st-key-leyitem_"][class*="__sel"] .n { color: var(--acento); font-weight: 700; }
div[class*="st-key-leyitem_"] [data-testid="stMarkdownContainer"] { margin-bottom: 0 !important; }
.ley { display: flex; align-items: center; gap: 8px; padding: 7px 6px; font-size: .84rem; }
.ley i { width: 10px; height: 10px; border-radius: 50%; flex-shrink: 0; }
.ley .n { flex: 1; min-width: 0; color: var(--texto); font-weight: 500; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.ley .v { color: var(--texto2); font-weight: 600; white-space: nowrap; }
.ley small { color: var(--tenue); font-weight: 500; margin-left: 6px; }
.ley em { font-style: normal; color: var(--tenue); font-weight: 500; display: inline-block; min-width: 44px; text-align: right; }
.pista-clic { font-size: .75rem; color: var(--tenue); text-align: center; margin-top: -6px; }
div[class*="st-key-leyclic_"] { position: absolute !important; inset: 0; width: 100% !important; height: 100% !important;
  z-index: 2; margin: 0 !important; }
div[class*="st-key-leyclic_"] * { width: 100% !important; height: 100% !important; }
div[class*="st-key-leyclic_"] button { opacity: 0; cursor: pointer; }

/* Índice de secciones */
.indice { display: flex; flex-wrap: wrap; gap: 8px; margin: 0 0 8px 0; }
.indice a { display: inline-flex; align-items: center; gap: 8px; text-decoration: none !important; font-size: .82rem;
  font-weight: 500; color: var(--texto2) !important; background: var(--card); border: 1px solid var(--borde);
  border-radius: 999px; padding: 6px 14px 6px 6px; transition: all .15s; }
.indice a:hover { border-color: var(--acento); color: var(--acento) !important; }
.indice a span { width: 22px; height: 22px; border-radius: 50%; display: grid; place-items: center;
  background: var(--acento); color: #fff; font-size: .72rem; font-weight: 700; flex-shrink: 0;
  box-shadow: 0 0 0 2px var(--card), 0 0 0 3.5px var(--acento); }


/* Panel de filtros: Unidad Operativa + Rol del SIA */
.st-key-f_estado_box [data-testid="stWidgetLabel"] p { font-size: .75rem !important; font-weight: 600 !important;
  color: var(--tenue) !important; letter-spacing: .04em; }
div[class*="st-key-sel_bar"] { background: rgb(var(--acento-rgb) / .06); border: 1px dashed rgb(var(--acento-rgb) / .45);
  border-radius: 10px; padding: 6px 12px !important; }
.selbar { font-size: .86rem; color: var(--texto2); }
.selbar b { color: var(--acento); }
div[class*="st-key-sel_bar"] button { background: var(--card) !important; border: 1px solid var(--borde) !important;
  color: var(--texto2) !important; border-radius: 8px !important; font-size: .8rem; }
div[class*="st-key-sel_bar"] button:hover { border-color: var(--acento) !important; color: var(--acento) !important; }
div[class*="st-key-sel_bar"] button * { color: inherit !important; }

/* Listado completo: buscador dinámico, primera columna fija y grupos que se despliegan */
/* «Separar por» y la opción «Unidad Operativa» (elegir unidad y sus roles) */
.st-key-sep_box [data-testid="stWidgetLabel"] p, .st-key-una_box [data-testid="stWidgetLabel"] p {
  font-size: .75rem !important; font-weight: 600 !important; color: var(--tenue) !important; letter-spacing: .04em; }
.st-key-una_box { background: var(--sutil); border: 1px solid var(--borde); border-left: 4px solid var(--acento);
  border-radius: 10px; padding: 12px 16px !important; }
.st-key-una_box [data-testid="stRadio"] p { color: var(--texto) !important; font-weight: 500; }
.listado .sin-usuarios { margin: 0 14px 12px 14px; font-style: italic; }
/* Subgrupos (rol dentro de la unidad operativa) */
details.grupo-det .subgrupos { padding: 2px 10px 6px 26px; }
details.grupo-det.sub { margin-bottom: 6px; background: var(--sutil); }
details.grupo-det.sub > summary { padding: 7px 12px; font-size: .84rem; }
.listado .buscador { margin: 0 0 10px 0; }
/* Sin desplazamiento horizontal: la tabla ocupa el ancho de la tarjeta y el texto baja de renglón */
.listado .tabla-wrap { overflow-x: hidden !important; }
.listado .tabla { table-layout: fixed; font-size: .82rem; }
.listado .tabla thead th { white-space: normal; }
.listado .tabla th:nth-child(1) { width: 19%; } .listado .tabla th:nth-child(2) { width: 13%; }
.listado .tabla th:nth-child(3) { width: 15%; } .listado .tabla th:nth-child(4) { width: 14%; }
.listado .tabla th:nth-child(5) { width: 17%; } .listado .tabla th:nth-child(6) { width: 9%; }
.listado .tabla th:nth-child(7) { width: 13%; }
.listado .tabla td { white-space: normal; overflow-wrap: break-word; vertical-align: top; }
.listado .tabla td small { margin-top: 3px; }
.listado .tabla td small .et { color: var(--tenue); font-weight: 600; font-size: .68rem; }
.listado .tabla td small .pill { padding: 0 6px; font-size: .7rem; }
.listado .tabla td.largo { font-size: .74rem; }
.listado .tabla td.largo > div { display: -webkit-box; -webkit-line-clamp: 3; -webkit-box-orient: vertical;
  overflow: hidden; cursor: help; }
.listado .tabla .nada { color: var(--tenue); }
/* Activo / inactivo en etiqueta de color */
.listado .pill { display: inline-flex; align-items: center; gap: 5px; font-weight: 600; border-radius: 999px;
  padding: 2px 8px; white-space: nowrap; }
.listado .pill i { width: 7px; height: 7px; border-radius: 50%; background: currentColor; }
.listado .pill.ok { color: var(--ok); background: rgb(62 201 114 / .16); }
.listado .pill.mal { color: var(--alerta); background: rgb(230 57 57 / .13); }
/* Bolita de color de la unidad operativa y del rol */
.listado .bola { display: inline-flex; align-items: flex-start; gap: 6px; }
.listado .bola i, details.grupo-det .gbola { width: 10px; height: 10px; border-radius: 50%; flex-shrink: 0;
  margin-top: 2px; box-shadow: 0 0 0 2px var(--card), 0 0 0 3px var(--borde); }
details.grupo-det .gbola { background: var(--g); margin-top: 0; }
details.grupo-det { border: 1px solid var(--borde); border-radius: 10px; margin-bottom: 8px; background: var(--card); }
details.grupo-det[hidden] { display: none; }
details.grupo-det[open] { border-color: var(--acento); box-shadow: inset 3px 0 0 var(--acento); }
details.grupo-det > summary { list-style: none; cursor: pointer; display: flex; align-items: center; gap: 10px;
  padding: 10px 14px; font-size: .88rem; color: var(--texto2); border-radius: 10px; }
details.grupo-det > summary::-webkit-details-marker { display: none; }
details.grupo-det > summary:hover { background: rgb(var(--acento-rgb) / .05); }
details.grupo-det > summary b { color: var(--texto); font-weight: 600; }
details.grupo-det > summary .ico { display: flex; color: var(--acento); }
details.grupo-det > summary .gcuenta { font-size: .78rem; font-weight: 600; color: var(--acento);
  background: rgb(var(--acento-rgb) / .1); border-radius: 999px; padding: 2px 10px; white-space: nowrap; }
details.grupo-det > summary .flecha { display: flex; margin-left: auto; color: var(--tenue); transition: transform .2s; }
details.grupo-det[open] > summary .flecha { transform: rotate(180deg); color: var(--acento); }
details.grupo-det .tabla-wrap { margin: 0 10px 10px 10px; }

.pie { text-align: center; margin-top: 40px; font-size: .75rem; color: var(--tenue); }

@media (max-width: 1200px) {
  .st-key-fila_graf [data-testid="stHorizontalBlock"] { flex-wrap: wrap; row-gap: 1rem; }
  .st-key-fila_graf [data-testid="stColumn"] { flex: 1 1 100% !important; }
}
@media (max-width: 1100px) {
  .banner { grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 16px; }
  .kpis { grid-template-columns: repeat(2, 1fr); gap: 16px; }
}
@media (max-width: 900px) {
  .hero h1 { font-size: 1.9rem !important; }
  .hero .marca .gob { font-size: 1.8rem; }
  .hero .gerencia { font-size: 1.25rem; }
}
@media (max-width: 640px) {
  .block-container { padding-left: 1rem !important; padding-right: 1rem !important; }
  .st-key-hero { padding: 12px 0 20px 0 !important; margin-bottom: 18px; flex-wrap: wrap !important; row-gap: 6px; }
  .st-key-actualizar button span[data-testid="stMarkdownContainer"] { display: none; }
  .hero h1 { font-size: 1.6rem !important; }
  .hero .marca .gob { font-size: 1.15rem; white-space: normal; }
  .hero .gerencia { font-size: 1.1rem; }
  .hero .subgerencia { font-size: .95rem; }
  .banner { grid-template-columns: minmax(0, 1fr); gap: 12px; }
  details.kpi-det .l { white-space: normal; }
  details.kpi-det .v { font-size: 2.6rem; }
  .buscador { margin: 10px 14px 4px 14px; }
  .seccion h2 { font-size: 1.15rem !important; }
  .kpis { gap: 12px; }
  .kpi { padding: 14px; gap: 10px; }
  .kpi .ico { width: 32px; height: 32px; }
  .kpi .v { font-size: 1.35rem; }
  div[class*="st-key-card_"] { padding: 0 14px 12px 14px !important; }
  .card-h { margin: 0 -14px 8px -14px; padding: 14px; }
  .tabla { font-size: .8rem; }
}
@media (max-width: 420px) { .kpis { grid-template-columns: 1fr; } }
/* TODO EN MAYÚSCULAS, salvo encabezado y títulos */
html, body, .stApp, .stApp *, .stApp *::before, .stApp *::after,
.stApp svg text, .stApp input::placeholder, .stApp textarea::placeholder,
[data-baseweb="popover"] *, [data-baseweb="tooltip"] *, [role="listbox"] *, [role="dialog"] * {
  text-transform: uppercase !important; }
.stApp .st-key-hero, .stApp .st-key-hero *, .stApp .st-key-hero *::before, .stApp .st-key-hero *::after {
  text-transform: none !important; }
.stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6,
.stApp h1 *, .stApp h2 *, .stApp h3 *, .stApp h4 *, .stApp h5 *, .stApp h6 *,
.stApp svg .gtitle, .stApp svg .gtitle * { text-transform: none !important; }
"""
md(f"<style>{VARIABLES}{CSS}</style>")

# Filtra los renglones de un listado o tabla mientras se escribe (sin acentos ni mayúsculas).
# Dentro del script no puede ir el signo «menor que»: st.html descartaría el bloque.
BUSCADOR_JS = """<script>
{
  (window.__buscadorEscuchas || []).forEach(([tipo, f]) => document.removeEventListener(tipo, f));
  window.__buscadorEscuchas = [];
  const escuchar = (tipo, f) => { document.addEventListener(tipo, f); window.__buscadorEscuchas.push([tipo, f]); };
  const norm = t => t.normalize("NFD").replace(/[\\u0300-\\u036f]/g, "").toLowerCase().trim();
  escuchar("input", e => {
    const caja = e.target.closest && e.target.closest(".buscador input");
    if (!caja) return;
    const caja_b = caja.closest(".buscable"), q = norm(caja.value), palabras = q.split(/\\s+/).filter(Boolean);
    let n = 0;
    caja_b.querySelectorAll(".nombres li:not(.vacio), tbody tr:not(.vacio)").forEach(r => {
      const texto = norm(r.textContent + " " + (r.dataset.busca || ""));
      const ok = palabras.every(p => texto.includes(p));
      r.hidden = !ok;
      n += ok;
    });
    caja_b.querySelector(".vacio").hidden = n > 0;
    // Listado separado por grupos: se ocultan los grupos sin coincidencias y se abren los que sí tienen
    caja_b.querySelectorAll("details.grupo-det").forEach(d => {
      const vis = d.querySelectorAll("tbody tr:not([hidden])").length, c = d.querySelector(".gcuenta");
      d.hidden = vis === 0;
      d.open = q !== "" && vis > 0;
      c.textContent = q ? vis.toLocaleString("es-MX") + " de " + c.dataset.n + " usuarios" : c.dataset.txt;
    });
    caja_b.querySelector(".buscador .cuenta").textContent = q ? n.toLocaleString("es-MX") + " de " + caja_b.dataset.total : "";
  });
}
</script>"""

# ──────────────────────────────────────────────────────────────
# CARGA Y LIMPIEZA
# ──────────────────────────────────────────────────────────────
RENOMBRAR = {
    "SUCURSAL": "SUCURSAL", "UNIDAD OPERATIVA": "UO", "ID USUARIO": "ID", "NOMBRE": "NOMBRE",
    "SITUACIÓN (LISTADO)": "SIT_LISTADO", "SITUACIÓN (CUENTA)": "CUENTA", "PERFIL ASIGNADO": "ROL",
    "ÁREA": "AREA", "PUESTO SIA": "PUESTO", "PUESTO EN RH": "PUESTO_RH", "ALCANCE": "ALCANCE",
    "MODO DE ACCESO": "MODO", "FECHA DE ALTA": "ALTA", "FECHA DE BAJA": "BAJA",
    "R.F.C.": "RFC", "RFC": "RFC", "PODER NOTARIAL": "PODER",
}
TEXTO = ["SUCURSAL", "UO", "ID", "NOMBRE", "SIT_LISTADO", "CUENTA", "ROL", "AREA", "PUESTO", "PUESTO_RH",
         "ALCANCE", "MODO", "RFC", "PODER"]
# Columnas del listado completo, con el nombre que tienen en el Excel
LISTADO = {"NOMBRE": "Nombre", "ID": "ID Usuario", "ESTADO": "Estado", "UO": "Unidad Operativa",
           "SUCURSAL": "Sucursal", "ROL": "Rol del SIA (perfil asignado)", "SIT_LISTADO": "Situación (listado)",
           "CUENTA": "Situación (cuenta)", "AREA": "Área", "PUESTO": "Puesto SIA", "PUESTO_RH": "Puesto en RH",
           "ALCANCE": "Alcance", "MODO": "Modo de acceso", "RFC": "R.F.C.", "ALTA": "Fecha de Alta",
           "BAJA": "Fecha de Baja", "PODER": "Poder Notarial"}


@st.cache_data(show_spinner="Preparando el tablero…")
def cargar(contenido: bytes) -> pd.DataFrame:
    xls = pd.ExcelFile(io.BytesIO(contenido))
    hojas = (["Usuarios SIA"] if "Usuarios SIA" in xls.sheet_names else []) + xls.sheet_names
    for hoja in hojas:
        crudo = pd.read_excel(xls, sheet_name=hoja, header=None, nrows=15)
        fila = next((i for i, r in crudo.iterrows()
                     if r.astype(str).str.strip().str.upper().eq("ID USUARIO").any()), None)
        if fila is not None:
            break
    else:
        raise ValueError("no encontré una hoja con la columna «ID Usuario»")

    df = pd.read_excel(xls, sheet_name=hoja, header=fila)
    df.columns = [" ".join(str(c).split()).upper() for c in df.columns]
    df = df.rename(columns=RENOMBRAR)
    for c in TEXTO:
        if c not in df:
            df[c] = pd.NA
        df[c] = df[c].astype("string").str.strip().replace({"": pd.NA, "nan": pd.NA})
    df = df[df["ID"].notna()].copy()
    df["UO"] = df["UO"].fillna("Sin unidad operativa")
    df["SUCURSAL"] = df["SUCURSAL"].fillna("Sin sucursal")
    df["ROL"] = df["ROL"].fillna("Sin rol")
    df["AREA"] = df["AREA"].fillna("–")
    df["PUESTO"] = df["PUESTO"].fillna("–")
    # Activo = cuenta Habilitada (igual que en las hojas de resumen del Excel)
    df["ESTADO"] = df["CUENTA"].str.upper().eq("HABILITADA").map({True: "Activo", False: "Inactivo"})
    for c in ["ALTA", "BAJA"]:
        df[c] = pd.to_datetime(df[c], errors="coerce") if c in df else pd.NaT
    return df.reset_index(drop=True)


# ──────────────────────────────────────────────────────────────
# COMPONENTES DE PRESENTACIÓN
# ──────────────────────────────────────────────────────────────
def fecha_larga(d) -> str:
    return f"{d.day} de {MESES[d.month - 1]} de {d.year}"


def alfa(color, a):
    c = color.lstrip("#")
    return f"rgba({int(c[0:2], 16)},{int(c[2:4], 16)},{int(c[4:6], 16)},{a})"


@contextmanager
def tarjeta(titulo, clave, sub="", extra=""):
    extras = [extra] if isinstance(extra, str) else extra
    chips = "".join(f"<span class=extra>{e}</span>" for e in extras if e)
    with st.container(border=True, key=f"card_{clave}"):
        md(f'<div class="card-h"><div><h2>{escape(titulo)}</h2>{f"<p>{sub}</p>" if sub else ""}</div>'
           f'{f"<div class=extras>{chips}</div>" if chips else ""}</div>')
        yield


def kpi(etiqueta, valor, sub="", badge=None, icono="", tono="ok"):
    b = f'<span class="badge {tono}">{badge}</span>' if badge else ""
    i = f'<div class="ico">{svg(icono, 20)}</div>' if icono else ""
    return (f'<div class="m-card kpi">{i}<div><div class="l">{etiqueta}</div>'
            f'<div class="row"><div class="v">{valor}</div>{b}</div><div class="s">{sub}</div></div></div>')


def fila_kpis(items):
    md('<div class="kpis">' + "".join(kpi(**i) for i in items) + "</div>")


def porcentaje(parte, total):
    return f"{parte / total:.0%} del total" if total and parte != total else None


def buscador(texto):
    return (f'<label class="buscador">{svg("buscar", 16)}<input type="search" placeholder="{escape(texto)}"'
            f' autocomplete="off"><span class="cuenta"></span></label>')


def banner(recuadros):
    """recuadros: (título, ícono, valor, subtítulo, nombres, color); clic para desplegar los nombres."""
    html = []
    for titulo, icono, valor, sub, nombres, color in recuadros:
        nombres = sorted(set(nombres))
        html.append(
            f'<details class="m-card kpi-det buscable" data-total="{len(nombres):,}" style="--c:{color};'
            f'--ci:{P627 if color in CLAROS else "#fff"}"><summary><div class="kpi">'
            f'<div class="ico">{svg(icono, 28)}</div><div><div class="l" title="{escape(titulo)}">{escape(titulo)}</div>'
            f'<div class="row"><div class="v">{valor:,}</div></div>{f"<div class=s>{sub}</div>" if sub else ""}'
            f'<div class="pista">Clic para ver los nombres</div></div>'
            f'<span class="flecha">{svg("flecha", 18)}</span></div></summary>'
            f'{buscador(f"Buscar en {titulo.lower()}…")}'
            f'<ul class="nombres">{"".join(f"<li>{escape(str(n))}</li>" for n in nombres)}'
            f'<li class="vacio" hidden>Sin coincidencias.</li></ul></details>')
    md(f'<div class="banner">{"".join(html)}</div>')


def guia(texto):
    md(f'<div class="guia">{svg("idea", 16)}<span>{texto}</span></div>')


def celda(col, v) -> str:
    """Texto de una celda del listado completo."""
    if pd.isna(v) or str(v).strip() == "":
        return '<span class="nada">–</span>'
    if col in ("Fecha de Alta", "Fecha de Baja"):
        return pd.Timestamp(v).strftime("%d/%m/%Y")
    v = str(v)
    # Activo / inactivo (y sus equivalentes de la cuenta y del listado) en una etiqueta verde o roja
    if col in ("Estado", "Situación (cuenta)", "Situación (listado)"):
        bien = v.upper().startswith(("ACTIV", "HABILIT"))
        return f'<span class="pill {"ok" if bien else "mal"}"><i></i>{escape(v)}</span>'
    # Unidad operativa y rol del SIA: bolita de color para distinguirlos de un vistazo
    if col == "Unidad Operativa":
        return f'<span class="bola"><i style="background:{COLOR_UO.get(v, T["tenue"])}"></i>{escape(v)}</span>'
    if col == "Rol del SIA (perfil asignado)":
        return f'<span class="bola"><i style="background:{COLOR_ROL.get(v, T["tenue"])}"></i>{escape(v)}</span>'
    return escape(v)


def sub(etiqueta, col, r) -> str:
    """Dato secundario de una celda (renglón pequeño con su etiqueta)."""
    return f'<small><span class="et">{etiqueta}:</span> {celda(col, r.get(col))}</small>'


# Las 17 columnas del Excel se agrupan en 7 para que la tabla quepa a lo ancho sin moverse a la derecha
def tabla_listado(d, alto=None) -> str:
    th = "".join(f"<th>{h}</th>" for h in ["Usuario", "Estado", "Unidad operativa", "Rol del SIA", "Puesto y área",
                                           "Fechas", "Poder notarial"])
    filas = []
    for r in d.to_dict("records"):
        poder = r.get("Poder Notarial")
        filas.append(
            "<tr>"
            f'<td class="fuerte">{celda("Nombre", r.get("Nombre"))}{sub("ID", "ID Usuario", r)}{sub("RFC", "R.F.C.", r)}</td>'
            f'<td>{celda("Estado", r.get("Estado"))}{sub("Cuenta", "Situación (cuenta)", r)}'
            f'{sub("Listado", "Situación (listado)", r)}</td>'
            f'<td>{celda("Unidad Operativa", r.get("Unidad Operativa"))}{sub("Sucursal", "Sucursal", r)}</td>'
            f'<td>{celda("Rol del SIA (perfil asignado)", r.get("Rol del SIA (perfil asignado)"))}'
            f'{sub("Acceso", "Modo de acceso", r)}{sub("Alcance", "Alcance", r)}</td>'
            f'<td>{celda("Puesto SIA", r.get("Puesto SIA"))}{sub("Puesto RH", "Puesto en RH", r)}'
            f'{sub("Área", "Área", r)}</td>'
            f'<td class="fechas">{sub("Alta", "Fecha de Alta", r)}{sub("Baja", "Fecha de Baja", r)}</td>'
            + (f'<td class="largo" title="{escape(str(poder))}"><div>{escape(str(poder))}</div></td>'
               if pd.notna(poder) and str(poder).strip() else '<td><span class="nada">–</span></td>')
            + "</tr>")
    tr = "".join(filas)
    marco = f' scroll" style="max-height:{alto}px' if alto else ""
    return (f'<div class="tabla-wrap{marco}"><table class="tabla"><thead><tr>{th}</tr></thead>'
            f'<tbody>{tr}</tbody></table></div>')


def grupos_html(d, niveles, sub=False, orden=None) -> str:
    """Un <details> por valor del primer nivel (de más a menos usuarios); si hay otro nivel, cada grupo trae
    dentro sus subgrupos, también desplegables. El último nivel muestra la tabla."""
    col, resto = niveles[0], niveles[1:]
    es_uo = col == "Unidad Operativa"
    html = ""
    for g in (orden or d[col].value_counts().index):
        dg = d[d[col] == g]
        act = int((dg["Estado"] == "Activo").sum())
        txt = (f"{len(dg):,} {'usuario' if len(dg) == 1 else 'usuarios'} · "
               f"{act:,} {'activo' if act == 1 else 'activos'}")
        color = (COLOR_UO if es_uo else COLOR_ROL).get(str(g), T["tenue"])
        dentro = (f'<div class="subgrupos">{grupos_html(dg, resto, sub=True)}</div>' if resto
                  else tabla_listado(dg, alto=420) if len(dg)
                  else '<div class="lb-mas sin-usuarios">Sin usuarios en este grupo.</div>')
        html += (f'<details class="grupo-det{" sub" if sub else ""}" style="--g:{color}"><summary>'
                 f'<span class="ico">{svg("unidad" if es_uo else "rol", 16)}</span><i class="gbola"></i>'
                 f'<b>{escape(str(g))}</b><span class="gcuenta" data-n="{len(dg):,}" data-txt="{txt}">{txt}</span>'
                 f'<span class="flecha">{svg("flecha", 16)}</span></summary>{dentro}</details>')
    return html


def listado_html(vista, niveles, orden=None):
    """Listado completo con el buscador que filtra mientras se escribe (BUSCADOR_JS). Con niveles (unidad operativa,
    rol o ambos), los usuarios van en grupos que se despliegan con un clic; al buscar, se ocultan los grupos sin
    coincidencias y se abren los demás."""
    cuerpo = grupos_html(vista, niveles, orden=orden) if niveles else tabla_listado(vista, alto=560)
    md(f'<div class="buscable listado" data-total="{len(vista):,}">'
       f'{buscador("Buscar nombre, ID, RFC, área, puesto…")}{cuerpo}'
       f'<div class="vacio lb-mas" hidden>Sin coincidencias.</div></div>')


def corto(texto, n=28):
    texto = str(texto)
    return texto if len(texto) <= n else texto[:n - 1].rstrip() + "…"


def estilo(fig, alto=380, leyenda=False):
    fig.update_layout(
        height=alto, margin=dict(l=8, r=24, t=20, b=8),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, sans-serif", color=T["texto3"], size=12),
        showlegend=leyenda, colorway=T["paleta"],
        legend=dict(orientation="h", y=-0.08, x=0.5, xanchor="center", title=None, font=dict(color=T["texto2"])),
        hoverlabel=dict(bgcolor=T["card"], bordercolor=T["borde"], font_size=12, font_family="Inter, sans-serif",
                        font_color=T["texto"]),
        bargap=0.3, barcornerradius=4,
    )
    fig.update_xaxes(gridcolor=T["linea"], zeroline=False, title=None, showline=False, automargin=True,
                     tickfont=dict(color=T["tenue"]))
    fig.update_yaxes(gridcolor=T["linea"], zeroline=False, title=None, showline=False, automargin=True,
                     tickfont=dict(color=T["texto3"]))
    return fig


def alternar(destino, valor):
    """Clic en una gráfica: pone ese valor como único filtro; otro clic sobre el mismo lo quita."""
    actual = st.session_state.get(destino) or []
    st.session_state[destino] = [] if actual == [valor] else [valor]


RAIZ = "__todos__"


def dona_clic(serie, clave, destino, alto=240, colores=None, unidad="usuarios"):
    """Dona en la que se puede hacer clic (sunburst de un nivel); el elemento elegido se vuelve el filtro
    st.session_state[destino] (lista, la misma que usa el multiselect del panel de filtros)."""
    s = serie[serie > 0].sort_values(ascending=False)
    nombres = [str(k) for k in s.index]
    if isinstance(colores, dict):
        cols = [colores.get(k, T["paleta"][i % len(T["paleta"])]) for i, k in enumerate(nombres)]
    else:
        cols = [T["paleta"][i % len(T["paleta"])] for i in range(len(s))]
    sel = st.session_state.get(destino) or []
    rellenos = [c if not sel or k in sel else alfa(c, .3) for c, k in zip(cols, nombres)]
    total = int(s.sum())
    fig = go.Figure(go.Sunburst(
        ids=[RAIZ, *nombres], labels=["Todos", *nombres], parents=["", *[RAIZ] * len(s)],
        values=[total, *[int(v) for v in s.values]], branchvalues="total", sort=False,
        marker=dict(colors=[T["card"], *rellenos], line=dict(color=T["card"], width=3)), leaf=dict(opacity=1),
        texttemplate=[f"<b>{total:,}</b><br><span style='font-size:11px'>{unidad}</span>", *[""] * len(s)],
        insidetextorientation="horizontal",
        textfont=dict(family="Inter, sans-serif", size=20, color=T["texto"]),
        customdata=[0, *[v / total for v in s.values]],
        hovertemplate=["Clic aquí para ver todo<extra></extra>",
                       *[f"<b>%{{label}}</b><br>%{{value:,}} {unidad} · %{{customdata:.0%}}<extra></extra>"] * len(s)],
    ))
    estilo(fig, alto)
    fig.update_layout(margin=dict(l=0, r=0, t=4, b=4))

    def al_clic():
        puntos = st.session_state[clave]["selection"]["points"]
        elegido = puntos[0].get("id") if puntos else None
        if elegido == RAIZ:
            st.session_state[destino] = []
        elif elegido:
            alternar(destino, elegido)

    st.plotly_chart(fig, width="stretch", theme=None, key=clave, on_select=al_clic, selection_mode="points",
                    config={"displayModeBar": False})
    md('<div class="pista-clic">Haz clic en un color o en un renglón para filtrar</div>')
    with st.container(key=f"leyenda_{clave}", border=False):
        for n, (k, v, c) in enumerate(zip(nombres, s.values, cols)):
            with st.container(key=f"leyitem_{clave}_{n}{'__sel' if k in sel else ''}"):
                md(f'<div class="ley"><i style="background:{c}"></i><span class="n" title="{escape(k)}">{escape(k)}</span>'
                   f'<span class="v">{v:,}<em>{v / total:.0%}</em></span></div>')
                st.button(f"Elegir {k}", key=f"leyclic_{clave}_{n}", on_click=alternar, args=(destino, k))


def barras_uo(d, clave, destino, alto_max=520):
    """Barras apiladas (activos / inactivos) por unidad operativa; clic en una barra la vuelve el filtro."""
    cuenta = d.groupby(["UO", "ESTADO"]).size().unstack(fill_value=0).reindex(columns=["Activo", "Inactivo"],
                                                                               fill_value=0)
    cuenta = cuenta.assign(t=cuenta.sum(axis=1)).sort_values("t", ascending=False)
    if cuenta.empty:
        md('<div class="lb-mas">Sin datos.</div>')
        return
    sel = st.session_state.get(destino) or []
    claves = list(cuenta.index)
    fig = go.Figure()
    for estado in ["Activo", "Inactivo"]:
        color = COLOR_ESTADO[estado]
        fig.add_bar(y=[corto(k, 30) for k in claves], x=cuenta[estado], orientation="h", name=f"{estado}s",
                    marker_color=[color if not sel or k in sel else alfa(color, .25) for k in claves],
                    customdata=claves,
                    hovertemplate=f"<b>%{{customdata}}</b><br>%{{x:,}} {estado.lower()}s · clic para filtrar<extra></extra>")
    fig.add_scatter(y=[corto(k, 30) for k in claves], x=cuenta["t"], mode="text", text=[f"  {v:,}" for v in cuenta["t"]],
                    textposition="middle right", textfont=dict(color=T["texto2"], size=11), hoverinfo="skip",
                    showlegend=False, cliponaxis=False)
    alto = max(260, 24 * len(claves) + 70)
    estilo(fig, alto, leyenda=True)
    fig.update_layout(barmode="stack", bargap=.3, margin=dict(t=4, b=4, r=8),
                      legend=dict(orientation="h", y=1.0, yanchor="bottom", x=0, xanchor="left"))
    fig.update_yaxes(autorange="reversed", gridcolor="rgba(0,0,0,0)", tickfont=dict(size=11, color=T["texto2"]),
                     ticksuffix="  ")
    fig.update_xaxes(visible=False, range=[0, cuenta["t"].max() * 1.15])

    def al_clic():
        puntos = st.session_state[clave]["selection"]["points"]
        if puntos and puntos[0].get("customdata"):
            alternar(destino, puntos[0]["customdata"])

    with st.container(height=alto_max if alto > alto_max else "content", border=False):
        st.plotly_chart(fig, width="stretch", theme=None, key=clave, on_select=al_clic, selection_mode="points",
                        config={"displayModeBar": False})


def matriz(d, clave, alto_max=560):
    """Mapa de calor Unidad Operativa × Rol del SIA: cuántos usuarios tiene cada combinación."""
    m = d.groupby(["UO", "ROL"]).size().unstack(fill_value=0)
    if m.empty:
        md('<div class="lb-mas">Sin datos.</div>')
        return
    m = m.loc[m.sum(axis=1).sort_values(ascending=False).index, m.sum().sort_values(ascending=False).index]
    m["Total"] = m.sum(axis=1)
    z = m.drop(columns="Total").values
    texto = [[f"{v:,}" if v else "" for v in fila] for fila in m.values]
    zc = [list(fila) + [None] for fila in z]
    fig = go.Figure(go.Heatmap(
        z=zc, x=list(m.columns), y=[corto(k, 30) for k in m.index], text=texto, texttemplate="%{text}",
        textfont=dict(size=11), colorscale=[[i / (len(T["calor"]) - 1), c] for i, c in enumerate(T["calor"])],
        showscale=False, xgap=2, ygap=2, customdata=[[k] * len(m.columns) for k in m.index],
        hovertemplate="<b>%{customdata}</b><br>%{x}: %{z:,} usuarios<extra></extra>", hoverongaps=False))
    # Columna «Total» sin color: solo el número
    fig.add_trace(go.Heatmap(z=[[None] * (len(m.columns) - 1) + [v] for v in m["Total"]], x=list(m.columns),
                             y=[corto(k, 30) for k in m.index], text=[[""] * (len(m.columns) - 1) + [f"{v:,}"]
                                                                     for v in m["Total"]],
                             texttemplate="<b>%{text}</b>", colorscale=[[0, T["sutil"]], [1, T["sutil"]]],
                             showscale=False, xgap=2, ygap=2, hoverinfo="skip", textfont=dict(size=11, color=T["texto"])))
    alto = max(220, 26 * len(m) + 80)
    estilo(fig, alto)
    fig.update_layout(margin=dict(l=8, r=8, t=8, b=8))
    fig.update_xaxes(side="top", tickfont=dict(size=11, color=T["texto2"]), gridcolor="rgba(0,0,0,0)")
    fig.update_yaxes(autorange="reversed", tickfont=dict(size=11, color=T["texto2"]), gridcolor="rgba(0,0,0,0)",
                     ticksuffix="  ")
    with st.container(height=alto_max if alto > alto_max else "content", border=False):
        st.plotly_chart(fig, width="stretch", theme=None, key=clave, config={"displayModeBar": False})


# ──────────────────────────────────────────────────────────────
# DATOS: OneDrive (secretos [usuarios_sia]) o el Excel local
# ──────────────────────────────────────────────────────────────
def codigo_share(link: str) -> str:
    return "u!" + base64.urlsafe_b64encode(link.strip().encode()).decode().rstrip("=")


def url_descarga(link: str) -> str:
    link = link.strip()
    if "sharepoint.com" in link:   # OneDrive de trabajo (Microsoft 365): basta con download=1
        partes = urlsplit(link)
        query = [(k, v) for k, v in parse_qsl(partes.query) if k != "download"] + [("download", "1")]
        return urlunsplit(partes._replace(query=urlencode(query)))
    return f"https://api.onedrive.com/v1.0/shares/{codigo_share(link)}/root/content"


def config_onedrive() -> dict:
    try:
        return dict(st.secrets.get(SECRETO, {}))
    except Exception:  # noqa: BLE001  (no existe secrets.toml)
        return {}


@st.cache_data(max_entries=2, show_spinner="Descargando el Excel de OneDrive…")
def descargar_excel(link: str, bloque: int):
    """`bloque` cambia cada N minutos, así el archivo se vuelve a bajar solo."""
    cfg = config_onedrive()
    encabezados = {"User-Agent": "Mozilla/5.0"}
    if all(cfg.get(k) for k in ("tenant_id", "client_id", "client_secret")):
        token = requests.post(
            f"https://login.microsoftonline.com/{cfg['tenant_id']}/oauth2/v2.0/token",
            data={"client_id": cfg["client_id"], "client_secret": cfg["client_secret"],
                  "scope": "https://graph.microsoft.com/.default", "grant_type": "client_credentials"},
            timeout=30)
        token.raise_for_status()
        encabezados["Authorization"] = f"Bearer {token.json()['access_token']}"
        url = f"https://graph.microsoft.com/v1.0/shares/{codigo_share(link)}/driveItem/content"
    else:
        url = url_descarga(link)
    r = requests.get(url, headers=encabezados, timeout=60, allow_redirects=True)
    r.raise_for_status()
    if not r.content.startswith(b"PK"):
        raise ValueError("OneDrive no devolvió un Excel: revisa que el vínculo permita ver el archivo "
                         "sin iniciar sesión, o configura el acceso con aplicación de Microsoft.")
    return r.content, ahora()


def motivo(e: Exception) -> str:
    if isinstance(e, requests.HTTPError) and e.response is not None:
        codigo = e.response.status_code
        pistas = {401: "sin autorización", 403: "acceso denegado", 404: "no se encontró el archivo"}
        return f"HTTP {codigo}, {pistas.get(codigo, 'error del servidor')}"
    if isinstance(e, requests.RequestException):
        return "no hubo conexión con OneDrive"
    return str(e)


cfg_od = config_onedrive()
if cfg_od.get("link"):
    minutos = max(1, int(cfg_od.get("minutos", 10)))
    try:
        contenido, descargado = descargar_excel(cfg_od["link"], int(ahora().timestamp() // (minutos * 60)))
        origen = f"OneDrive · {descargado:%H:%M}"
    except Exception as e:  # noqa: BLE001
        if not ARCHIVO.exists():
            st.error(f"No pude descargar el Excel de OneDrive ({motivo(e)}).")
            st.stop()
        st.warning(f"No pude descargar el Excel de OneDrive ({motivo(e)}). Muestro la copia local.",
                   icon=":material/cloud_off:")
        contenido, origen = ARCHIVO.read_bytes(), "Copia local"
elif ARCHIVO.exists():
    contenido, origen = ARCHIVO.read_bytes(), "Archivo local"
else:
    st.error(f"No hay datos: agrega el vínculo de OneDrive en los secretos (`[{SECRETO}] link`) "
             f"o coloca **{ARCHIVO.name}** junto a app.py.")
    st.stop()

try:
    datos = cargar(contenido)
except Exception as e:  # noqa: BLE001
    st.error(f"No pude leer el Excel con la estructura esperada: {e}")
    st.stop()
if datos.empty:
    st.warning("El Excel no tiene usuarios capturados.")
    st.stop()

hoy = pd.Timestamp(ahora().date())

# Un color por rol del SIA (los de la paleta) y uno por unidad operativa (tonos repartidos en el círculo de color
# con el ángulo áureo, así dos unidades seguidas nunca quedan con tonos parecidos)
COLOR_ROL = {r: T["paleta"][i % len(T["paleta"])] for i, r in enumerate(datos["ROL"].value_counts().index)}
COLOR_UO = {u: f"hsl({(i * 137.508) % 360:.0f} {'60% 62%' if oscuro else '58% 42%'})"
            for i, u in enumerate(sorted(datos["UO"].unique()))}

SECCIONES = {"filtro": "Usuarios por unidad operativa y rol",
             "listado": "Listado completo", "graficas": "Roles y unidades operativas", "altas": "Altas de usuarios"}


def seccion(ancla, sub):
    n = list(SECCIONES).index(ancla) + 1
    md(f'<div class="seccion" id="{ancla}"><span class="paso">{n}</span><div><h2>{SECCIONES[ancla]}</h2>'
       f'<p>{sub}</p></div></div>')


# ──────────────────────────────────────────────────────────────
# ENCABEZADO
# ──────────────────────────────────────────────────────────────
with st.container(key="hero", horizontal=True, vertical_alignment="top", gap="medium"):
    md(f'<div class="hero"><div class="marca">{LOGO}<span class="sep"></span>'
       f'<div class="gob"><b>Alimentación para el Bienestar</b></div></div>'
       f'<h1>Dirección Comercial</h1>'
       f'<div class="gerencia">Usuarios del SIA</div>'
       f'<div class="subgerencia">Cuentas por Unidad Operativa y Rol</div>'
       f'<div class="fecha">Información al {fecha_larga(hoy)} · {origen}</div></div>')
    with st.container(key="controles", width="content", gap="small"):
        st.toggle(":material/dark_mode: Modo oscuro", key="oscuro")
        if cfg_od.get("link"):
            st.button("Actualizar datos", icon=":material/refresh:", key="actualizar", on_click=descargar_excel.clear)

# ──────────────────────────────────────────────────────────────
# BANNER: usuarios, activos, inactivos y unidades operativas
# ──────────────────────────────────────────────────────────────
activos = datos[datos["ESTADO"] == "Activo"]
inactivos = datos[datos["ESTADO"] == "Inactivo"]
nombre_id = datos["NOMBRE"].fillna("") + " · " + datos["ID"]
banner([
    ("Usuarios registrados", "usuarios", len(datos), f"en <b>{datos['SUCURSAL'].nunique():,}</b> sucursales",
     nombre_id, P626),
    ("Usuarios activos", "activo", len(activos), f"<b>{len(activos) / len(datos):.0%}</b> · cuenta habilitada",
     nombre_id[activos.index], P7420),
    ("Usuarios inactivos", "inactivo", len(inactivos), f"<b>{len(inactivos) / len(datos):.0%}</b> · cuenta inhabilitada",
     nombre_id[inactivos.index], P1255),
    ("Unidades operativas", "unidad", datos["UO"].nunique(), f"<b>{datos['ROL'].nunique():,}</b> roles del SIA",
     datos["UO"], P7421),
])
st.html(BUSCADOR_JS, unsafe_allow_javascript=True)

md('<nav class="indice">' + "".join(f'<a href="#{k}"><span>{i}</span>{v}</a>'
                                    for i, (k, v) in enumerate(SECCIONES.items(), start=1)) + "</nav>")

# ──────────────────────────────────────────────────────────────
# FILTRO COMBINADO: UNIDAD OPERATIVA + ROL DEL SIA (+ estado) en un mismo apartado
# ──────────────────────────────────────────────────────────────
seccion("filtro", "Elige si quieres ver las cuentas <b>activas</b>, <b>inactivas</b> o <b>todas</b>: las cifras, el cruce "
        "y el listado de abajo se ajustan a esa elección.")

ESTADOS = ["Activos", "Inactivos", "Todos"]
st.session_state.setdefault("f_estado", "Activos")
st.session_state.setdefault("f_uo", [])
st.session_state.setdefault("f_rol", [])
op_uo = list(datos["UO"].value_counts().index)
op_rol = list(datos["ROL"].value_counts().index)
# Si el Excel cambió y una opción elegida ya no existe, se quita
st.session_state["f_uo"] = [x for x in st.session_state["f_uo"] if x in op_uo]
st.session_state["f_rol"] = [x for x in st.session_state["f_rol"] if x in op_rol]


def limpiar_filtros():
    st.session_state["f_uo"], st.session_state["f_rol"] = [], []


# Unidad operativa y rol ya no tienen campo propio (se confundían con «Separar por» del listado); solo se
# eligen con un clic en las gráficas de la sección 3 y se quitan con «Quitar filtros».
with st.container(key="f_estado_box", width=420):
    st.segmented_control("Estado de la cuenta", ESTADOS, key="f_estado", width="stretch")

f_uo, f_rol = st.session_state["f_uo"], st.session_state["f_rol"]
f_estado = st.session_state.get("f_estado") or "Todos"
base = datos if f_estado == "Todos" else datos[datos["ESTADO"] == f_estado[:-1]]   # «Activos» -> «Activo»
sel = base
if f_uo:
    sel = sel[sel["UO"].isin(f_uo)]
if f_rol:
    sel = sel[sel["ROL"].isin(f_rol)]

if f_uo or f_rol:
    with st.container(key="sel_bar_f", horizontal=True, vertical_alignment="center"):
        partes = [", ".join(f_uo) if f_uo else "Todas las unidades", ", ".join(f_rol) if f_rol else "Todos los roles",
                  f_estado]
        md('<div class="selbar">Estás viendo: ' + " › ".join(f"<b>{escape(p)}</b>" for p in partes) + "</div>")
        st.button("Quitar filtros", icon=":material/close:", key="quitar_f", on_click=limpiar_filtros)

sel_todos = datos[(datos["UO"].isin(f_uo) if f_uo else datos["UO"].notna())
                  & (datos["ROL"].isin(f_rol) if f_rol else datos["ROL"].notna())]
n_act = int((sel_todos["ESTADO"] == "Activo").sum())
fila_kpis([
    dict(etiqueta="Usuarios en la selección", valor=f"{len(sel):,}", icono="usuarios",
         sub=f"{f_estado.lower()}", badge=porcentaje(len(sel), len(base)), tono="neutro"),
    dict(etiqueta="Activos", valor=f"{n_act:,}", icono="activo",
         sub=f"de {len(sel_todos):,} con estos filtros", badge=porcentaje(n_act, len(sel_todos)) or "100%"),
    dict(etiqueta="Unidades operativas", valor=f"{sel['UO'].nunique():,}", icono="unidad",
         sub=f"de {datos['UO'].nunique():,} en total"),
    dict(etiqueta="Roles del SIA", valor=f"{sel['ROL'].nunique():,}", icono="rol",
         sub=f"de {datos['ROL'].nunique():,} en total"),
])

if sel.empty:
    st.info("Con esa combinación de unidad operativa, rol y estado no hay usuarios. Prueba quitando algún filtro.",
            icon=":material/filter_alt_off:")
else:
    with tarjeta("Unidad operativa × Rol del SIA", "matriz",
                 "Cuántos usuarios hay de cada rol en cada unidad operativa (más oscuro = más usuarios).",
                 extra=[f"{len(sel):,} usuarios", f_estado]):
        matriz(sel, "g_matriz")

# ──────────────────────────────────────────────────────────────
# LISTADO COMPLETO: todas las columnas del Excel para la selección, con búsqueda, orden y descarga
# ──────────────────────────────────────────────────────────────
seccion("listado", "Todos los datos de cada usuario según el estado elegido en la sección 1 · el buscador filtra mientras "
        "escribes · descárgalo en Excel o CSV.")
completo = sel.sort_values(["UO", "ROL", "NOMBRE"])[[c for c in LISTADO if c in sel]].rename(columns=LISTADO)
with tarjeta("Listado completo de usuarios", "completo",
             f"{', '.join(f_uo) if f_uo else 'Todas las unidades operativas'} · "
             f"{', '.join(f_rol) if f_rol else 'todos los roles'} · {f_estado.lower()}",
             extra=[f"{len(completo):,} usuarios", f"{len(completo.columns)} columnas"]):
    # «Separar por»: tres botones. «Unidad Operativa» y «Rol del SIA» siguen los mismos pasos: 1) eliges una unidad
    # (o un rol), 2) te pregunta si quieres separar sus usuarios por rol (o por unidad operativa) y 3) eliges cuáles
    COL_ROL = "Rol del SIA (perfil asignado)"
    OPCIONES_SEP = ["Sin separar", "Unidad Operativa", "Rol del SIA"]
    if st.session_state.get("separar") not in OPCIONES_SEP:
        st.session_state["separar"] = "Sin separar"
    with st.container(key="sep_box", width=520):
        separar = st.segmented_control("Separar por", OPCIONES_SEP, key="separar", width="stretch") or "Sin separar"
    # Para cada botón: columna que se elige, columna por la que se separa y los textos de cada paso
    PASOS = {
        "Unidad Operativa": dict(col="Unidad Operativa", sub=COL_ROL, clave="uo", todos=list(COLOR_ROL),
                                 que="¿Qué unidad operativa?", elige="Elige una unidad operativa…",
                                 esta="esta unidad", junto="No, ver toda la unidad junta", sub_n="rol", sub_pl="roles",
                                 ),
        "Rol del SIA": dict(col=COL_ROL, sub="Unidad Operativa", clave="rol",
                            todos=list(datos["UO"].value_counts().index),
                            que="¿Qué rol del SIA?", elige="Elige un rol del SIA…",
                            esta="este rol", junto="No, ver todo el rol junto", sub_n="unidad operativa", sub_pl="unidades operativas",
                            ),
    }
    paso = PASOS.get(separar)
    vista = completo
    niveles, orden, elegido, sub_sel, por_sub, respuesta_si = [], None, None, [], pd.Series(dtype=int), False
    if paso and not completo.empty:
        opciones = completo[paso["col"]].value_counts()
        with st.container(key="una_box"):
            elegido = st.selectbox(
                f"1 · {paso['que']}", list(opciones.index), index=None, key=f"una_{paso['clave']}",
                placeholder=paso["elige"], format_func=lambda x: f"{x}  ·  {opciones[x]:,} usuarios")
            if elegido:
                vista = completo[completo[paso["col"]] == elegido]
                por_sub = vista[paso["sub"]].value_counts()
                respuesta = st.radio(f"2 · ¿Separar sus usuarios por {paso['sub_n']}?",
                                     [paso["junto"], f"Sí, separar por {paso['sub_n']}"],
                                     key=f"una_sep_{paso['clave']}", horizontal=True)
                respuesta_si = respuesta.startswith("Sí")
                if respuesta_si:
                    # Empiezan sin marcar: el usuario elige cuáles separar (una selección por cada unidad o rol elegido)
                    # Solo los que tienen usuarios (de más a menos); los que están en 0 no se muestran
                    todos = sorted([x for x in paso["todos"] if por_sub.get(x, 0)], key=lambda x: -por_sub[x])
                    sub_sel = st.pills(
                        f"3 · ¿Qué {paso['sub_pl']}? {paso['esta'].capitalize()} tiene usuarios en {len(todos):,} "
                        f"{paso['sub_n'] if len(todos) == 1 else paso['sub_pl']}; "
                        f"elige uno o varios (el número es cuántos usuarios hay en cada uno)",
                        todos, selection_mode="multi", key=f"una_subs_{paso['clave']}_{elegido}",
                        format_func=lambda x: f"{x} · {por_sub.get(x, 0):,}") or []
                    if sub_sel:
                        niveles, orden = [paso["sub"]], sub_sel
                        vista = vista[vista[paso["sub"]].isin(sub_sel)]
    col_grupo = niveles[0] if niveles else None
    grupos = ([(g, vista[vista[col_grupo] == g]) for g in (orden or vista[col_grupo].value_counts().index)]
              if col_grupo else [])
    if completo.empty:
        md('<div class="lb-mas">Con estos filtros no hay usuarios.</div>')
    elif paso and not elegido:
        guia(f"Elige arriba {'una <b>unidad operativa</b>' if paso['clave'] == 'uo' else 'un <b>rol del SIA</b>'}; "
             f"después te pregunto si quieres separar sus usuarios por {paso['sub_n']}.")
    else:
        if elegido:
            vacios = [x for x in sub_sel if not por_sub.get(x, 0)]
            n = len(sub_sel)
            guia(f"<b>{escape(elegido)}</b> · {len(vista):,} usuarios"
                 + (f" separados en {n:,} {paso['sub_n'] if n == 1 else paso['sub_pl']}; haz clic en uno para ver sus "
                    f"usuarios. El Excel trae una hoja por {paso['sub_n']}." if sub_sel else
                    f" en una sola tabla. Elige arriba {'los roles' if paso['clave'] == 'uo' else 'las unidades operativas'}"
                    f" que quieras separar." if respuesta_si else " en una sola tabla.")
                 + (f" Sin usuarios en: <b>{escape(', '.join(vacios))}</b>." if vacios else ""))
        listado_html(vista, niveles, orden)

    archivo = io.BytesIO()
    with pd.ExcelWriter(archivo, engine="openpyxl") as xw:
        if grupos:
            usados = set()
            for g, dg in grupos:
                # Nombre de hoja válido para Excel: máximo 31 caracteres, sin : \ / ? * [ ] y sin repetirse
                hoja = "".join(ch for ch in str(g) if ch not in ':\\/?*[]')[:31] or "Sin nombre"
                k = 2
                while hoja in usados:
                    hoja = f"{hoja[:27]} ({k})"
                    k += 1
                usados.add(hoja)
                dg.to_excel(xw, index=False, sheet_name=hoja)
        else:
            vista.to_excel(xw, index=False, sheet_name="Usuarios SIA")
    with st.container(horizontal=True, gap="small"):
        st.download_button("Descargar Excel", archivo.getvalue(), "usuarios_sia_filtrado.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           icon=":material/download:", key="dl_xlsx")
        st.download_button("Descargar CSV", vista.to_csv(index=False).encode("utf-8-sig"),
                           "usuarios_sia_filtrado.csv", "text/csv", icon=":material/download:", key="dl_csv")

# ──────────────────────────────────────────────────────────────
# GRÁFICAS: un clic en un rol o en una unidad operativa se vuelve filtro de la sección anterior
# ──────────────────────────────────────────────────────────────
seccion("graficas", "Haz clic en un rol o en una unidad operativa para ver solo esos usuarios arriba · "
        "cada gráfica respeta el filtro de la otra.")
guia("La dona muestra los <b>roles</b> de la unidad operativa elegida; las barras muestran las <b>unidades operativas</b> "
     "del rol elegido, en verde los activos y en rojo los inactivos.")
d_roles = base[base["UO"].isin(f_uo)] if f_uo else base
d_uo = datos[datos["ROL"].isin(f_rol)] if f_rol else datos
with st.container(key="fila_graf"):
    a, b = st.columns([2, 3], gap="medium")
with a:
    with tarjeta("Usuarios por rol del SIA", "roles",
                 ("En " + ", ".join(f_uo) if f_uo else "Todas las unidades operativas") + f" · {f_estado.lower()}",
                 extra=f"{len(d_roles):,} usuarios"):
        if d_roles.empty:
            md('<div class="lb-mas">Sin usuarios.</div>')
        else:
            dona_clic(d_roles["ROL"].value_counts(), "g_roles", "f_rol", alto=250, colores=COLOR_ROL)
with b:
    with tarjeta("Usuarios por unidad operativa", "uos",
                 ("Rol: " + ", ".join(f_rol) if f_rol else "Todos los roles") + " · activos e inactivos",
                 extra=f"{d_uo['UO'].nunique():,} unidades"):
        barras_uo(d_uo, "g_uo", "f_uo", alto_max=620)

# ──────────────────────────────────────────────────────────────
# ALTAS POR AÑO
# ──────────────────────────────────────────────────────────────
seccion("altas", "Usuarios dados de alta cada año, según su estado actual (respeta los filtros de unidad y rol).")
alt = sel_todos.dropna(subset=["ALTA"])
with tarjeta("Altas por año", "altas", "Cada barra es un año; el color dice si la cuenta sigue activa hoy.",
             extra=f"{len(alt):,} usuarios con fecha de alta"):
    if alt.empty:
        md('<div class="lb-mas">Sin fechas de alta para esta selección.</div>')
    else:
        por = alt.groupby([alt["ALTA"].dt.year.rename("Año"), "ESTADO"]).size().unstack(fill_value=0)
        por = por.reindex(range(por.index.min(), por.index.max() + 1), fill_value=0)
        fig = go.Figure()
        for estado in ["Activo", "Inactivo"]:
            if estado in por:
                fig.add_bar(x=por.index, y=por[estado], name=f"{estado}s", marker_color=COLOR_ESTADO[estado],
                            hovertemplate=f"%{{x}}<br>%{{y:,}} {estado.lower()}s<extra></extra>")
        estilo(fig, 320, leyenda=True)
        fig.update_layout(barmode="stack", legend=dict(y=1.02, yanchor="bottom", x=0, xanchor="left"))
        fig.update_xaxes(dtick=1, gridcolor="rgba(0,0,0,0)")
        st.plotly_chart(fig, width="stretch", theme=None, key="g_altas", config={"displayModeBar": False})

md('<div class="pie">Usuarios del SIA · Dirección Comercial · Alimentación para el Bienestar</div>')
