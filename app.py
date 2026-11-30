import io
import re
import hmac
import unicodedata
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo
import pandas as pd
import altair as alt
import html
import requests
import streamlit as st

st.set_page_config(page_title='Casanova | Control de unidades', layout='wide')
API='http://186.96.185.112:4000/api/logUnits/flotaVehicular/download'
BASE=Path('concentrado.xlsx')
GENERAL=['Marca','LINEA','MODELO','SERIE','PLACA','UNIDAD NEGOCIO','NOMBRE DEL CLIENTE','ID / Contrato','Contrato Licitacion','Sucursal','GPS','ALMACÉN','ESTATUS','SUBESTATUS']
COLORS={'Verde':'#198754','Rojo':'#dc3545','Amarillo':'#e5b500','Rosa':'#d64d91','Naranja':'#e47712','Azul':'#247ce0','Negro':'#20252e','Sin información':'#64748b'}
LABELS=dict(zip(COLORS,['Disponible según registros','Taller / mantenimiento','Trámites','Siniestros','Refacciones','Hojalatería y pintura','Seminuevos','Procesos no confirmados']))
AZUL_MARINO = "#213769"
AZUL_CASANOVA = "#004876"
AMARILLO = "#FFB700"
BLANCO = "#FFFFFF"
VERDE = "#1FA855"
ROJO = "#D63A3A"

DIAS_AMBAR = 30
DIAS_ROJO = 60

LOGO_SVG = (
    '<svg viewBox="0 0 64 40" width="52" height="33" xmlns="http://www.w3.org/2000/svg">'
    '<path d="M3 29C3 23 7 21 13 19.5C17 12 25 7 34 7C44 7 51 12.5 54 19.5C59 20.5 62 23.5 62 29L62 31L3 31Z" fill="#213769"/>'
    '<path d="M18.5 19.5C21.500 14 27 10.500 32.500 10.500L32.500 19.500Z" fill="#FFB700"/>'
    '<path d="M36 10.500C42 10.800 47 14.500 49 19.500L36 19.500Z" fill="#FFB700"/>'
    '<circle cx="58.500" cy="25" r="2.200" fill="#FFB700"/>'
    '<rect x="3" y="27" width="5" height="2.500" rx="1" fill="#FFB700"/>'
    '<circle cx="17" cy="31" r="8" fill="#FFB700"/><circle cx="17" cy="31" r="6.300" fill="#213769"/><circle cx="17" cy="31" r="2.300" fill="#FFB700"/>'
    '<circle cx="49" cy="31" r="8" fill="#FFB700"/><circle cx="49" cy="31" r="6.300" fill="#213769"/><circle cx="49" cy="31" r="2.300" fill="#FFB700"/>'
    '</svg>'
)


def aplicar_estilo():
    st.markdown(
        f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=JetBrains+Mono:wght@700;800&display=swap');

html, body, [class*="css"], .stApp {{ font-family: 'Inter', sans-serif; }}
.stApp {{ background: linear-gradient(180deg, #E6EEF9 0%, #F7F9FC 340px); }}
.stApp p, .stApp span, .stApp label, .stMarkdown {{ font-weight: 600; }}
#MainMenu, footer, header {{ visibility: hidden; }}
.block-container {{ padding-top: 1.3rem; padding-bottom: 3rem; max-width: 1250px; }}

/* ENCABEZADO */
.topbar {{
    position: relative; overflow: hidden;
    background: linear-gradient(120deg, {AZUL_MARINO} 0%, {AZUL_CASANOVA} 100%);
    border-radius: 20px; padding: 22px 28px;
    display: flex; align-items: center; gap: 18px;
    box-shadow: 0 10px 28px rgba(33,55,105,0.22);
    border-bottom: 4px solid {AMARILLO};
}}
.topbar::before {{
    content: ""; position: absolute; right: -60px; top: -80px;
    width: 260px; height: 260px; border-radius: 50%;
    background: radial-gradient(circle, rgba(255,183,0,0.28), transparent 70%);
}}
.topbar::after {{
    content: ""; position: absolute; left: 0; right: 0; bottom: 0; height: 100%;
    background: repeating-linear-gradient(115deg, transparent 0 28px, rgba(255,255,255,0.025) 28px 56px);
    pointer-events: none;
}}
.logo-c {{
    z-index: 1; width: 84px; height: 58px; border-radius: 16px; flex-shrink: 0;
    background: {AMARILLO}; color: {AZUL_MARINO};
    display: flex; align-items: center; justify-content: center;
    font-size: 34px; font-weight: 800;
    box-shadow: 0 6px 16px rgba(0,0,0,0.25), inset 0 -4px 0 rgba(0,0,0,0.10);
}}
.topbar-txt {{ z-index: 1; }}
.topbar-titulo {{ color: white; font-size: 25px; font-weight: 800; letter-spacing: .4px; line-height: 1.1; }}
.topbar-titulo b {{ color: {AMARILLO}; }}
.topbar-sub {{ color: rgba(255,255,255,.82); font-size: 13px; font-weight: 600; margin-top: 5px; }}
.sede {{
    display: inline-block; margin-right: 6px; padding: 2px 10px; border-radius: 999px;
    background: rgba(255,255,255,.14); font-size: 12px; font-weight: 800; color: white;
}}

.titulo-seccion {{
    color: {AZUL_MARINO}; font-size: 18px; font-weight: 800; margin: 26px 0 12px 0;
    padding-left: 12px; border-left: 5px solid {AMARILLO}; line-height: 1.2;
}}

/* TARJETAS */
.tarjeta {{
    background: {BLANCO}; border: 1px solid #E1E8F3; border-top: 3px solid {AZUL_CASANOVA};
    border-radius: 12px; padding: 14px 16px; min-height: 84px;
    box-shadow: 0 2px 8px rgba(33,55,105,0.05); margin-bottom: 12px; transition: all .2s ease;
}}
.tarjeta:hover {{ transform: translateY(-2px); box-shadow: 0 8px 18px rgba(33,55,105,0.12); border-top-color: {AMARILLO}; }}
.campo {{ color: #7A879B; font-size: 11px; font-weight: 800; letter-spacing: .8px; text-transform: uppercase; margin-bottom: 6px; }}
.valor {{ color: #172033; font-size: 16px; font-weight: 800; word-break: break-word; line-height: 1.3; }}
.valor-vacio {{ color: #A7B1C2; font-weight: 600; font-style: italic; }}

.badge {{ display: inline-block; padding: 4px 12px; border-radius: 20px; font-size: 13px; font-weight: 800; }}
.badge-verde {{ background: #E3F6EA; color: #167A3E; }}
.badge-amarillo {{ background: #FFF3D0; color: #8A6100; }}
.badge-rojo {{ background: #FDE5E5; color: #B42323; }}
.badge-azul {{ background: #E3ECF9; color: {AZUL_MARINO}; }}

/* KPIs */
.kpi-azul, .kpi-amarillo, .kpi-verde, .kpi-ambar, .kpi-rojo {{ border-radius: 16px; padding: 20px 24px; height: 100%; }}
.kpi-azul {{ background: linear-gradient(135deg, {AZUL_MARINO}, {AZUL_CASANOVA}); color: white; box-shadow: 0 6px 18px rgba(33,55,105,.20); }}
.kpi-amarillo {{ background: white; border: 2px solid {AMARILLO}; box-shadow: 0 6px 18px rgba(255,183,0,.15); }}
.kpi-verde {{ background: linear-gradient(135deg, #127A3D, #1FA855); color: white; box-shadow: 0 6px 18px rgba(22,122,62,.25); }}
.kpi-ambar {{ background: linear-gradient(135deg, #E59E00, {AMARILLO}); color: #2A1D00; box-shadow: 0 6px 18px rgba(255,183,0,.30); }}
.kpi-rojo {{ background: linear-gradient(135deg, #A81E1E, #E04040); color: white; box-shadow: 0 6px 18px rgba(200,40,40,.28); }}
.kpi-label {{ font-size: 12px; font-weight: 800; letter-spacing: 1px; text-transform: uppercase; opacity: .9; }}
.kpi-numero {{ font-size: 40px; font-weight: 800; margin-top: 4px; line-height: 1.1; }}
.kpi-amarillo .kpi-label {{ color: #7A879B; opacity: 1; }}
.kpi-amarillo .kpi-numero {{ color: {AZUL_MARINO}; }}
.kpi-sub {{ font-size: 13px; font-weight: 800; margin-top: 8px; opacity: .95; }}
.barra {{ height: 8px; background: rgba(255,255,255,.28); border-radius: 99px; margin-top: 12px; overflow: hidden; }}
.barra > div {{ height: 100%; background: rgba(255,255,255,.95); border-radius: 99px; }}

/* TARJETAS INTERACTIVAS (PANEL) */
.kc {{ min-height: 142px; margin-bottom: 8px; transition: all .2s ease; }}
.kc:hover {{ transform: translateY(-3px); }}
.kc-blanco {{
    background: white; border: 1px solid #E1E8F3; border-top: 5px solid {AZUL_CASANOVA};
    border-radius: 16px; padding: 18px 22px; box-shadow: 0 4px 14px rgba(33,55,105,.08);
}}
.kc-blanco:hover {{ border-top-color: {AMARILLO}; box-shadow: 0 10px 24px rgba(33,55,105,.16); }}
.kc-blanco .kpi-label {{ color: #7A879B; opacity: 1; }}
.kc-blanco .kpi-numero {{ color: {AZUL_MARINO}; }}
.kc-blanco .kpi-sub {{ color: #64748B; }}
.kc-blanco .barra {{ background: #EEF3FA; }}
.kc-blanco .barra > div {{ background: linear-gradient(90deg, {AZUL_CASANOVA}, {AMARILLO}); }}

.headline {{
    background: white; border: 1px solid #E1E8F3; border-left: 6px solid {AMARILLO};
    border-radius: 16px; padding: 18px 24px; box-shadow: 0 4px 16px rgba(33,55,105,.08);
    color: #172033; font-size: 16px; font-weight: 600; line-height: 1.7; margin: 4px 0 16px 0;
}}
.headline b {{ color: {AZUL_MARINO}; font-weight: 800; }}
.headline .rojo {{ color: #B42323; font-weight: 800; }}

/* PLACA ESTILO MX */
.unidad-header {{
    background: white; border: 1px solid #E1E8F3; border-radius: 16px; padding: 18px 24px;
    margin: 20px 0 4px 0; box-shadow: 0 2px 10px rgba(33,55,105,.06);
    display: flex; flex-wrap: wrap; align-items: center; gap: 14px 30px;
}}
.placa {{
    position: relative; background: linear-gradient(180deg, #FFFFFF 0%, #F1F4F9 100%);
    color: {AZUL_MARINO}; font-family: 'JetBrains Mono', monospace;
    font-size: 26px; font-weight: 800; letter-spacing: 3px;
    padding: 12px 22px 8px 22px; border-radius: 10px; border: 3px solid {AZUL_MARINO};
    box-shadow: 0 3px 0 {AMARILLO}, 0 6px 14px rgba(33,55,105,.18); text-align: center;
}}
.placa small {{ display: block; font-family: 'Inter', sans-serif; font-size: 9px; letter-spacing: 3px; color: {AZUL_CASANOVA}; margin-top: 2px; font-weight: 800; }}
.placa.mini {{ font-size: 20px; padding: 8px 16px 6px 16px; display: inline-block; }}
.placa.mini.vin {{ font-size: 15px; letter-spacing: 1.5px; padding: 8px 12px 6px 12px; }}
.unidad-serie-label {{ color: #7A879B; font-size: 11px; font-weight: 800; letter-spacing: .8px; }}
.unidad-serie {{ color: {AZUL_MARINO}; font-size: 17px; font-weight: 800; word-break: break-all; }}

/* REFACCIONES */
.refaccion-card {{
    background: white; border: 1px solid #E1E8F3; border-left: 5px solid {AMARILLO};
    border-radius: 12px; padding: 16px 18px; margin-bottom: 12px; box-shadow: 0 2px 8px rgba(33,55,105,.05);
}}
.refaccion-folio {{ color: {AZUL_MARINO}; font-size: 14px; font-weight: 800; margin-bottom: 8px; }}
.refaccion-actividad {{ color: #172033; font-size: 14.5px; font-weight: 600; line-height: 1.7; }}

.sin-folios {{ background: #E3F6EA; border: 1px solid #BFE6CD; border-radius: 12px; padding: 15px 18px; color: #167A3E; font-weight: 800; margin-top: 24px; }}
.separador {{ height: 1px; background: linear-gradient(90deg, transparent, #CBD6E8, transparent); margin: 30px 0 6px 0; }}

/* CHIPS */
.resumen {{ display: flex; flex-wrap: wrap; gap: 10px; margin: 4px 0 8px 0; }}
.chip {{ display: inline-flex; align-items: center; gap: 8px; padding: 8px 16px; border-radius: 999px; font-size: 13px; font-weight: 800; border: 1px solid; }}
.chip-on {{ background: #FFF3D0; color: #8A6100; border-color: #F5D77A; }}
.chip-off {{ background: #F1F4F9; color: #94A3B8; border-color: #E1E8F3; }}
.chip-punto {{ width: 9px; height: 9px; border-radius: 50%; background: currentColor; }}

.seccion-head {{ display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 10px; margin: 26px 0 12px 0; }}
.seccion-head .titulo-seccion {{ margin: 0; }}
.dias-pill {{ padding: 6px 16px; border-radius: 999px; font-size: 13px; font-weight: 800; }}
.dias-verde {{ background: #E3F6EA; color: #167A3E; }}
.dias-ambar {{ background: #FFF3D0; color: #8A6100; }}
.dias-rojo {{ background: #FDE5E5; color: #B42323; }}
.dias-azul {{ background: #E3ECF9; color: {AZUL_MARINO}; }}

/* PANEL */
.panel {{ background: white; border: 1px solid #E1E8F3; border-radius: 16px; padding: 18px 22px; box-shadow: 0 2px 10px rgba(33,55,105,.06); height: 100%; }}
.panel-t {{ color: {AZUL_MARINO}; font-weight: 800; font-size: 14px; letter-spacing: .6px; text-transform: uppercase; margin-bottom: 12px; }}
.fila-b {{ display: flex; align-items: center; gap: 10px; margin: 9px 0; font-size: 13px; color: #172033; font-weight: 700; }}
.fila-b .n {{ width: 170px; flex-shrink: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }}
.fila-b .b {{ flex: 1; height: 10px; background: #EEF3FA; border-radius: 99px; overflow: hidden; }}
.fila-b .b > div {{ height: 100%; background: linear-gradient(90deg, {AZUL_CASANOVA}, {AMARILLO}); border-radius: 99px; }}
.fila-b .c {{ width: 52px; text-align: right; color: {AZUL_MARINO}; font-weight: 800; }}

/* INPUTS */
.stTextInput label, .stTextInput label p, .stSelectbox label, .stSelectbox label p {{ color: {AZUL_MARINO} !important; font-weight: 800 !important; font-size: 15px !important; }}
.stTextInput div[data-baseweb="input"], .stTextInput div[data-baseweb="base-input"] {{ background: white !important; border-radius: 12px !important; }}
.stTextInput input {{
    color: #172033 !important; -webkit-text-fill-color: #172033 !important; caret-color: {AZUL_MARINO} !important;
    background: white !important; border-radius: 12px !important; border: 2px solid #D8E1EF !important;
    padding: 12px 16px !important; font-size: 16px !important; font-weight: 700 !important;
}}
.stTextInput input::placeholder {{ color: #64748B !important; -webkit-text-fill-color: #64748B !important; font-weight: 600 !important; opacity: 1 !important; }}
.stTextInput input:focus {{ border-color: {AZUL_CASANOVA} !important; box-shadow: 0 0 0 3px rgba(0,72,118,.12) !important; }}
.stTextInput button {{ background: white !important; color: {AZUL_MARINO} !important; border: none !important; }}
.stTextInput button svg {{ fill: {AZUL_MARINO} !important; color: {AZUL_MARINO} !important; }}
.stSelectbox div[data-baseweb="select"] > div {{ background: white !important; color: #172033 !important; border-radius: 12px !important; }}
.stSelectbox div[data-baseweb="select"] span, .stSelectbox div[data-baseweb="select"] div {{ color: #172033 !important; font-weight: 700 !important; }}
div[data-baseweb="popover"] ul, div[data-baseweb="popover"] li {{ background: white !important; color: #172033 !important; font-weight: 600 !important; }}
div[data-baseweb="popover"] li:hover {{ background: #EEF3FA !important; }}

.stButton > button, .stDownloadButton > button {{
    border-radius: 12px; font-weight: 700; padding: 10px 18px; border: 2px solid {AZUL_MARINO}; transition: all .2s ease;
}}
.stButton > button[kind="primary"] {{ background: {AZUL_MARINO}; color: white; }}
.stButton > button:hover {{ border-color: {AMARILLO}; color: {AZUL_MARINO}; background: {AMARILLO}; }}
.stDownloadButton > button {{ background: white; color: {AZUL_MARINO}; }}
.stDownloadButton > button:hover {{ background: {AMARILLO}; border-color: {AMARILLO}; color: {AZUL_MARINO}; }}

/* Toggle y radio */
.stToggle label p {{ color: {AZUL_MARINO} !important; font-weight: 800 !important; font-size: 15px !important; }}
.stRadio label p {{ color: {AZUL_MARINO} !important; font-weight: 700 !important; }}

/* LOGIN */
.login-box {{
    max-width: 430px; margin: 50px auto 24px auto; background: white; padding: 34px 30px 26px 30px;
    border-radius: 20px; border: 1px solid #D8E1EF; border-top: 6px solid {AMARILLO};
    box-shadow: 0 12px 40px rgba(33,55,105,.15); text-align: center;
}}
.login-box .logo-c {{ margin: 0 auto 10px auto; }}
.login-title {{ color: {AZUL_MARINO}; font-size: 28px; font-weight: 800; letter-spacing: 2px; }}
.login-subtitle {{ color: #64748B; font-size: 14px; font-weight: 600; margin-top: 4px; }}

@keyframes aparecer {{ from {{ opacity: 0; transform: translateY(8px); }} to {{ opacity: 1; transform: translateY(0); }} }}
.tarjeta, .refaccion-card, .unidad-header, .kpi-azul, .kpi-verde, .kpi-ambar, .kpi-rojo, .kpi-amarillo, .kc-blanco, .headline, .panel {{ animation: aparecer .35s ease both; }}

@media (max-width: 768px) {{
    .topbar-titulo {{ font-size: 18px; }}
    .kpi-numero {{ font-size: 30px; }}
    .placa {{ font-size: 20px; }}
}}
</style>
""",
        unsafe_allow_html=True
    )


aplicar_estilo()

def tiene_informacion(valor):
    if valor is None:
        return False

    try:
        if pd.isna(valor):
            return False
    except Exception:
        pass

    t = str(valor).strip()
    return t != "" and t.lower() not in ["nan", "none", "null", "nat"]


def valor_visible(valor):
    return str(valor).strip() if tiene_informacion(valor) else "Sin información"


def numero_entero(valor):
    if not tiene_informacion(valor):
        return "Sin información"
    try:
        return f"{int(float(valor)):,}"
    except Exception:
        return valor_visible(valor)


def modelo_visible(valor):
    if not tiene_informacion(valor):
        return "Sin información"
    try:
        return str(int(float(valor)))
    except Exception:
        return valor_visible(valor)


def fecha_visible(valor):
    if not tiene_informacion(valor):
        return "Sin información"
    try:
        f = pd.to_datetime(valor, errors="coerce")
        if pd.isna(f):
            return valor_visible(valor)
        return f.strftime("%d/%m/%Y")
    except Exception:
        return valor_visible(valor)


def normalizar_texto(valor):
    return str(valor).strip().upper() if tiene_informacion(valor) else ""


def normalizar_busqueda(valor):
    """Ignora espacios, guiones, puntos y símbolos. No impone formato."""
    if not tiene_informacion(valor):
        return ""
    return re.sub(r"[^A-Z0-9]", "", str(valor).upper().strip())


def tarjeta(campo, valor):
    campo, valor = html.escape(str(campo)), html.escape(str(valor))
    clase = "valor valor-vacio" if valor == "Sin información" else "valor"
    return (
        f'<div class="tarjeta"><div class="campo">{campo}</div>'
        f'<div class="{clase}">{valor}</div></div>'
    )


def tarjeta_badge(campo, valor):
    if valor == "Sin información":
        return tarjeta(campo, valor)

    campo, valor = html.escape(str(campo)), html.escape(str(valor))
    t = valor.lower()

    if any(p in t for p in ["finaliz", "complet", "cerrad", "entreg", "listo", "vigente", "activ"]):
        clase = "badge-verde"
    elif any(p in t for p in ["cancel", "venc", "rechaz", "detenid"]):
        clase = "badge-rojo"
    elif any(p in t for p in ["pend", "proceso", "espera", "revis", "abiert", "tramite", "trámite"]):
        clase = "badge-amarillo"
    else:
        clase = "badge-azul"

    return (
        f'<div class="tarjeta"><div class="campo">{campo}</div>'
        f'<div class="valor"><span class="badge {clase}">{valor}</span></div></div>'
    )


def mostrar_tarjetas(items):
    for col, (tipo, campo, valor) in zip(st.columns(len(items)), items):
        with col:
            st.markdown(
                tarjeta_badge(campo, valor) if tipo == "b" else tarjeta(campo, valor),
                unsafe_allow_html=True
            )


def dias_numero_o_none(valor):
    if not tiene_informacion(valor):
        return None
    try:
        return int(float(valor))
    except Exception:
        return None


def nivel_dias(dias):
    if dias is None:
        return None
    if dias >= DIAS_ROJO:
        return "rojo"
    if dias >= DIAS_AMBAR:
        return "ambar"
    return "verde"


def titulo_seccion(texto, dias=None):
    nivel = nivel_dias(dias)

    if nivel is None:
        html = f'<div class="titulo-seccion">{texto}</div>'
    else:
        html = (
            f'<div class="seccion-head"><div class="titulo-seccion">{texto}</div>'
            f'<div class="dias-pill dias-{nivel}">⏱ {dias:,} días</div></div>'
        )

    st.markdown(html, unsafe_allow_html=True)


def separador():
    st.markdown('<div class="separador"></div>', unsafe_allow_html=True)


def a_excel_bytes(hojas):
    from openpyxl.styles import Alignment, Font, PatternFill

    buf = io.BytesIO()

    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for nombre, d in hojas.items():
            hoja = nombre[:31]
            d.to_excel(writer, sheet_name=hoja, index=False)
            ws = writer.sheets[hoja]

            for celda in ws[1]:
                celda.fill = PatternFill("solid", fgColor="213769")
                celda.font = Font(bold=True, color="FFFFFF")
                celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            for i, col in enumerate(d.columns, 1):
                largo = max([len(str(col))] + [len(str(v)) for v in d[col].head(300)]) if len(d) else len(str(col))
                ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = min(max(12, largo + 2), 42)

            ws.freeze_panes = "A2"
            if len(d):
                ws.auto_filter.ref = ws.dimensions

    return buf.getvalue()


st.markdown('''<style>
.stApp {color:var(--text-color)} .stApp [data-testid="stMain"] {color:var(--text-color)} .block-container{max-width:1500px;padding-top:2rem} .hero{background:#203668;color:white;padding:20px;border-radius:14px;margin-bottom:15px}.hero b{color:#ffbf00;font-size:26px}.hero h2{color:white;margin:0;font-size:22px} div[data-testid="stMetric"]{background:white;border:1px solid #dce4ee;border-radius:12px;padding:14px} div[data-testid="stMetric"] *{color:#17365d} .stButton button{min-height:48px;white-space:normal} .stButton button[kind="primary"]{background:#203668;color:white;border:2px solid #ffbf00} @media(max-width:700px){.block-container{padding:1rem}.hero h2{font-size:17px}div[data-testid="stHorizontalBlock"]{flex-wrap:wrap}div[data-testid="stColumn"]{min-width:140px!important;flex:1 1 140px!important}}
 
.stApp, [data-testid="stMain"] {background:#f4f7fb!important;color:#17365d!important} [data-testid="stSidebar"]{background:#e8eef7!important} [data-testid="stHeader"]{background:#f4f7fb!important} .stApp h1,.stApp h2,.stApp h3,.stApp p,.stApp label{color:#17365d} .hero h2{color:white!important} .kpi{background:white;border:1px solid #dbe4ef;border-radius:14px;padding:15px;min-height:112px;display:flex;align-items:center;gap:12px;box-shadow:0 2px 8px #17365d0b}.kpi.active{border:3px solid #e5b500;background:#fff9e6}.kpi .num{font-size:32px;font-weight:800;color:#203668;line-height:1.2}.kpi .lbl{font-size:14px;font-weight:700;color:#203668}.kpi small{color:#53657b}.kpi svg{width:58px;flex-shrink:0}.stButton button[kind="secondary"]{background:white;color:#17365d;border:1px solid #b7c6d9}.stButton button[kind="primary"]{color:white!important}.stButton button[kind="primary"] p{color:white!important}
.stApp [data-testid="stMarkdownContainer"] p{color:inherit} .stApp [data-baseweb="select"] > div{background:white;color:#17365d} .base-notice{background:#fff4ce!important;color:#503b00!important;border:1px solid #e5c45a;border-radius:9px;padding:14px 18px;margin:8px 0 16px;font-weight:600;line-height:1.5}
</style>''',unsafe_allow_html=True)

def norm(x):
    return ''.join(c for c in unicodedata.normalize('NFKD',str(x)) if not unicodedata.combining(c)).upper().strip()
def key(x): return re.sub(r'[^A-Z0-9]','',norm(x)) if present(x) else ''
def present(x): return not pd.isna(x) and norm(x) not in ('','NAN','NONE','NULL','NAT','SIN INFORMACION','SIN DATO','NO APLICA','-','0','NO','FALSE')
def clean(df):
    df=df.copy(); df.columns=[' '.join(str(c).split()) for c in df.columns]; return df

def col(df,c):
    matches={norm(x):x for x in df.columns}; actual=matches.get(norm(c)); return df[actual] if actual is not None else pd.Series(pd.NA,index=df.index)
def vals(df,c): return list(dict.fromkeys(str(x).strip() for x in col(df,c) if present(x)))
def anyval(df,cols): return any(vals(df,c) for c in cols)
def first(df,c):
    v=[x for x in col(df,c) if tiene_informacion(x)]; return str(v[0]).strip() if v else None

def view(df): return df.drop(columns=[c for c in df if c.startswith('_') or norm(c)=='VERSION'],errors='ignore')
def excel(df):
    b=io.BytesIO(); view(df).to_excel(b,index=False,engine='openpyxl'); return b.getvalue()
def table(df,name):
    d=view(df); st.dataframe(d,hide_index=True,use_container_width=True); st.download_button('Descargar Excel',excel(d),name+'.xlsx',key='download_'+name)

user = 'Casanova'
password = 'Casanova.50-'
if not st.session_state.get('auth'):
    st.markdown("""<style>
    .block-container{max-width:460px!important;padding-top:clamp(32px,10vh,110px)!important;padding-left:20px!important;padding-right:20px!important}
    [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"]{display:none!important}
    .login-brand{background:#203668;border-radius:18px 18px 0 0;padding:30px 20px;text-align:center;border-bottom:5px solid #ffbf00}
    .login-brand .wordmark{font-size:34px;font-weight:800;letter-spacing:1px;color:white}
    .login-brand .wordmark span{color:#ffbf00}
    .login-brand .subtitle{color:white;font-size:14px;margin-top:10px}
    [data-testid="stForm"]{background:white!important;border:1px solid #dbe4ef!important;border-radius:14px!important;padding:24px!important;box-shadow:0 8px 28px #17365d12}
    [data-testid="stTextInput"] [data-baseweb="input"], [data-testid="stTextInput"] [data-baseweb="base-input"], [data-testid="stTextInput"] input{background:#f4f7fb!important;color:#17365d!important;caret-color:#17365d!important}
    [data-testid="stTextInput"] button{background:#f4f7fb!important;color:#17365d!important}
    [data-testid="stTextInput"] svg{fill:#17365d!important}
    [data-testid="stFormSubmitButton"] button{background:#203668!important;color:white!important;border:1px solid #203668!important;min-height:48px;border-radius:9px!important}
    [data-testid="stFormSubmitButton"] button p{color:white!important;font-weight:700}
    .login-footer{text-align:center;color:#53657b;font-size:12px;margin-top:12px}
    </style><div class="login-brand"><div class="wordmark">CASANO<span>VA</span></div><div class="subtitle">CONTROL DE UNIDADES EN PISO<br>Centenario · Lala</div></div>""", unsafe_allow_html=True)
    with st.form('login'):
        st.subheader('Iniciar sesión')
        st.caption('Ingresa tus credenciales para continuar.')
        u=st.text_input('Usuario',placeholder='Escribe tu usuario')
        p=st.text_input('Contraseña',type='password',placeholder='Escribe tu contraseña')
        ok=st.form_submit_button('Iniciar sesión',use_container_width=True)
        if ok:
            if hmac.compare_digest(u.strip().encode(),user.encode()) and hmac.compare_digest(p.encode(),password.encode()):
                st.session_state.auth=True
                st.rerun()
            else:
                st.error('Usuario o contraseña incorrectos.')
    st.markdown('<div class="login-footer">Acceso exclusivo para personal autorizado · Casanova 2.0</div>',unsafe_allow_html=True)
    st.stop()

@st.cache_data(show_spinner=False)
def load_local(mtime):
    a=clean(pd.read_excel(BASE,sheet_name='concentrado')); r=clean(pd.read_excel(BASE,sheet_name='Refacciones'))
    if not any(norm(c)=='SERIE' for c in a) or not any(norm(c)=='SERIE' for c in r): raise ValueError('Falta SERIE en una hoja')
    return a,r

def fetch():
    response=requests.get(API,timeout=(10,90)); response.raise_for_status()
    a=clean(pd.read_excel(io.BytesIO(response.content)))
    aliases={'Marca':['MARCA VEHICULO','MARCA DEL VEHICULO','Marca vehículo'],'LINEA':['Linea'],'UNIDAD NEGOCIO':['Unidad de Negocio'],'NOMBRE DEL CLIENTE':['Nombre Cliente'],'ALMACÉN':['Almacen']}
    for c in GENERAL:
        for alias in [c]+aliases.get(c,[]):
            if any(norm(x)==norm(alias) for x in a): a[c]=col(a,alias); break
    required=['SERIE','ALMACÉN','ESTATUS','SUBESTATUS']
    if any(c not in a for c in required): raise ValueError('La API no contiene las columnas obligatorias')
    a['_id']=a['SERIE'].map(key); a=a[a['_id']!='']
    if a.empty: raise ValueError('API sin series válidas')
    if a['_id'].duplicated().any():
        for _,g in a[a['_id'].duplicated(False)].groupby('_id'):
            if any(len(vals(g,c))>1 for c in required[1:]): raise ValueError('API con almacén o estatus contradictorios para una serie')
    return a.drop_duplicates('_id')

st.markdown('<div class="hero"><b>CASANOVA</b><h2>CONTROL DE UNIDADES EN PISO</h2>Centenario · Lala | Monitoreo estratégico</div>',unsafe_allow_html=True)
with st.sidebar:
    st.header('Casanova 2.0')
    st.caption('Panel integral de unidades')
    page='Dashboard'
    if st.button('Actualizar base maestra',use_container_width=True):
        try:
            with st.spinner('Descargando y validando API...'): fresh=fetch()
            st.session_state.api=fresh; st.session_state.updated=datetime.now(ZoneInfo('America/Mexico_City')).strftime('%d/%m/%Y %H:%M'); st.success('Base actualizada')
        except Exception as e: st.error(f'No se actualizó: {e}. Se conserva la base anterior de esta sesión.')
    st.caption('API: '+st.session_state.get('updated','Sin actualizar en esta sesión'))
    if st.button('Cerrar sesión'): st.session_state.clear(); st.rerun()
try: raw,refs=load_local(BASE.stat().st_mtime)
except Exception as e: st.error(f'Error al leer concentrado.xlsx: {e}'); st.stop()
if 'api' not in st.session_state: st.markdown('<div class="base-notice">⚠ Usando concentrado local. Actualiza la base maestra para consultar el almacén y estatus actuales.</div>',unsafe_allow_html=True)

M=['Mantenimiento.FOLIO','Mantenimiento.FECHA DE CREACION DEL FOLIO','Mantenimiento.ESTATUS DEL FOLIO','Mantenimiento.PROVEEDOR','Mantenimiento.dias']
G=['Gestoria','Estatus poliza','Piso','Gestorías1.Folio','Gestorías1.Fecha de creación','Gestorías1.Estado de atención','Gestorías1.Conceptos','Gestorías1.Personalizado']
Z=['Ziga_Talleres.Folio','Ziga_Talleres.Estatus','Ziga_Talleres.Área del taller activa','Ziga_Talleres.Ejecutivo responsable','Ziga_Talleres.Fecha de ingreso','Ziga_Talleres.dias']
S=['Siniestro','Siniestros2.CATEGORIA','Siniestros2.dias','Siniestros2.ETAPA','Siniestros2.FECHA APERTURA','Siniestros2.FECHA SINIESTRO']
R=['Taller','Folio WS','Serie','Placa','Tipo de vehículo','Marca','Línea','Modelo','Área','Actividad','Refacción','Cantidad','Comentarios','Estatus Refacción','Persona Alta','Fecha de Alta','Hora Alta','Persona Inicio','Fecha Inicio','Hora Inicio','Persona Eliminación','Fecha Eliminación','Hora Eliminación']
def fields(df,cols): return pd.DataFrame({c:col(df,c) for c in cols},index=df.index)
def hyp(x): return bool(re.search(r'\bH\s*Y\s*P\b',norm(x))) if present(x) else False

def build(raw,refs,api):
    raw=raw.copy(); raw['_id']=col(raw,'SERIE').map(key); raw=raw[raw['_id']!='']
    refs=refs.copy(); refs['_id']=col(refs,'Serie').map(key); refs=refs[(refs['_id']!='') & col(refs,'Estatus Refacción').map(lambda x:norm(x)=='SOLICITADA')]
    groups=dict(tuple(raw.groupby('_id'))); rg=dict(tuple(refs.groupby('_id'))); ag={} if api is None else dict(tuple(api.groupby('_id')))
    rows=[]; details={}
    for i in dict.fromkeys([*groups,*ag]):
        g=groups.get(i,raw.iloc[:0]); a=ag.get(i,pd.DataFrame()); r=rg.get(i,refs.iloc[:0]); row={'_id':i,'_known':not g.empty}
        for c in GENERAL:
            row[c]=first(a,c) if not a.empty and any(norm(x)==norm(c) for x in a) else first(g,c)
        if not present(row['Marca']):
            row['Marca']=next((v for v in [first(g,'Marca'),first(g,'Marca vehículo'),first(g,'Marca del vehículo'),first(r,'Marca')] if present(v)),None)
        days=pd.to_numeric(col(g,'DÍAS EN PISO'),errors='coerce'); row['DÍAS EN PISO']=days.max() if not days.empty else float('nan')
        d=row['DÍAS EN PISO']; row['Antigüedad']='Sin información' if pd.isna(d) else 'Crítica' if d>=60 else 'Alerta' if d>=30 else 'Normal'
        wh=' '.join(norm(row['ALMACÉN']).split()); row['Patio']={'CENTENARIO':'Centenario','CENTENARIO 2':'Lala','LALA':'Lala'}.get(wh,'Otro')
        blue=col(g,'Mantenimiento.PROVEEDOR').map(hyp); red=g.loc[~blue]; b=g.loc[blue]
        flags={'Rojo':anyval(red,M) or anyval(g,[Z[0]]),'Azul':bool(blue.any()),'Amarillo':anyval(g,['Gestorías1.Folio','Gestorías1.Fecha de creación','Gestorías1.Estado de atención','Gestorías1.Conceptos']),'Rosa':anyval(g,S),'Naranja':not r.empty,'Negro':'SEMINUEVO' in norm(row['UNIDAD NEGOCIO']),'Sin información':g.empty}
        flags['Verde']=not any(flags.values()); row.update({'_'+c:v for c,v in flags.items()}); row['Conos']=' · '.join(c for c in COLORS if flags[c]); row['Folios mantenimiento']=', '.join(vals(g,M[0])); row['Folios WS']=', '.join(vals(g,Z[0])); row['Folios gestoría']=', '.join(vals(g,'Gestorías1.Folio')); row['Referencia siniestro']=', '.join(vals(g,'Siniestro')); row['Folios refacciones']=', '.join(vals(r,'Folio WS')); details[i]=(g,r,red,b)
        rows.append(row)
    return pd.DataFrame(rows),details,refs

units,details,refs=build(raw,refs,st.session_state.get('api'))
if units.empty: st.warning('No hay series válidas'); st.stop()
# La API es autoridad para unidades encontradas; las ausentes se conservan con advertencia.
if 'api' in st.session_state:
    missing=~units['_id'].isin(st.session_state.api['_id']); units['Fuente']=missing.map({True:'Solo concentrado (no confirmada en API)',False:'API actualizada'})
else: units['Fuente']='Concentrado local'
units['Patio confirmado']=units['Patio']
if 'api' in st.session_state: units.loc[missing,'Patio confirmado']='No confirmado'
pool=units[units['Patio confirmado'].isin(['Centenario','Lala'])].copy()
if 'api' in st.session_state and missing.any(): st.caption(f'{int(missing.sum())} series no encontradas en API: consultables, excluidas de totales actuales.')

def show_unit(i, context='principal'):
    row=units.loc[units['_id']==i].iloc[0]; g,r,red,b=details[i]
    st.subheader(f"{row['PLACA'] or 'Sin placa'} | {row['LINEA'] or ''} {row['MODELO'] or ''}")
    st.metric('Días en piso','Sin información' if pd.isna(row['DÍAS EN PISO']) else int(row['DÍAS EN PISO']))
    st.write('**Conos asignados:** '+row['Conos']); st.caption(row['Fuente'])
    st.markdown(f'<div class="unidad-header"><div class="placa">{html.escape(valor_visible(row["PLACA"]))}<small>CASANOVA · MÉXICO</small></div><div><div class="unidad-serie-label">NÚMERO DE SERIE</div><div class="unidad-serie">{html.escape(valor_visible(row["SERIE"]))}</div></div></div>',unsafe_allow_html=True)
    titulo_seccion("Información general")
    for start in range(0,len(GENERAL),3):
        mostrar_tarjetas([("b" if c=="ESTATUS" else "t",c,valor_visible(row[c])) for c in GENERAL[start:start+3]])
    for c in COLORS:
        if not row['_'+c]: continue
        st.markdown(f'<h3 style="color:{COLORS[c]}">● {c} — {LABELS[c]}</h3>',unsafe_allow_html=True)
        sections={'Rojo':[(red,M),(g,Z)],'Azul':[(b,M)],'Amarillo':[(g,G)],'Rosa':[(g,S)],'Naranja':[(r,R)],'Negro':[(g,M+Z+G+S),(r,R)]}.get(c,[])
        for frame,columns in sections:
            d=fields(frame,columns); d=d[d.apply(lambda x:any(present(v) for v in x),axis=1)].drop_duplicates()
            if not d.empty: st.dataframe(d,hide_index=True,use_container_width=True)
        if c=='Rosa': st.caption('Siniestro: referencia disponible en concentrado; no se inventa folio.')
    if not g.empty:
        with st.expander('Información adicional del concentrado'): st.dataframe(view(g),hide_index=True,use_container_width=True)
    ficha=view(pd.DataFrame([row]))
    st.download_button('Descargar ficha completa (Excel)',a_excel_bytes({'Unidad':ficha,'Procesos':view(g),'Refacciones':view(r)}),f'{i}.xlsx',key='ficha_'+context+i)
    st.download_button('Descargar ficha (CSV)',ficha.to_csv(index=False).encode('utf-8-sig'),f'{i}.csv',key='csv_'+context+i)

def choose_unit(df,k):
    if df.empty: return
    options={r['_id']:f"{r['PLACA'] or 'Sin placa'} | {r['SERIE']} | {r['LINEA'] or ''}" for _,r in df.iterrows()}
    selected=st.selectbox('Consultar detalle de unidad',list(options),format_func=options.get,key='unit_'+k,index=None,placeholder='Selecciona una unidad')
    if selected: show_unit(selected,k)

def filters(df,k):
    c1,c2,c3=st.columns(3)
    with c1: patio=st.selectbox('Patio',['Todos','Centenario','Lala'],key=k+'patio')
    rangos={'Todas':'Todas','Normal':'0 a 29 días','Alerta':'30 a 59 días','Crítica':'60 días o más','Sin información':'Sin información'}
    with c2: age=st.selectbox('Antigüedad',list(rangos),format_func=rangos.get,key=k+'age')
    with c3: cone=st.selectbox('Cono',['Todos',*COLORS],key=k+'cone')
    if patio!='Todos': df=df[df['Patio']==patio]
    if age!='Todas': df=df[df['Antigüedad']==age]
    if cone!='Todos': df=df[df['_'+cone]]
    for c in ['ESTATUS','SUBESTATUS']:
        options=sorted(df[c].dropna().astype(str).unique()); sel=st.multiselect(c,options,key=k+c)
        if sel: df=df[df[c].astype(str).isin(sel)]
    return df

def cards(df,k,items):
    state=k+'selected'; selected=st.session_state.get(state,'Todas')
    if selected not in [x[0] for x in items]: selected='Todas'
    for start in range(0,len(items),3):
        cols=st.columns(3)
        for slot,(name,mask) in zip(cols,items[start:start+3]):
            with slot:
                colorname=next((c for c in COLORS if name==c or name.endswith(' '+c)),None)
                color=COLORS.get(colorname,'#203668')
                svg=f'<svg viewBox="0 0 80 80"><path d="M8 54L38 37L74 55L43 76Z" fill="{color}"/><path d="M29 10L47 10L62 54L41 68L17 54Z" fill="{color}"/><path d="M29 10L38 16L41 68L17 54Z" fill="white" opacity=".22"/><ellipse cx="38" cy="10" rx="9" ry="4" fill="{color}"/><ellipse cx="38" cy="10" rx="5" ry="2" fill="black" opacity=".35"/></svg>' if colorname and k.endswith('cones') and colorname!='Sin información' else ''
                label=colorname or ('TOTAL DE UNIDADES' if name=='Todas' and k.endswith('total') else name)
                desc=LABELS.get(colorname,'Series únicas') if k.endswith('cones') else 'Series únicas'
                if k.endswith('days'):
                    desc = {'Todas': 'Total de unidades', 'Normal': 'De 0 a 29 días', 'Alerta': 'De 30 a 59 días', 'Crítica': '60 días o más', 'Sin información': 'Sin registro de días'}.get(name, 'Series únicas') + ' · Series únicas'
                st.markdown(f'<div class="kpi {"active" if selected==name else ""}">{svg}<div><div class="lbl">{html.escape(label.upper())}</div><div class="num">{int(mask.sum()):,}</div><small>{html.escape(desc)}</small></div></div>',unsafe_allow_html=True)
                if st.button('✓ Seleccionado' if selected==name else 'Consultar unidades',key=k+name,type='primary' if selected==name else 'secondary',use_container_width=True): st.session_state[state]=name; st.rerun()
    st.caption('Indicador seleccionado: '+selected)
    if st.button('Limpiar selección',key=k+'clear'): st.session_state[state]='Todas'; st.rerun()
    return df[next((m for n,m in items if n==selected),pd.Series(True,index=df.index))]

def list_units(df,k):
    cols=['PLACA','SERIE','Marca','LINEA','MODELO','ALMACÉN','ESTATUS','SUBESTATUS','DÍAS EN PISO','Conos','Folios mantenimiento','Folios WS','Folios gestoría','Referencia siniestro','Folios refacciones']
    st.write(f'**{len(df)} unidades únicas**'); table(df[cols].sort_values('DÍAS EN PISO',ascending=False),k); choose_unit(df,k)

# Reservar espacios para conservar los filtros conectados con los totales.
resumen_superior=st.container()
consulta_superior=st.container()
with consulta_superior:
    q=key(st.text_input('Buscar unidad por serie o placa',placeholder='Escribe la serie o placa completa o parcial',key='global_search'))
    if q:
        if q:
            found=units[units['SERIE'].map(key).str.contains(q,regex=False)|units['PLACA'].map(key).str.contains(q,regex=False)]
            if len(found)==1:
                recent=st.session_state.get('recientes',[])
                ident=found.iloc[0]['_id']
                st.session_state['recientes']=[ident]+[x for x in recent if x!=ident][:4]
                show_unit(ident)
            elif found.empty: st.info('No se encontró la unidad')
            else: choose_unit(found,'search')
    else:
        recent=st.session_state.get('recientes',[])
        if recent:
            with st.expander('Consultas recientes'):
                choose_unit(units[units['_id'].isin(recent)],'recent')
st.divider()
st.header('Dashboard general')
d=filters(pool,page)
with resumen_superior:
    st.subheader('Total de unidades en piso')
    allmask=pd.Series(True,index=d.index)
    comparativo=d.copy()
    d=cards(d,page+'total',[('Todas',allmask),('Centenario',d['Patio']=='Centenario'),('Lala',d['Patio']=='Lala')])
st.subheader('Comparativo Centenario y Lala')
st.caption('Presiona una barra para filtrar los indicadores y el listado por patio. Usa Limpiar selección para volver al total.')
if not comparativo.empty:
    chart_data=comparativo['Patio'].value_counts().reindex(['Centenario','Lala'],fill_value=0).rename_axis('Patio').reset_index(name='Unidades')
    total=max(1,int(chart_data['Unidades'].sum()))
    chart_data['Porcentaje']=chart_data['Unidades']/total
    chart_data['Etiqueta']=chart_data.apply(lambda r: f"{r['Unidades']:,}  ({r['Porcentaje']:.1%})",axis=1)
    activo=st.session_state.get(page+'totalselected','Todas')
    chart_data['Opacidad']=chart_data['Patio'].map(lambda p: 1.0 if activo in ('Todas',p) else 0.45)
    chart_key=page+'patio_chart'
    def seleccionar_patio():
        evento=st.session_state.get(chart_key,{})
        puntos=evento.get('selection',{}).get('patio_click',[])
        if puntos and puntos[0].get('Patio') in ('Centenario','Lala'):
            st.session_state[page+'totalselected']=puntos[0]['Patio']
    pick=alt.selection_point(name='patio_click',fields=['Patio'],on='click',toggle=False,clear=False)
    base=alt.Chart(chart_data).encode(y=alt.Y('Patio:N',sort=['Centenario','Lala'],title=None,axis=alt.Axis(labelFontSize=16,labelFontWeight='bold',labelColor='#17365D',labelPadding=12,ticks=False,domain=False)))
    x=alt.X('Unidades:Q',title=None,axis=None,scale=alt.Scale(domain=[0,max(1,int(chart_data['Unidades'].max()))*1.65]))
    bars=base.mark_bar(cornerRadiusEnd=8,size=36,cursor='pointer').encode(x=x,color=alt.Color('Patio:N',legend=None,scale=alt.Scale(domain=['Centenario','Lala'],range=['#174A7E','#D9A500'])),opacity=alt.Opacity('Opacidad:Q',scale=None,legend=None),tooltip=[alt.Tooltip('Patio:N'),alt.Tooltip('Unidades:Q'),alt.Tooltip('Porcentaje:Q',format='.1%')]).add_params(pick)
    labels=base.mark_text(align='left',dx=9,fontSize=16,fontWeight='bold',color='#17365D',cursor='pointer').encode(x=x,text='Etiqueta:N')
    st.altair_chart((bars+labels).properties(height=150).configure_view(stroke=None).configure(background='#F4F7FB'),use_container_width=True,theme=None,key=chart_key,on_select=seleccionar_patio,selection_mode='patio_click')
else:
    st.info('Sin unidades para estos filtros')
st.subheader('Antigüedad en piso'); d=cards(d,page+'days',[('Todas',pd.Series(True,index=d.index))]+[(n,d['Antigüedad']==n) for n in ['Normal','Alerta','Crítica','Sin información']])
st.subheader('Conos de identificación'); st.caption('Una unidad puede tener varios conos. Los indicadores cuentan series únicas, no folios.')
icons=dict(zip(COLORS,['🟢','🔴','🟡','🩷','🟠','🔵','⚫','⚪']))
d=cards(d,page+'cones',[('Todas',pd.Series(True,index=d.index))]+[(icons[c]+' '+c,d['_'+c]) for c in COLORS])
if st.session_state.get(page+'cones'+'selected')=='⚫ Negro':
    st.subheader('Zoom de seminuevos'); d=cards(d,page+'zoom',[('Todas',pd.Series(True,index=d.index)),('Sin pendientes conocidos',~d[['_'+c for c in ['Rojo','Azul','Amarillo','Rosa','Naranja','Sin información']]].any(axis=1))]+[(c,d['_'+c]) for c in ['Rojo','Azul','Amarillo','Rosa','Naranja','Sin información']])
titulo_seccion("Panorama de procesos")
process_masks={
    "Gestoría":d["_Amarillo"],
    "Mantenimiento":d["Folios mantenimiento"].ne("") | d["_Azul"],
    "Ziga Talleres":d["Folios WS"].ne(""),
    "Siniestros":d["_Rosa"],
    "Refacciones":d["_Naranja"],
}
count=pd.DataFrame(process_masks,index=d.index).sum(axis=1)
d=cards(d,page+"process",[("Todas",pd.Series(True,index=d.index)),("Con pendientes",count.gt(0)),("Sin pendientes confirmados",count.eq(0)&~d["_Sin información"]),("Dos o más procesos",count.ge(2))]+list(process_masks.items()))
titulo_seccion("Reporte ejecutivo")
summary=pd.DataFrame([("Total",len(d)),*[(c,int(d["_"+c].sum())) for c in COLORS]],columns=["Indicador","Unidades"])
sheets={"Resumen":summary,"Por estatus":d["ESTATUS"].value_counts().rename_axis("Estatus").reset_index(name="Unidades"),"Unidades":view(d)}
for c in COLORS:
    sheets[c]=view(d[d["_"+c]])
sheets["Procesos"]=view(raw[col(raw,"SERIE").map(key).isin(d["_id"])])
sheets["Solicitudes"]=view(refs[refs["_id"].isin(d["_id"])])
st.download_button("Descargar reporte ejecutivo (Excel)",a_excel_bytes(sheets),"reporte_ejecutivo.xlsx",key=page+"exec")
list_units(d,page)

with st.expander('Refacciones solicitadas de las unidades filtradas'):
    r=refs[refs['_id'].isin(d['_id'])].copy(); talleres=sorted(col(r,'Taller').dropna().astype(str).unique()); t=st.multiselect('Taller',talleres,key='ref_taller')
    if t: r=r[col(r,'Taller').astype(str).isin(t)]
    r['Días desde solicitud']=(pd.Timestamp.now(tz='America/Mexico_City').tz_localize(None).normalize()-pd.to_datetime(col(r,'Fecha de Alta'),errors='coerce',dayfirst=True).dt.normalize()).dt.days
    c=st.columns(3); c[0].metric('Unidades',r['_id'].nunique()); c[1].metric('Folios WS',len(vals(r,'Folio WS'))); c[2].metric('Cantidad solicitada',pd.to_numeric(col(r,'Cantidad'),errors='coerce').sum()); table(r,'refacciones'); choose_unit(d[d['_id'].isin(r['_id'])],'ref')
st.caption('Casanova | Clasificación digital basada en registros disponibles; no confirma la colocación física de conos.')
