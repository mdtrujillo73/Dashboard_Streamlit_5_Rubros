"""
Visualizador Interactivo de Contratación Pública — 5 Rubros Clave (2021–2026)
Agencia Nacional de Contratación Pública – Colombia Compra Eficiente (ANCP–CCE)
Fuente: Consolidado_SECOP_TVEC_Rubros_2021_2026_v3 1.xlsx (SECOP I, SECOP II y TVEC)
"""
from __future__ import annotations

import base64
import io
import json
import subprocess
import sys
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ==============================================================================
# CONFIGURACIÓN DE PÁGINA E IDENTIDAD VISUAL 2026 ANCP-CCE
# ==============================================================================
APP_DIR = Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "data"
ASSETS_DIR = APP_DIR / "assets"
PARQUET_MAIN = DATA_DIR / "contratacion_5_rubros_v3.parquet"
PARQUET_AUDIT = DATA_DIR / "auditoria_excluidos.parquet"
GEOJSON_PATH = DATA_DIR / "colombia_departamentos.geojson"
LOGO_PATH = ASSETS_DIR / "Logo_CCE.png"

st.set_page_config(
    page_title="5 Rubros Clave (2021–2026) | Colombia Compra Eficiente",
    page_icon="🇨🇴",
    layout="wide",
    initial_sidebar_state="expanded",
)

CCE_NAVY = "#18437F"
CCE_DARK = "#0A2F66"
CCE_STEEL = "#3A4E6C"
CCE_BURGUNDY = "#782153"
CCE_OCHRE = "#D98D36"
CCE_GOLD = "#FEC528"
CCE_CRIMSON = "#A81C44"
CCE_SLATE = "#525959"
CCE_BORDER = "#D8E0EA"

PALETTE_RUBRO = {
    "1. Vigilancia": "#3A4E6C",
    "2. Papelería": "#64748B",
    "3. Tiquetes": "#D98D36",
    "4. Aseo y cafetería": "#782153",
    "5. Tecnología": "#18437F",
    "Vigilancia": "#3A4E6C",
    "Papelería": "#64748B",
    "Tiquetes": "#D98D36",
    "Aseo y cafetería": "#782153",
    "Tecnología": "#18437F",
}

PALETTE_CANAL = {"SECOP": "#18437F", "TVEC": "#D98D36"}
PALETTE_PLAT = {"SECOP I": "#94A3B8", "SECOP II": "#18437F", "TVEC": "#D98D36"}
PALETTE_ANIO = {
    2021: "#94A3B8",
    2022: "#60A5FA",
    2023: "#3A4E6C",
    2024: "#782153",
    2025: "#D98D36",
    2026: "#18437F",
}

MAP_RANGES = [
    ("Sin datos / N.D.", "#E2E8F0", 0),
    ("Menos de $150 MM", "#CFE4FA", 1),
    ("$150 a menos de $500 MM", "#8FC0EE", 2),
    ("$500 a menos de $1.000 MM", "#468AD4", 3),
    ("$1.000 a menos de $3.000 MM", "#1C5AA6", 4),
    ("$3.000 MM o más", "#0A2F66", 5),
]
MAP_COLOR_DICT = {lbl: col for lbl, col, _ in MAP_RANGES}
ALL_33_DANE = [
    "Amazonas", "Antioquia", "Arauca", "Atlántico", "Bogotá, D.C.",
    "Bolívar", "Boyacá", "Caldas", "Caquetá", "Casanare",
    "Cauca", "Cesar", "Chocó", "Córdoba", "Cundinamarca",
    "Guainía", "Guaviare", "Huila", "La Guajira", "Magdalena",
    "Meta", "Nariño", "Norte de Santander", "Putumayo", "Quindío",
    "Risaralda", "San Andrés y Providencia", "Santander", "Sucre", "Tolima",
    "Valle del Cauca", "Vaupés", "Vichada",
]

RUBROS_ORDEN = [
    "1. Vigilancia",
    "2. Papelería",
    "3. Tiquetes",
    "4. Aseo y cafetería",
    "5. Tecnología",
]
MESES_ORDEN = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]


# ==============================================================================
# UTILIDADES DE FORMATO COLOMBIANO
# ==============================================================================
def fmt_mm(val: float, dec: int = 2) -> str:
    if pd.isna(val):
        return "$0,00 MM"
    s = f"{val:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"${s} MM"


def fmt_b(val_mm: float) -> str:
    b = val_mm / 1000.0
    s = f"{b:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"${s} B"


def fmt_int(val: float | int) -> str:
    return f"{int(round(val)):,}".replace(",", ".")


def fmt_pct(val: float, dec: int = 1) -> str:
    if pd.isna(val):
        return "0,0%"
    s = f"{val * 100:,.{dec}f}".replace(".", ",")
    return f"{s}%"


def classify_map_range(val_mm: float) -> tuple[str, int]:
    if pd.isna(val_mm) or val_mm <= 0:
        return "Sin datos / N.D.", 0
    if val_mm < 150:
        return "Menos de $150 MM", 1
    if val_mm < 500:
        return "$150 a menos de $500 MM", 2
    if val_mm < 1000:
        return "$500 a menos de $1.000 MM", 3
    if val_mm < 3000:
        return "$1.000 a menos de $3.000 MM", 4
    return "$3.000 MM o más", 5


def get_logo_b64() -> str:
    if LOGO_PATH.exists():
        return base64.b64encode(LOGO_PATH.read_bytes()).decode("ascii")
    return ""


def kpi_card(title: str, value: str, sub: str = "", accent: str = CCE_NAVY) -> str:
    return f"""
    <div class="cce-kpi" style="border-left: 4px solid {accent};">
        <div class="cce-kpi-title">{title}</div>
        <div class="cce-kpi-val" style="color: {accent};">{value}</div>
        <div class="cce-kpi-sub">{sub}</div>
    </div>
    """


def story_card(num: str, title: str, headline: str, body: str, accent: str) -> str:
    return f"""
    <div class="cce-story" style="border-left: 5px solid {accent};">
        <div class="cce-story-hdr">
            <span class="cce-badge" style="background:{accent};">{num}</span>
            <span class="cce-story-title">{title}</span>
        </div>
        <div class="cce-story-head" style="color:{accent};">{headline}</div>
        <div class="cce-story-body">{body}</div>
    </div>
    """


def style_plotly(fig: go.Figure, height: int = 380, legend_top: bool = True) -> go.Figure:
    has_title = bool(fig.layout.title and fig.layout.title.text)
    if legend_top:
        top_m = 86 if has_title else 46
    else:
        top_m = 52 if has_title else 20

    layout_kwargs: dict = dict(
        height=height,
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(family="Segoe UI, sans-serif", size=12, color="#1E293B"),
        margin=dict(l=16, r=18, t=top_m, b=18),
        hoverlabel=dict(bgcolor="#FFFFFF", bordercolor="#CBD5E1", font_size=12, font_family="Segoe UI"),
    )
    if has_title:
        layout_kwargs["title"] = dict(
            text=fig.layout.title.text,
            x=0.01,
            xanchor="left",
            y=0.97,
            yanchor="top",
            yref="container",
            font=dict(size=14, color=CCE_NAVY),
        )
    if legend_top:
        layout_kwargs["legend"] = dict(
            orientation="h",
            yanchor="bottom",
            y=1.03,
            xanchor="left",
            x=0,
            title_text="",
            font=dict(size=11),
            bgcolor="rgba(255,255,255,0)",
        )
    fig.update_layout(**layout_kwargs)
    fig.update_xaxes(showgrid=False, linecolor="#E2E8F0")
    fig.update_yaxes(gridcolor="#EEF2F6", zerolinecolor="#CBD5E1")
    return fig


# ==============================================================================
# CSS INSTITUCIONAL 2026 ANCP-CCE
# ==============================================================================
st.markdown(
    """
<style>
    .stApp { background-color: #F4F6F9; }
    .block-container { padding-top: 0.75rem; padding-bottom: 1.5rem; max-width: 1440px; }

    /* Institutional Header Banner */
    .cce-banner {
        background: linear-gradient(90deg, #18437F 0%, #103263 100%);
        border-radius: 12px 12px 0 0;
        padding: 14px 22px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 18px;
        box-shadow: 0 2px 10px rgba(15, 23, 42, 0.12);
    }
    .cce-banner-left { display: flex; align-items: center; gap: 16px; }
    .cce-logo-box {
        background: #FFFFFF;
        border: 2px solid #FEC528;
        border-radius: 8px;
        padding: 4px 10px;
        display: flex;
        align-items: center;
    }
    .cce-logo-box img { height: 48px; width: auto; }
    .cce-banner-title {
        color: #FFFFFF;
        font-size: 1.38rem;
        font-weight: 700;
        line-height: 1.2;
        margin: 0;
    }
    .cce-banner-sub {
        color: #FEC528;
        font-size: 0.86rem;
        font-weight: 500;
        margin-top: 3px;
    }
    .cce-banner-pill {
        background: rgba(255,255,255,0.12);
        border: 1px solid rgba(254,197,40,0.55);
        color: #FFFFFF;
        border-radius: 20px;
        padding: 6px 14px;
        font-size: 0.78rem;
        font-weight: 600;
        white-space: nowrap;
    }
    .cce-gold-bar {
        height: 4px;
        border-radius: 0 0 12px 12px;
        background: linear-gradient(90deg, #FEC528 0%, #FEC528 65%, #D98D36 82%, #782153 100%);
        margin-bottom: 14px;
    }

    /* KPI Cards */
    .cce-kpi {
        background: #FFFFFF;
        border: 1px solid #D8E0EA;
        border-radius: 10px;
        padding: 12px 14px;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.05);
        height: 100%;
    }
    .cce-kpi-title {
        color: #525959;
        font-size: 0.76rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.02em;
    }
    .cce-kpi-val {
        font-size: 1.42rem;
        font-weight: 700;
        margin: 4px 0 2px 0;
        line-height: 1.15;
    }
    .cce-kpi-sub {
        color: #64748B;
        font-size: 0.75rem;
    }

    /* Story Cards */
    .cce-story {
        background: #FFFFFF;
        border: 1px solid #D8E0EA;
        border-radius: 10px;
        padding: 14px 16px;
        margin-bottom: 10px;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
    }
    .cce-story-hdr { display: flex; align-items: center; gap: 10px; margin-bottom: 6px; }
    .cce-badge {
        color: #FFFFFF;
        font-weight: 700;
        font-size: 0.75rem;
        border-radius: 999px;
        padding: 2px 9px;
    }
    .cce-story-title {
        font-size: 0.84rem;
        font-weight: 700;
        color: #334155;
        text-transform: uppercase;
        letter-spacing: 0.02em;
    }
    .cce-story-head {
        font-size: 1.02rem;
        font-weight: 700;
        margin-bottom: 5px;
        line-height: 1.3;
    }
    .cce-story-body {
        font-size: 0.87rem;
        color: #475569;
        line-height: 1.48;
    }

    /* Section Callouts */
    .cce-callout {
        background: #EEF4FB;
        border-left: 4px solid #18437F;
        border-radius: 8px;
        padding: 10px 14px;
        font-size: 0.86rem;
        color: #1E293B;
        margin-bottom: 12px;
    }
    .cce-callout-warn {
        background: #FDF2F8;
        border-left: 4px solid #A81C44;
        border-radius: 8px;
        padding: 10px 14px;
        font-size: 0.86rem;
        color: #1E293B;
        margin-bottom: 12px;
    }

    /* Tabs */
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        background: transparent;
        padding-bottom: 4px;
    }
    .stTabs [data-baseweb="tab"] {
        background: #FFFFFF;
        border: 1px solid #D8E0EA;
        border-radius: 8px;
        padding: 8px 14px;
        font-weight: 600;
        color: #3A4E6C;
    }
    .stTabs [aria-selected="true"] {
        background: #18437F !important;
        color: #FFFFFF !important;
        border-color: #FEC528 !important;
        border-bottom: 3px solid #FEC528 !important;
    }

    /* Sidebar polish */
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF;
        border-right: 1px solid #D8E0EA;
    }
    .cce-legend-strip {
        display: grid;
        grid-template-columns: repeat(6, 1fr);
        gap: 6px;
        margin-top: 6px;
        margin-bottom: 6px;
    }
    .cce-legend-item {
        text-align: center;
        font-size: 0.72rem;
        color: #334155;
        font-weight: 600;
    }
    .cce-legend-bar {
        height: 10px;
        border-radius: 4px;
        margin-bottom: 4px;
        border: 1px solid rgba(15,23,42,0.12);
    }
</style>
""",
    unsafe_allow_html=True,
)


# ==============================================================================
# CARGA CACHEADA ULTRA-RÁPIDA (< 0.4 s)
# ==============================================================================
EXCEL_LOCAL = Path(r"c:\Users\USUARIO\Downloads\BMC\Consolidado_SECOP_TVEC_Rubros_2021_2026_v3 1.xlsx")

@st.cache_data(show_spinner="Cargando base Consolidado v3 1 (229.378 registros)...")
def load_data() -> tuple[pd.DataFrame, pd.DataFrame, dict]:
    if not PARQUET_MAIN.exists():
        if EXCEL_LOCAL.exists():
            subprocess.run([sys.executable, str(APP_DIR / "preparar_datos.py")], check=True)
        else:
            st.error(
                f"No se encontró el archivo de datos `{PARQUET_MAIN.name}` en `data/`. "
                "Asegúrate de incluir la carpeta `data/` en el repositorio de GitHub."
            )
            st.stop()
    df = pd.read_parquet(PARQUET_MAIN)
    is_tvec = df["Canal"] == "TVEC"
    df["SECOP_MM"] = np.where(~is_tvec, df["Valor_MM"], 0.0)
    df["TVEC_MM"] = np.where(is_tvec, df["Valor_MM"], 0.0)
    df_aud = pd.read_parquet(PARQUET_AUDIT) if PARQUET_AUDIT.exists() else pd.DataFrame()
    with open(GEOJSON_PATH, "r", encoding="utf-8") as f:
        geojson = json.load(f)
    return df, df_aud, geojson


def cce_blue_heatmap(df_num: pd.DataFrame, fmt_str: str) -> "pd.io.formats.style.Styler":
    """Aplica degradado azul institucional ANCP-CCE sin depender de matplotlib."""
    inner = df_num.iloc[:-1, :-1]
    vmax = float(inner.to_numpy(dtype=float).max()) if inner.size > 0 else 0.0

    def _style_matrix(data: pd.DataFrame) -> pd.DataFrame:
        styles = pd.DataFrame("", index=data.index, columns=data.columns)
        for r_idx, r_name in enumerate(data.index):
            for c_idx, c_name in enumerate(data.columns):
                if r_idx == len(data.index) - 1:
                    styles.iloc[r_idx, c_idx] = "background-color: #18437F; color: #FFFFFF; font-weight: 700;"
                elif c_idx == len(data.columns) - 1:
                    styles.iloc[r_idx, c_idx] = "background-color: #EEF4FB; color: #0A2F66; font-weight: 700;"
                else:
                    v = float(data.iloc[r_idx, c_idx])
                    ratio = (v / vmax) if vmax > 0 else 0.0
                    if ratio <= 0.0001:
                        bg, fg = "#F8FAFC", "#94A3B8"
                    elif ratio < 0.12:
                        bg, fg = "#EBF3FC", "#1E293B"
                    elif ratio < 0.28:
                        bg, fg = "#CFE4FA", "#0F172A"
                    elif ratio < 0.50:
                        bg, fg = "#8FC0EE", "#0F172A"
                    elif ratio < 0.75:
                        bg, fg = "#468AD4", "#FFFFFF"
                    else:
                        bg, fg = "#18437F", "#FFFFFF"
                    styles.iloc[r_idx, c_idx] = f"background-color: {bg}; color: {fg};"
        return styles

    return df_num.style.format(fmt_str).apply(_style_matrix, axis=None)


df_raw, df_audit, colombia_geojson = load_data()

# ==============================================================================
# BANNER INSTITUCIONAL SUPERIOR
# ==============================================================================
logo_b64 = get_logo_b64()
logo_html = f'<div class="cce-logo-box"><img src="data:image/png;base64,{logo_b64}" alt="Logo CCE"/></div>' if logo_b64 else ""
max_date = df_raw["Fecha"].max()
fecha_corte_str = max_date.strftime("%d/%m/%Y") if pd.notna(max_date) else "21/12/2026"

st.markdown(
    f"""
<div class="cce-banner">
    <div class="cce-banner-left">
        {logo_html}
        <div>
            <div class="cce-banner-title">Contratación Pública en 5 Rubros Clave (2021–2026)</div>
            <div class="cce-banner-sub">Vigilancia · Papelería · Tiquetes · Aseo y Cafetería · Tecnología  |  SECOP I, SECOP II y Tienda Virtual (TVEC)</div>
        </div>
    </div>
    <div class="cce-banner-pill">📅 Corte: {fecha_corte_str} · Consolidado v3 1 · Unidad: $ MM</div>
</div>
<div class="cce-gold-bar"></div>
""",
    unsafe_allow_html=True,
)


# ==============================================================================
# SIDEBAR — FILTROS GLOBALES + BOTÓN REINICIAR
# ==============================================================================
all_anios = sorted(df_raw["Anio"].dropna().unique().tolist())
all_plats = ["SECOP I", "SECOP II", "TVEC"]
all_ordenes = sorted(df_raw["Orden_Entidad"].dropna().unique().tolist())
all_deptos = sorted(df_raw["Departamento"].dropna().unique().tolist())
all_mods = sorted(df_raw["Modalidad"].dropna().unique().tolist())

DEFAULT_STATE = {
    "f_rubros": RUBROS_ORDEN,
    "f_anios": all_anios,
    "f_plats": all_plats,
    "f_ordenes": [],
    "f_deptos": [],
    "f_mods": [],
    "f_map_ranges": [],
}
for k, v in DEFAULT_STATE.items():
    if k not in st.session_state:
        st.session_state[k] = list(v)


def reset_filters() -> None:
    for k, v in DEFAULT_STATE.items():
        st.session_state[k] = list(v)


with st.sidebar:
    st.markdown("### 🎛️ Filtros Globales")
    st.button("↺ Reiniciar todos los filtros", on_click=reset_filters, width="stretch", type="primary")
    st.divider()

    sel_rubros = st.multiselect("Rubro priorizado", options=RUBROS_ORDEN, key="f_rubros")
    sel_anios = st.multiselect("Vigencia (Año)", options=all_anios, key="f_anios")
    sel_plats = st.multiselect("Plataforma", options=all_plats, key="f_plats")
    sel_ordenes = st.multiselect("Orden de Entidad (vacío = todos)", options=all_ordenes, key="f_ordenes")
    sel_deptos = st.multiselect("Departamento (vacío = todos)", options=all_deptos, key="f_deptos")
    sel_mods = st.multiselect("Modalidad (vacío = todas)", options=all_mods, key="f_mods")

    st.divider()
    with st.expander("⚙️ Administración de datos", expanded=False):
        st.caption("Fuente: `Consolidado_SECOP_TVEC_Rubros_2021_2026_v3 1.xlsx`")
        if EXCEL_LOCAL.exists():
            if st.button("🔄 Regenerar caché desde Excel", width="stretch"):
                with st.spinner("Actualizando caché Parquet desde Consolidado v3 1..."):
                    subprocess.run([sys.executable, str(APP_DIR / "preparar_datos.py")], check=True)
                    st.cache_data.clear()
                st.rerun()
        else:
            st.caption("☁️ Modo nube activo · Caché Parquet precargada.")

# Aplicar filtros vectorizados (ultra-rápido sobre columnas category!)
mask = pd.Series(True, index=df_raw.index)
if sel_rubros and len(sel_rubros) < len(RUBROS_ORDEN):
    mask &= df_raw["Rubro"].isin(sel_rubros)
if sel_anios and len(sel_anios) < len(all_anios):
    mask &= df_raw["Anio"].isin(sel_anios)
if sel_plats and len(sel_plats) < len(all_plats):
    mask &= df_raw["Plataforma"].isin(sel_plats)
if sel_ordenes:
    mask &= df_raw["Orden_Entidad"].isin(sel_ordenes)
if sel_deptos:
    mask &= df_raw["Departamento"].isin(sel_deptos)
if sel_mods:
    mask &= df_raw["Modalidad"].isin(sel_mods)

df = df_raw[mask]

with st.sidebar:
    st.info(
        f"**Universo activo:** {fmt_int(len(df))} / {fmt_int(len(df_raw))} registros\n\n"
        f"**Valor filtrado:** {fmt_mm(df['Valor_MM'].sum())}"
    )

if df.empty:
    st.warning("No hay registros que coincidan con los filtros seleccionados. Haz clic en **↺ Reiniciar todos los filtros** en el panel izquierdo.")
    st.stop()

# ==============================================================================
# MÉTRICAS GLOBALES DINÁMICAS
# ==============================================================================
tot_val_mm = float(df["Valor_MM"].sum())
tot_regs = int(len(df))
tot_unicos = int(df["ID_Registro"].nunique())
df_secop = df[df["Canal"] == "SECOP"]
df_tvec = df[df["Canal"] == "TVEC"]
val_secop_mm = float(df_secop["Valor_MM"].sum())
val_tvec_mm = float(df_tvec["Valor_MM"].sum())
val_s2_mm = float(df[df["Plataforma"] == "SECOP II"]["Valor_MM"].sum())
pct_tvec = (val_tvec_mm / tot_val_mm) if tot_val_mm > 0 else 0.0
pct_mig_s2 = (val_s2_mm / val_secop_mm) if val_secop_mm > 0 else 0.0
n_ent = int(df["Entidad"].nunique())
n_prov = int(df["NIT_Proveedor"].nunique())
val_amp_oport_mm = float(df[(df["Rubro"].isin(["1. Vigilancia", "2. Papelería", "3. Tiquetes"])) & (df["Canal"] == "SECOP")]["Valor_MM"].sum())


# ==============================================================================
# NAVEGACIÓN PRINCIPAL EN 6 PESTAÑAS
# ==============================================================================
tab0, tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "🏠 Inicio y Storytelling",
    "🗺️ 1. Panorama y Mapa",
    "📊 2. Rubros y Evolución",
    "🛒 3. Tienda Virtual (TVEC)",
    "🏛️ 4. Entidades y Buscador",
    "🔍 5. Comparativo y Auditoría",
])

# ------------------------------------------------------------------------------
# TAB 0: INICIO Y STORYTELLING EJECUTIVO EN VIVO
# ------------------------------------------------------------------------------
with tab0:
    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.markdown(kpi_card("Valor Contratado", fmt_mm(tot_val_mm), f"Equivalente a {fmt_b(tot_val_mm)}", CCE_NAVY), unsafe_allow_html=True)
    c2.markdown(kpi_card("Registros / Órdenes", fmt_int(tot_regs), f"{fmt_int(len(df_secop))} SECOP · {fmt_int(len(df_tvec))} TVEC", CCE_STEEL), unsafe_allow_html=True)
    c3.markdown(kpi_card("Contratos / OC Únicos", fmt_int(tot_unicos), "Deduplicados por ID", CCE_BURGUNDY), unsafe_allow_html=True)
    c4.markdown(kpi_card("Valor SECOP (I + II)", fmt_mm(val_secop_mm), f"{fmt_pct(1 - pct_tvec)} del total · {fmt_pct(pct_mig_s2)} SECOP II", CCE_NAVY), unsafe_allow_html=True)
    c5.markdown(kpi_card("Valor TVEC", fmt_mm(val_tvec_mm), f"{fmt_int(len(df_tvec))} órdenes válidas", CCE_OCHRE), unsafe_allow_html=True)
    c6.markdown(kpi_card("% Adopción TVEC", fmt_pct(pct_tvec), f"Oportunidad sin AMP: {fmt_b(val_amp_oport_mm)}", CCE_CRIMSON), unsafe_allow_html=True)

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    # Cálculos dinámicos para storytelling en vivo
    bog_mm = float(df[df["Departamento"] == "Bogotá, D.C."]["Valor_MM"].sum())
    pct_bog = (bog_mm / tot_val_mm) if tot_val_mm > 0 else 0.0
    terr_cnt = int(len(df[df["Orden_Entidad"] == "Territorial"]))
    pct_terr_cnt = (terr_cnt / len(df_secop)) if len(df_secop) > 0 else 0.0

    aseo_tot = float(df[df["Rubro"] == "4. Aseo y cafetería"]["Valor_MM"].sum())
    aseo_tvec = float(df[(df["Rubro"] == "4. Aseo y cafetería") & (df["Canal"] == "TVEC")]["Valor_MM"].sum())
    pct_aseo_tvec = (aseo_tvec / aseo_tot) if aseo_tot > 0 else 0.0

    ti_tot = float(df[df["Rubro"] == "5. Tecnología"]["Valor_MM"].sum())
    ti_tvec = float(df[(df["Rubro"] == "5. Tecnología") & (df["Canal"] == "TVEC")]["Valor_MM"].sum())
    pct_ti_tvec = (ti_tvec / ti_tot) if ti_tot > 0 else 0.0
    vig_tot = float(df[df["Rubro"] == "1. Vigilancia"]["Valor_MM"].sum())
    pct_top2 = ((ti_tot + vig_tot) / tot_val_mm) if tot_val_mm > 0 else 0.0

    left_st, right_st = st.columns([1.18, 1.0], gap="large")
    with left_st:
        st.markdown("#### 📖 Storytelling Ejecutivo (Cifras Dinámicas en Vivo)")
        st.markdown(
            story_card(
                "01", "La Fotografía del Gasto Esencial",
                f"{fmt_b(tot_val_mm)} movilizados en 5 categorías críticas para operar el Estado",
                f"Entre 2021 y 2026 (corte {fecha_corte_str}), <b>{fmt_int(n_ent)}</b> entidades compradoras contrataron con <b>{fmt_int(n_prov)}</b> proveedores únicos en Tecnología, Vigilancia, Aseo y cafetería, Tiquetes y Papelería. Solo <b>Tecnología ({fmt_b(ti_tot)})</b> y <b>Vigilancia ({fmt_b(vig_tot)})</b> concentran el <b>{fmt_pct(pct_top2)}</b> del gasto total.",
                CCE_NAVY,
            ),
            unsafe_allow_html=True,
        )
        st.markdown(
            story_card(
                "02", "Un País de Dos Velocidades Territoriales",
                f"Bogotá concentra el {fmt_pct(pct_bog)} del monto, pero las regiones firman el {fmt_pct(pct_terr_cnt)} de los contratos SECOP",
                f"Mientras el gasto en pesos se concentra en entidades nacionales y distritales ubicadas en <b>Bogotá, D.C. ({fmt_mm(bog_mm)})</b>, Antioquia, Valle y Cundinamarca, el volumen operativo de miles de procesos pequeños de papelería, aseo y tecnología ocurre en municipios y gobernaciones de los 33 departamentos.",
                CCE_STEEL,
            ),
            unsafe_allow_html=True,
        )
        st.markdown(
            story_card(
                "03", "Transición Digital Consolidada",
                f"El {fmt_pct(pct_mig_s2)} del valor en SECOP ya opera en SECOP II y TVEC casi duplicó su peso",
                f"SECOP I se redujo drásticamente frente a 2021, mientras el gasto agregado por la <b>Tienda Virtual (TVEC)</b> alcanzó <b>{fmt_mm(val_tvec_mm)} ({fmt_pct(pct_tvec)})</b>, consolidando contratos de mayor escala y reduciendo la fragmentación de compras repetitivas.",
                CCE_BURGUNDY,
            ),
            unsafe_allow_html=True,
        )
        st.markdown(
            story_card(
                "04", "El Clímax Estratégico: Oportunidad de Nuevos AMP",
                f"Aseo ya alcanza {fmt_pct(pct_aseo_tvec)} en TVEC; quedan {fmt_b(val_amp_oport_mm)} en SECOP sin AMP vigente",
                f"La evidencia demuestra que cuando existe un Acuerdo Marco activo y competitivo, las entidades lo adoptan masivamente: <b>Aseo y cafetería</b> canaliza el <b>{fmt_pct(pct_aseo_tvec)}</b> vía TVEC y <b>Tecnología</b> el <b>{fmt_pct(pct_ti_tvec)}</b>. En contraste, <b>Vigilancia, Tiquetes y Papelería</b> (sin AMP vigente; Papelería solo tuvo 3 órdenes en 2021 y Tiquetes operó hasta 2023) ejecutan <b>{fmt_mm(val_amp_oport_mm)}</b> contrato a contrato en SECOP.",
                CCE_OCHRE,
            ),
            unsafe_allow_html=True,
        )

    with right_st:
        st.markdown("#### 🎯 Radiografía Instantánea por Rubro")
        rub_sum = (
            df.groupby("Rubro", observed=True)
            .agg(
                SECOP_MM=("SECOP_MM", "sum"),
                TVEC_MM=("TVEC_MM", "sum"),
                Total_MM=("Valor_MM", "sum"),
                Registros=("ID_Registro", "count"),
            )
            .reset_index()
        )
        rub_sum["% Total"] = rub_sum["Total_MM"] / max(tot_val_mm, 1e-9) * 100
        rub_sum["% TVEC"] = np.where(rub_sum["Total_MM"] > 0, rub_sum["TVEC_MM"] / rub_sum["Total_MM"] * 100, 0.0)
        rub_sum = rub_sum.sort_values("Total_MM", ascending=True)

        fig_r0 = go.Figure()
        fig_r0.add_trace(go.Bar(
            y=rub_sum["Rubro"], x=rub_sum["SECOP_MM"], name="SECOP (I + II)", orientation="h",
            marker_color=CCE_NAVY, text=[fmt_mm(v, 0) if v > 800 else "" for v in rub_sum["SECOP_MM"]],
            textposition="inside", hovertemplate="<b>%{y}</b><br>SECOP: $%{x:,.2f} MM<extra></extra>",
        ))
        fig_r0.add_trace(go.Bar(
            y=rub_sum["Rubro"], x=rub_sum["TVEC_MM"], name="TVEC (Tienda Virtual)", orientation="h",
            marker_color=CCE_OCHRE, text=[fmt_mm(v, 0) if v > 800 else "" for v in rub_sum["TVEC_MM"]],
            textposition="inside", hovertemplate="<b>%{y}</b><br>TVEC: $%{x:,.2f} MM<extra></extra>",
        ))
        fig_r0.update_layout(barmode="stack", title="Gasto Consolidado por Rubro ($ MM) — SECOP vs. TVEC", xaxis_title="Miles de Millones COP ($ MM)")
        st.plotly_chart(style_plotly(fig_r0, height=340), width="stretch")

        tbl_disp = rub_sum.sort_values("Total_MM", ascending=False).copy()
        st.dataframe(
            tbl_disp[["Rubro", "SECOP_MM", "TVEC_MM", "Total_MM", "% Total", "% TVEC", "Registros"]],
            hide_index=True,
            width="stretch",
            column_config={
                "Rubro": st.column_config.TextColumn("Rubro", width="medium"),
                "SECOP_MM": st.column_config.NumberColumn("SECOP ($ MM)", format="$ %,.2f"),
                "TVEC_MM": st.column_config.NumberColumn("TVEC ($ MM)", format="$ %,.2f"),
                "Total_MM": st.column_config.NumberColumn("Total ($ MM)", format="$ %,.2f"),
                "% Total": st.column_config.ProgressColumn("% Total", min_value=0, max_value=100, format="%.1f%%"),
                "% TVEC": st.column_config.ProgressColumn("% TVEC", min_value=0, max_value=100, format="%.1f%%"),
                "Registros": st.column_config.NumberColumn("Registros", format="%,d"),
            },
        )
        st.markdown(
            """
            <div class="cce-callout">
                <b>Fuente oficial activa:</b> <code>Consolidado_SECOP_TVEC_Rubros_2021_2026_v3 1.xlsx</code>
                (<b>229.378</b> registros/órdenes por <b>$77.659,47 MM</b>; 22 instrumentos TVEC válidos incluyendo
                Papelería 2021 y Tiquetes 2021–2023, con depuración completa de atípicos: peajes INVIAS, Fonseca ×1.000,
                La Mesa ×1.000, TransMiCable, Puerto Nare, El Cerrito, San Martín, El Espino, Neira y Tránsito Tunja). Consulta la pestaña <b>5. Comparativo y Auditoría</b> para el cruce vs. Estudio Presidencia.
            </div>
            """,
            unsafe_allow_html=True,
        )


# ------------------------------------------------------------------------------
# TAB 1: PANORAMA NACIONAL Y MAPA COROPLÉTICO DEPARTAMENTAL
# ------------------------------------------------------------------------------
with tab1:
    # Agregación sobre los 33 departamentos DANE (incluye ceros si filtro deja vacíos)
    dep_agg = (
        df.groupby("Departamento", observed=True)
        .agg(
            Valor_MM=("Valor_MM", "sum"),
            SECOP_MM=("SECOP_MM", "sum"),
            TVEC_MM=("TVEC_MM", "sum"),
            Registros=("ID_Registro", "count"),
            Entidades=("Entidad", "nunique"),
        )
        .reset_index()
    )
    base_33 = pd.DataFrame({"Departamento": ALL_33_DANE})
    dep_map = base_33.merge(dep_agg, on="Departamento", how="left")
    for _nc in ["Valor_MM", "SECOP_MM", "TVEC_MM", "Registros", "Entidades"]:
        dep_map[_nc] = dep_map[_nc].fillna(0)
    dep_map["Registros"] = dep_map["Registros"].astype(int)
    dep_map["Entidades"] = dep_map["Entidades"].astype(int)
    dep_map["Pct_Nac"] = np.where(tot_val_mm > 0, dep_map["Valor_MM"] / tot_val_mm * 100, 0.0)
    rng_info = dep_map["Valor_MM"].map(classify_map_range)
    dep_map["Rango"] = [x[0] for x in rng_info]
    dep_map["Nivel"] = [x[1] for x in rng_info]
    dep_map["Valor_Txt"] = dep_map["Valor_MM"].map(fmt_mm)
    dep_map["SECOP_Txt"] = dep_map["SECOP_MM"].map(fmt_mm)
    dep_map["TVEC_Txt"] = dep_map["TVEC_MM"].map(fmt_mm)

    col_map, col_time = st.columns([1.08, 1.0], gap="medium")

    with col_map:
        st.markdown("#### 🗺️ Distribución Territorial del Gasto ($ MM) — 33 Departamentos DANE")
        sel_ranges = st.multiselect(
            "Filtrar departamentos por rango de gasto (escala azul sin solapamiento):",
            options=[r[0] for r in MAP_RANGES],
            key="f_map_ranges",
            placeholder="Todos los rangos visibles en el mapa...",
        )
        dep_plot = dep_map.copy()
        if sel_ranges:
            dep_plot["Rango_Plot"] = np.where(dep_plot["Rango"].isin(sel_ranges), dep_plot["Rango"], "Sin datos / N.D.")
        else:
            dep_plot["Rango_Plot"] = dep_plot["Rango"]

        fig_map = px.choropleth(
            dep_plot,
            geojson=colombia_geojson,
            locations="Departamento",
            featureidkey="properties.name",
            color="Rango_Plot",
            category_orders={"Rango_Plot": [r[0] for r in MAP_RANGES]},
            color_discrete_map=MAP_COLOR_DICT,
            custom_data=["Departamento", "Valor_Txt", "SECOP_Txt", "TVEC_Txt", "Registros", "Entidades", "Pct_Nac", "Rango"],
        )
        fig_map.update_traces(
            marker_line_color="#FFFFFF",
            marker_line_width=0.9,
            hovertemplate=(
                "<b>%{customdata[0]}</b><br>"
                "Rango: %{customdata[7]}<br>"
                "Total: <b>%{customdata[1]}</b> (%{customdata[6]:.2f}%)<br>"
                "SECOP: %{customdata[2]} | TVEC: %{customdata[3]}<br>"
                "Registros: %{customdata[4]:,} | Entidades: %{customdata[5]:,}"
                "<extra></extra>"
            ),
        )
        fig_map.update_geos(fitbounds="locations", visible=False, bgcolor="#FFFFFF")
        fig_map.update_layout(
            height=505,
            margin=dict(l=0, r=0, t=8, b=0),
            paper_bgcolor="#FFFFFF",
            showlegend=False,
            hoverlabel=dict(bgcolor="#FFFFFF", bordercolor="#18437F", font_size=12),
        )
        st.plotly_chart(fig_map, width="stretch")

        # Barra visual de leyenda degradada azul idéntica a la línea CCE
        legend_html = '<div class="cce-legend-strip">'
        for lbl, hex_c, _ in MAP_RANGES:
            cnt_r = int((dep_map["Rango"] == lbl).sum())
            legend_html += f'<div class="cce-legend-item"><div class="cce-legend-bar" style="background:{hex_c};"></div>{lbl}<br><span style="color:#64748B;font-weight:500;">({cnt_r} dptos)</span></div>'
        legend_html += "</div>"
        st.markdown(legend_html, unsafe_allow_html=True)

        nd_row = dep_agg[dep_agg["Departamento"] == "No Definido"]
        if not nd_row.empty:
            st.caption(
                f"Nota territorial: {fmt_int(nd_row['Registros'].iloc[0])} contratos SECOP "
                f"({fmt_mm(nd_row['Valor_MM'].iloc[0])}) registran departamento «No Definido» en Datos Abiertos."
            )

    with col_time:
        # Evolución Anual SECOP vs TVEC + línea % TVEC
        yr_agg = (
            df.groupby(["Anio", "Canal"], observed=True)["Valor_MM"]
            .sum()
            .unstack(fill_value=0.0)
            .reindex(columns=["SECOP", "TVEC"], fill_value=0.0)
            .reset_index()
        )
        yr_agg["Total"] = yr_agg["SECOP"] + yr_agg["TVEC"]
        yr_agg["Pct_TVEC"] = np.where(yr_agg["Total"] > 0, yr_agg["TVEC"] / yr_agg["Total"] * 100, 0.0)

        fig_yr = go.Figure()
        fig_yr.add_trace(go.Bar(
            x=yr_agg["Anio"], y=yr_agg["SECOP"], name="SECOP (I + II)", marker_color=CCE_NAVY,
            hovertemplate="<b>%{x}</b><br>SECOP: $%{y:,.2f} MM<extra></extra>",
        ))
        fig_yr.add_trace(go.Bar(
            x=yr_agg["Anio"], y=yr_agg["TVEC"], name="TVEC (Tienda Virtual)", marker_color=CCE_OCHRE,
            hovertemplate="<b>%{x}</b><br>TVEC: $%{y:,.2f} MM<extra></extra>",
        ))
        fig_yr.add_trace(go.Scatter(
            x=yr_agg["Anio"], y=yr_agg["Pct_TVEC"], name="% Adopción TVEC", yaxis="y2",
            mode="lines+markers", line=dict(color=CCE_BURGUNDY, width=2.6),
            marker=dict(size=8, color=CCE_BURGUNDY, line=dict(color="#FFFFFF", width=1.5)),
            hovertemplate="<b>%{x}</b><br>% TVEC: %{y:.1f}%<extra></extra>",
        ))
        for _, r_yr in yr_agg.iterrows():
            fig_yr.add_annotation(
                x=r_yr["Anio"], y=r_yr["Pct_TVEC"], yref="y2",
                text=f"<b>{r_yr['Pct_TVEC']:.1f}%</b>",
                showarrow=False, yshift=14,
                font=dict(size=10, color=CCE_BURGUNDY),
                bgcolor="rgba(255,255,255,0.92)",
                bordercolor=CCE_BURGUNDY, borderwidth=1, borderpad=2,
            )
        fig_yr.update_layout(
            barmode="stack",
            title="Evolución Anual ($ MM) y Crecimiento de % TVEC (2021–2026)",
            xaxis=dict(dtick=1),
            yaxis=dict(title="Valor ($ MM)"),
            yaxis2=dict(title="% TVEC", overlaying="y", side="right", range=[0, max(35, float(yr_agg["Pct_TVEC"].max()) * 1.48)], showgrid=False, ticksuffix="%"),
        )
        st.plotly_chart(style_plotly(fig_yr, height=315), width="stretch")

        # Estacionalidad mensual interanual
        mes_agg = (
            df.groupby(["Anio", "Mes_Num", "Mes_Corto"], observed=True)["Valor_MM"]
            .sum()
            .reset_index()
            .sort_values(["Anio", "Mes_Num"])
        )
        fig_mes = px.line(
            mes_agg,
            x="Mes_Corto",
            y="Valor_MM",
            color="Anio",
            markers=True,
            category_orders={"Mes_Corto": MESES_ORDEN},
            color_discrete_map=PALETTE_ANIO,
            title="Estacionalidad Mensual del Gasto ($ MM) — Comparativo 2021–2026",
            labels={"Mes_Corto": "", "Valor_MM": "Valor ($ MM)", "Anio": "Año"},
        )
        fig_mes.update_traces(line=dict(width=2.2), hovertemplate="<b>%{x}</b><br>$%{y:,.2f} MM<extra></extra>")
        st.plotly_chart(style_plotly(fig_mes, height=315), width="stretch")

    # Fila inferior: Top 15 Departamentos
    st.markdown("#### 📍 Top 15 Departamentos por Cuantía Contratada ($ MM)")
    top_dep = dep_map.sort_values("Valor_MM", ascending=False).head(15).sort_values("Valor_MM", ascending=True)
    fig_tdep = go.Figure()
    fig_tdep.add_trace(go.Bar(y=top_dep["Departamento"], x=top_dep["SECOP_MM"], name="SECOP", orientation="h", marker_color=CCE_NAVY))
    fig_tdep.add_trace(go.Bar(y=top_dep["Departamento"], x=top_dep["TVEC_MM"], name="TVEC", orientation="h", marker_color=CCE_OCHRE))
    fig_tdep.update_layout(barmode="stack", xaxis_title="Miles de Millones COP ($ MM)")
    st.plotly_chart(style_plotly(fig_tdep, height=370), width="stretch")


# ------------------------------------------------------------------------------
# TAB 2: RUBROS, EVOLUCIÓN SECOP I→II, MODALIDADES Y CLASES UNSPSC
# ------------------------------------------------------------------------------
with tab2:
    m1, m2, m3, m4 = st.columns(4)
    prom_mm = (tot_val_mm / tot_regs) if tot_regs > 0 else 0.0
    m1.markdown(kpi_card("Ticket Promedio Global", fmt_mm(prom_mm, 3), "Valor promedio por contrato/OC", CCE_NAVY), unsafe_allow_html=True)
    m2.markdown(kpi_card("% Migración a SECOP II", fmt_pct(pct_mig_s2), f"SECOP II: {fmt_mm(val_s2_mm)}", CCE_BURGUNDY), unsafe_allow_html=True)
    m3.markdown(kpi_card("Entidades Compradoras", fmt_int(n_ent), "En universo seleccionado", CCE_STEEL), unsafe_allow_html=True)
    m4.markdown(kpi_card("Proveedores Únicos (NIT)", fmt_int(n_prov), "Consolidados por identificación", CCE_OCHRE), unsafe_allow_html=True)

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

    # Matriz Rubro x Vigencia interactiva
    c_ctrl1, c_ctrl2 = st.columns([1, 1])
    with c_ctrl1:
        mat_metric = st.radio("Métrica de la matriz Rubro × Vigencia:", ["Valor ($ MM)", "N° Registros / Órdenes"], horizontal=True)
    with c_ctrl2:
        mat_canal = st.radio("Desglose de canal en la matriz:", ["Consolidado (SECOP + TVEC)", "Solo SECOP", "Solo SECOP I", "Solo SECOP II", "Solo TVEC"], horizontal=True)

    df_mat = df
    if mat_canal == "Solo SECOP":
        df_mat = df[df["Canal"] == "SECOP"]
    elif mat_canal == "Solo SECOP I":
        df_mat = df[df["Plataforma"] == "SECOP I"]
    elif mat_canal == "Solo SECOP II":
        df_mat = df[df["Plataforma"] == "SECOP II"]
    elif mat_canal == "Solo TVEC":
        df_mat = df[df["Canal"] == "TVEC"]

    if mat_metric == "Valor ($ MM)":
        piv = df_mat.pivot_table(index="Rubro", columns="Anio", values="Valor_MM", aggfunc="sum", fill_value=0.0, observed=False)
        piv.columns = [str(c) for c in piv.columns]
        piv["Total 2021–2026"] = piv.sum(axis=1)
        piv.loc["TOTAL GENERAL"] = piv.sum(axis=0)
        st.dataframe(cce_blue_heatmap(piv, "${:,.2f}"), width="stretch")
    else:
        piv = df_mat.pivot_table(index="Rubro", columns="Anio", values="ID_Registro", aggfunc="count", fill_value=0, observed=False)
        piv.columns = [str(c) for c in piv.columns]
        piv["Total 2021–2026"] = piv.sum(axis=1)
        piv.loc["TOTAL GENERAL"] = piv.sum(axis=0)
        st.dataframe(cce_blue_heatmap(piv, "{:,.0f}"), width="stretch")

    col_p2a, col_p2b = st.columns(2, gap="medium")
    with col_p2a:
        # Transición SECOP I vs SECOP II vs TVEC
        pl_yr = (
            df.groupby(["Anio", "Plataforma"], observed=True)["Valor_MM"]
            .sum()
            .reset_index()
        )
        fig_pl = px.bar(
            pl_yr, x="Anio", y="Valor_MM", color="Plataforma", barmode="stack",
            color_discrete_map=PALETTE_PLAT,
            category_orders={"Plataforma": ["SECOP I", "SECOP II", "TVEC"]},
            title="Transición Digital: SECOP I vs. SECOP II vs. TVEC ($ MM)",
            labels={"Anio": "Vigencia", "Valor_MM": "Valor ($ MM)", "Plataforma": ""},
        )
        fig_pl.update_xaxes(dtick=1)
        st.plotly_chart(style_plotly(fig_pl, height=340), width="stretch")

    with col_p2b:
        # Combo Valor vs Volumen
        dyn = df.groupby("Anio", observed=True).agg(Valor_MM=("Valor_MM", "sum"), Registros=("ID_Registro", "count")).reset_index()
        fig_dyn = go.Figure()
        fig_dyn.add_trace(go.Bar(
            x=dyn["Anio"], y=dyn["Valor_MM"], name="Valor ($ MM)", marker_color=CCE_NAVY,
            text=[fmt_mm(v, 0) for v in dyn["Valor_MM"]], textposition="outside",
            hovertemplate="<b>%{x}</b><br>Valor: $%{y:,.2f} MM<extra></extra>",
        ))
        fig_dyn.add_trace(go.Scatter(
            x=dyn["Anio"], y=dyn["Registros"], name="N° Registros / Órdenes", yaxis="y2",
            mode="lines+markers+text", line=dict(color=CCE_OCHRE, width=2.8), marker=dict(size=8),
            text=[fmt_int(n) for n in dyn["Registros"]], textposition="top center", textfont=dict(color="#9A5B13", size=10),
            hovertemplate="<b>%{x}</b><br>Registros: %{y:,}<extra></extra>",
        ))
        fig_dyn.update_layout(
            title="Dinámica Anual: Cuantía ($ MM) vs. Volumen de Contratos",
            xaxis=dict(dtick=1),
            yaxis=dict(title="Valor ($ MM)", range=[0, float(dyn["Valor_MM"].max()) * 1.22]),
            yaxis2=dict(title="Registros / Órdenes", overlaying="y", side="right", showgrid=False, range=[0, float(dyn["Registros"].max()) * 1.25]),
        )
        st.plotly_chart(style_plotly(fig_dyn, height=340), width="stretch")

    col_p2c, col_p2d = st.columns(2, gap="medium")
    with col_p2c:
        mod_agg = (
            df.groupby("Modalidad", observed=True)
            .agg(Valor_MM=("Valor_MM", "sum"), Registros=("ID_Registro", "count"))
            .reset_index()
            .sort_values("Valor_MM", ascending=False)
            .head(10)
            .sort_values("Valor_MM", ascending=True)
        )
        fig_mod = px.bar(
            mod_agg, y="Modalidad", x="Valor_MM", orientation="h",
            color_discrete_sequence=[CCE_NAVY],
            text=[fmt_mm(v, 0) for v in mod_agg["Valor_MM"]],
            custom_data=["Registros"],
            title="Distribución por Modalidad de Contratación ($ MM)",
            labels={"Modalidad": "", "Valor_MM": "Valor ($ MM)"},
        )
        fig_mod.update_traces(textposition="outside", hovertemplate="<b>%{y}</b><br>Valor: $%{x:,.2f} MM<br>Contratos: %{customdata[0]:,}<extra></extra>")
        fig_mod.update_xaxes(range=[0, float(mod_agg["Valor_MM"].max()) * 1.22])
        st.plotly_chart(style_plotly(fig_mod, height=380, legend_top=False), width="stretch")

    with col_p2d:
        uns_agg = (
            df_secop.groupby("Clase_UNSPSC", observed=True)
            .agg(Valor_MM=("Valor_MM", "sum"), Registros=("ID_Registro", "count"))
            .reset_index()
            .sort_values("Valor_MM", ascending=False)
            .head(12)
            .sort_values("Valor_MM", ascending=True)
        )
        uns_agg["Label"] = uns_agg["Clase_UNSPSC"].astype(str).str.slice(0, 52)
        fig_uns = px.bar(
            uns_agg, y="Label", x="Valor_MM", orientation="h",
            color_discrete_sequence=[CCE_STEEL],
            text=[fmt_mm(v, 0) for v in uns_agg["Valor_MM"]],
            custom_data=["Clase_UNSPSC", "Registros"],
            title="Top 12 Clases UNSPSC en SECOP ($ MM)",
            labels={"Label": "", "Valor_MM": "Valor SECOP ($ MM)"},
        )
        fig_uns.update_traces(textposition="outside", hovertemplate="<b>%{customdata[0]}</b><br>Valor: $%{x:,.2f} MM<br>Contratos: %{customdata[1]:,}<extra></extra>")
        fig_uns.update_xaxes(range=[0, float(uns_agg["Valor_MM"].max()) * 1.22] if not uns_agg.empty else None)
        st.plotly_chart(style_plotly(fig_uns, height=380, legend_top=False), width="stretch")


# ------------------------------------------------------------------------------
# TAB 3: TIENDA VIRTUAL (TVEC) Y BRECHA DE AGREGACIÓN AMP
# ------------------------------------------------------------------------------
with tab3:
    n_inst = int(df_tvec["Instrumento_TVEC"].nunique()) if not df_tvec.empty else 0
    prom_tvec = (val_tvec_mm / len(df_tvec)) if len(df_tvec) > 0 else 0.0

    t1, t2, t3, t4, t5 = st.columns(5)
    t1.markdown(kpi_card("Valor TVEC", fmt_mm(val_tvec_mm), "22 instrumentos válidos (4 rubros)", CCE_NAVY), unsafe_allow_html=True)
    t2.markdown(kpi_card("Órdenes de Compra", fmt_int(len(df_tvec)), "Sin 184 canceladas ni 11 fuera de rubro", CCE_STEEL), unsafe_allow_html=True)
    t3.markdown(kpi_card("% Adopción TVEC", fmt_pct(pct_tvec), "Sobre universo filtrado", CCE_OCHRE), unsafe_allow_html=True)
    t4.markdown(kpi_card("Ticket Promedio TVEC", fmt_mm(prom_tvec, 2), f"{n_inst} instrumentos activos", CCE_BURGUNDY), unsafe_allow_html=True)
    t5.markdown(kpi_card("SECOP sin AMP Vigente", fmt_mm(val_amp_oport_mm), "Vigilancia + Tiquetes + Papelería", CCE_CRIMSON), unsafe_allow_html=True)

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
    st.markdown(
        f"""
        <div class="cce-callout-warn">
            <b>Mensaje clave para toma de decisiones AMP:</b> En <code>Consolidado v3 1</code>, <b>Aseo y cafetería</b> ya canaliza el
            <b>{fmt_pct(pct_aseo_tvec)}</b> de su gasto por Tienda Virtual y <b>Tecnología</b> el <b>{fmt_pct(pct_ti_tvec)}</b>.
            Entretanto, <b>Vigilancia</b> (sin AMP), <b>Papelería</b> (solo 3 órdenes en 2021) y <b>Tiquetes</b> (órdenes solo hasta 2023)
            ejecutan <b>{fmt_mm(val_amp_oport_mm)} ({fmt_b(val_amp_oport_mm)})</b> por fuera de instrumentos de agregación en SECOP.
        </div>
        """,
        unsafe_allow_html=True,
    )

    col_t3a, col_t3b = st.columns([1.25, 1.0], gap="medium")
    with col_t3a:
        if not df_tvec.empty:
            inst_agg = (
                df_tvec.groupby(["Instrumento_TVEC", "Rubro_Corto"], observed=True)
                .agg(Valor_MM=("Valor_MM", "sum"), Ordenes=("ID_Registro", "count"))
                .reset_index()
                .sort_values("Valor_MM", ascending=True)
            )
            inst_agg["Label"] = inst_agg["Instrumento_TVEC"].astype(str).str.slice(0, 48)
            fig_inst = px.bar(
                inst_agg, y="Label", x="Valor_MM", color="Rubro_Corto", orientation="h",
                color_discrete_map=PALETTE_RUBRO,
                text=[fmt_mm(v, 0) if v >= 50 else "" for v in inst_agg["Valor_MM"]],
                custom_data=["Instrumento_TVEC", "Ordenes"],
                title="Ranking de Instrumentos de Agregación de Demanda TVEC ($ MM)",
                labels={"Label": "", "Valor_MM": "Valor TVEC ($ MM)", "Rubro_Corto": ""},
            )
            fig_inst.update_traces(textposition="outside", hovertemplate="<b>%{customdata[0]}</b><br>Valor: $%{x:,.2f} MM<br>Órdenes: %{customdata[1]:,}<extra></extra>")
            fig_inst.update_xaxes(range=[0, float(inst_agg["Valor_MM"].max()) * 1.22])
            st.plotly_chart(style_plotly(fig_inst, height=480), width="stretch")
        else:
            st.info("No hay órdenes TVEC con los filtros actuales.")

    with col_t3b:
        # Brecha de agregación 100% apilada por rubro
        br_agg = (
            df.groupby(["Rubro", "Canal"], observed=True)["Valor_MM"]
            .sum()
            .reset_index()
        )
        br_tot = br_agg.groupby("Rubro", observed=True)["Valor_MM"].transform("sum")
        br_agg["Pct"] = np.where(br_tot > 0, br_agg["Valor_MM"] / br_tot * 100, 0.0)
        fig_br = px.bar(
            br_agg, y="Rubro", x="Pct", color="Canal", orientation="h", barmode="stack",
            color_discrete_map=PALETTE_CANAL,
            category_orders={"Rubro": list(reversed(RUBROS_ORDEN)), "Canal": ["SECOP", "TVEC"]},
            text=[f"{p:.1f}%" if p >= 6 else "" for p in br_agg["Pct"]],
            custom_data=["Valor_MM"],
            title="Brecha de Agregación: % SECOP vs. % TVEC por Rubro",
            labels={"Rubro": "", "Pct": "% del gasto del rubro", "Canal": ""},
        )
        fig_br.update_traces(textposition="inside", hovertemplate="<b>%{y} — %{fullData.name}</b><br>Participación: %{x:.1f}%<br>Valor: $%{customdata[0]:,.2f} MM<extra></extra>")
        fig_br.update_xaxes(range=[0, 100], ticksuffix="%")
        st.plotly_chart(style_plotly(fig_br, height=275), width="stretch")

        # Evolución anual TVEC Aseo vs Tecnología
        if not df_tvec.empty:
            tv_yr = df_tvec.groupby(["Anio", "Rubro_Corto"], observed=True)["Valor_MM"].sum().reset_index()
            fig_tvyr = px.bar(
                tv_yr, x="Anio", y="Valor_MM", color="Rubro_Corto", barmode="group",
                color_discrete_map=PALETTE_RUBRO,
                title="Evolución Anual TVEC por Rubro ($ MM)",
                labels={"Anio": "", "Valor_MM": "Valor TVEC ($ MM)", "Rubro_Corto": ""},
            )
            fig_tvyr.update_xaxes(dtick=1)
            st.plotly_chart(style_plotly(fig_tvyr, height=275), width="stretch")

    # Tamaño empresarial proveedor TVEC
    if not df_tvec.empty:
        col_tam1, col_tam2 = st.columns([1.0, 1.2], gap="medium")
        tam_agg = (
            df_tvec.groupby("Tamano_Proveedor_TVEC", observed=True)
            .agg(Valor_MM=("Valor_MM", "sum"), Ordenes=("ID_Registro", "count"), Proveedores=("NIT_Proveedor", "nunique"))
            .reset_index()
            .sort_values("Valor_MM", ascending=False)
        )
        tam_agg["% TVEC"] = tam_agg["Valor_MM"] / max(val_tvec_mm, 1e-9) * 100
        with col_tam1:
            fig_tam = px.pie(
                tam_agg, names="Tamano_Proveedor_TVEC", values="Valor_MM", hole=0.52,
                color_discrete_sequence=[CCE_NAVY, CCE_OCHRE, CCE_STEEL, CCE_BURGUNDY, "#468AD4", "#94A3B8", "#CBD5E1"],
                title="Participación por Tamaño Empresarial en TVEC ($ MM)",
            )
            fig_tam.update_traces(textinfo="percent+label", textposition="outside")
            st.plotly_chart(style_plotly(fig_tam, height=340, legend_top=False), width="stretch")
        with col_tam2:
            st.markdown("#### 🏢 Democratización de la Compra Pública en TVEC (UT y MiPymes)")
            st.dataframe(
                tam_agg,
                hide_index=True,
                width="stretch",
                column_config={
                    "Tamano_Proveedor_TVEC": st.column_config.TextColumn("Tamaño Proveedor"),
                    "Valor_MM": st.column_config.NumberColumn("Valor TVEC ($ MM)", format="$ %,.2f"),
                    "% TVEC": st.column_config.ProgressColumn("% Participación", min_value=0, max_value=100, format="%.1f%%"),
                    "Ordenes": st.column_config.NumberColumn("Órdenes", format="%,d"),
                    "Proveedores": st.column_config.NumberColumn("Proveedores Únicos", format="%,d"),
                },
            )


# ------------------------------------------------------------------------------
# TAB 4: ENTIDADES, PROVEEDORES Y BUSCADOR CONTRACTUAL AUDITABLE
# ------------------------------------------------------------------------------
with tab4:
    s1, s2, s3 = st.columns(3)
    q_ent = s1.text_input("🔎 Buscar Entidad Compradora:", placeholder="Ej: UNP, RNEC, MEDELLIN, SENA...")
    q_prov = s2.text_input("🔎 Buscar Proveedor:", placeholder="Ej: ETB, CONTROLES, SOFTWAREONE...")
    q_obj = s3.text_input("🔎 Buscar palabra en Objeto Contractual:", placeholder="Ej: escoltas, nube, tiquetes, toner...")

    df_busq = df
    if q_ent.strip():
        df_busq = df_busq[df_busq["Entidad"].astype(str).str.contains(q_ent.strip().upper(), na=False, regex=False)]
    if q_prov.strip():
        df_busq = df_busq[df_busq["Proveedor"].astype(str).str.contains(q_prov.strip().upper(), na=False, regex=False)]
    if q_obj.strip():
        df_busq = df_busq[df_busq["Objeto"].astype(str).str.contains(q_obj.strip(), case=False, na=False, regex=False)]

    b1, b2, b3, b4 = st.columns(4)
    b1.markdown(kpi_card("Contratos Encontrados", fmt_int(len(df_busq)), "Coincidencias de búsqueda", CCE_NAVY), unsafe_allow_html=True)
    b2.markdown(kpi_card("Valor Encontrado", fmt_mm(df_busq["Valor_MM"].sum()), fmt_b(df_busq["Valor_MM"].sum()), CCE_OCHRE), unsafe_allow_html=True)
    b3.markdown(kpi_card("Entidades", fmt_int(df_busq["Entidad"].nunique()), "Compradoras únicas", CCE_STEEL), unsafe_allow_html=True)
    b4.markdown(kpi_card("Proveedores", fmt_int(df_busq["NIT_Proveedor"].nunique()), "NIT únicos", CCE_BURGUNDY), unsafe_allow_html=True)

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

    if df_busq.empty:
        st.warning("No se encontraron contratos con esos criterios de búsqueda.")
    else:
        col_e1, col_e2 = st.columns(2, gap="medium")
        with col_e1:
            top_e = (
                df_busq.groupby("Entidad", observed=True)
                .agg(Valor_MM=("Valor_MM", "sum"), Contratos=("ID_Registro", "count"))
                .reset_index()
                .sort_values("Valor_MM", ascending=False)
                .head(15)
                .sort_values("Valor_MM", ascending=True)
            )
            top_e["Label"] = top_e["Entidad"].astype(str).str.slice(0, 44)
            fig_e = px.bar(
                top_e, y="Label", x="Valor_MM", orientation="h", color_discrete_sequence=[CCE_NAVY],
                text=[fmt_mm(v, 0) for v in top_e["Valor_MM"]], custom_data=["Entidad", "Contratos"],
                title="Top 15 Entidades Compradoras ($ MM)", labels={"Label": "", "Valor_MM": "Valor ($ MM)"},
            )
            fig_e.update_traces(textposition="outside", hovertemplate="<b>%{customdata[0]}</b><br>$%{x:,.2f} MM | %{customdata[1]:,} regs<extra></extra>")
            fig_e.update_xaxes(range=[0, float(top_e["Valor_MM"].max()) * 1.24])
            st.plotly_chart(style_plotly(fig_e, height=400, legend_top=False), width="stretch")

        with col_e2:
            top_p = (
                df_busq.groupby("Proveedor", observed=True)
                .agg(Valor_MM=("Valor_MM", "sum"), Contratos=("ID_Registro", "count"))
                .reset_index()
                .sort_values("Valor_MM", ascending=False)
                .head(15)
                .sort_values("Valor_MM", ascending=True)
            )
            top_p["Label"] = top_p["Proveedor"].astype(str).str.slice(0, 44)
            fig_p = px.bar(
                top_p, y="Label", x="Valor_MM", orientation="h", color_discrete_sequence=[CCE_BURGUNDY],
                text=[fmt_mm(v, 0) for v in top_p["Valor_MM"]], custom_data=["Proveedor", "Contratos"],
                title="Top 15 Proveedores Contratistas ($ MM)", labels={"Label": "", "Valor_MM": "Valor ($ MM)"},
            )
            fig_p.update_traces(textposition="outside", hovertemplate="<b>%{customdata[0]}</b><br>$%{x:,.2f} MM | %{customdata[1]:,} regs<extra></extra>")
            fig_p.update_xaxes(range=[0, float(top_p["Valor_MM"].max()) * 1.24])
            st.plotly_chart(style_plotly(fig_p, height=400, legend_top=False), width="stretch")

        # Tabla Auditable con Enlace Directo + Descarga CSV
        col_hdr_tbl, col_dl = st.columns([3, 1])
        with col_hdr_tbl:
            st.markdown("#### 📄 Tabla Contractual Auditable (Top 500 de mayor cuantía con enlace directo SECOP / TVEC)")
        top_500 = df_busq.nlargest(500, "Valor_MM")[
            ["ID_Registro", "Plataforma", "Rubro_Corto", "Anio", "Departamento", "Entidad", "Proveedor", "Modalidad", "Valor_MM", "Objeto", "Enlace"]
        ].copy()
        with col_dl:
            csv_bytes = top_500.to_csv(index=False, sep=";", encoding="utf-8-sig").encode("utf-8-sig")
            st.download_button(
                "⬇️ Descargar Top 500 (CSV)",
                data=csv_bytes,
                file_name="contratos_5_rubros_filtrados.csv",
                mime="text/csv",
                width="stretch",
            )

        st.dataframe(
            top_500,
            hide_index=True,
            width="stretch",
            height=410,
            column_config={
                "ID_Registro": st.column_config.TextColumn("ID Contrato / OC", width="medium"),
                "Plataforma": st.column_config.TextColumn("Plataforma", width="small"),
                "Rubro_Corto": st.column_config.TextColumn("Rubro", width="small"),
                "Anio": st.column_config.NumberColumn("Año", format="%d", width="small"),
                "Departamento": st.column_config.TextColumn("Departamento", width="small"),
                "Entidad": st.column_config.TextColumn("Entidad", width="medium"),
                "Proveedor": st.column_config.TextColumn("Proveedor", width="medium"),
                "Modalidad": st.column_config.TextColumn("Modalidad", width="small"),
                "Valor_MM": st.column_config.NumberColumn("Valor ($ MM)", format="$ %,.2f"),
                "Objeto": st.column_config.TextColumn("Objeto / Artículos", width="large"),
                "Enlace": st.column_config.LinkColumn("Enlace", display_text="Abrir 🔗", width="small"),
            },
        )


# ------------------------------------------------------------------------------
# TAB 5: EVALUACIÓN CONSOLIDADO v3 1 VS. v1 Y ESTUDIO PRESIDENCIA + ALERTAS
# ------------------------------------------------------------------------------
with tab5:
    st.markdown("#### 🔍 Evaluación Consolidado v3 1 vs. Consolidado v1 y Estudio Presidencia")

    pres_ref = {
        "1. Vigilancia": 28646.63,
        "2. Papelería": 2404.53,
        "3. Tiquetes": 2294.40,
        "4. Aseo y cafetería": 11156.67,
        "5. Tecnología": 51954.09,
    }
    v1_ref = {
        "1. Vigilancia": 20022.52,
        "2. Papelería": 1986.45,
        "3. Tiquetes": 2594.66,
        "4. Aseo y cafetería": 10541.43,
        "5. Tecnología": 46551.94,
    }
    v3_by_rub = df_raw.groupby("Rubro", observed=True)["Valor_MM"].sum().to_dict()

    comp_rows = []
    for r in RUBROS_ORDEN:
        v3_val = float(v3_by_rub.get(r, 0.0))
        v1_val = v1_ref[r]
        pr_val = pres_ref[r]
        comp_rows.append({
            "Rubro": r,
            "Consolidado v1 ($ MM)": round(v1_val, 2),
            "Consolidado v3 1 ($ MM)": round(v3_val, 2),
            "Cambio v3 vs v1 ($ MM)": round(v3_val - v1_val, 2),
            "Estudio Presidencia ($ MM)": pr_val,
            "Brecha v3 vs Presid. ($ MM)": round(v3_val - pr_val, 2),
        })
    comp_rows.append({
        "Rubro": "TOTAL (SECOP + TVEC)",
        "Consolidado v1 ($ MM)": round(sum(x["Consolidado v1 ($ MM)"] for x in comp_rows), 2),
        "Consolidado v3 1 ($ MM)": round(sum(x["Consolidado v3 1 ($ MM)"] for x in comp_rows), 2),
        "Cambio v3 vs v1 ($ MM)": round(sum(x["Cambio v3 vs v1 ($ MM)"] for x in comp_rows), 2),
        "Estudio Presidencia ($ MM)": 96456.33,
        "Brecha v3 vs Presid. ($ MM)": round(sum(x["Consolidado v3 1 ($ MM)"] for x in comp_rows) - 96456.33, 2),
    })
    comp_df = pd.DataFrame(comp_rows)

    col_a1, col_a2 = st.columns([1.3, 1.0], gap="medium")
    with col_a1:
        st.dataframe(
            comp_df,
            hide_index=True,
            width="stretch",
            column_config={
                "Consolidado v1 ($ MM)": st.column_config.NumberColumn(format="$ %,.2f"),
                "Consolidado v3 1 ($ MM)": st.column_config.NumberColumn(format="$ %,.2f"),
                "Cambio v3 vs v1 ($ MM)": st.column_config.NumberColumn(format="$ %,.2f"),
                "Estudio Presidencia ($ MM)": st.column_config.NumberColumn(format="$ %,.2f"),
                "Brecha v3 vs Presid. ($ MM)": st.column_config.NumberColumn(format="$ %,.2f"),
            },
        )
        st.markdown(
            """
            <div class="cce-callout">
                <b>Resumen de evaluación Consolidado v3 1 (depurado) vs. Estudio Presidencia ($77,66 B vs. $96,46 B; -19,5%):</b><br/>
                • <b>Avances clave en v3 1:</b> incorpora 3 acuerdos TVEC (Tiquetes cuadra 100% con Presidencia en $59,73 MM / 140 OC; Papelería suma 3 OC de 2021) y corrige todos los grandes atípicos y errores de digitación (INVIAS, Fonseca, La Mesa, TransMiCable, PAE/alimentación, Antinarcóticos, RNEC Papelería + los 6 hallazgos finales: Puerto Nare, El Cerrito, San Martín, El Espino, Neira y Tránsito Tunja; -$4.037,53 MM netos frente a v1).<br/>
                • <b>Brecha estructural frente a Presidencia (-$18,80 B):</b> SECOP II explica el 92 % por exclusión de OPS/prestación de servicios y 85 mega-contratos del Top 200 (ej. UNP escoltas $4,37 B, RNEC 2025 $3,34 B, FUTIC 2022 $1,07 B); en TVEC la diferencia bajó a solo -$556,84 MM (-3,7 %, por Grandes Superficies).
            </div>
            """,
            unsafe_allow_html=True,
        )

    with col_a2:
        secop_all = df_raw[df_raw["Canal"] == "SECOP"]
        def _secop_v3(rub_full: str, anio_val: int) -> float:
            return round(float(secop_all[(secop_all["Rubro"] == rub_full) & (secop_all["Anio"] == anio_val)]["Valor_MM"].sum()), 2)

        casos_df = pd.DataFrame([
            {"Caso": "Tecnología 2021<br>(sin Peajes INVIAS)", "Consolidado v1 ($ MM)": 8494.77, "Consolidado v3 1 ($ MM)": _secop_v3("5. Tecnología", 2021)},
            {"Caso": "Tecnología 2022<br>(sin Fonseca ×1000)", "Consolidado v1 ($ MM)": 5046.72, "Consolidado v3 1 ($ MM)": _secop_v3("5. Tecnología", 2022)},
            {"Caso": "Vigilancia 2022<br>(sin La Mesa ×1000)", "Consolidado v1 ($ MM)": 2971.81, "Consolidado v3 1 ($ MM)": _secop_v3("1. Vigilancia", 2022)},
            {"Caso": "Tiquetes 2026<br>(sin TransMiCable)",    "Consolidado v1 ($ MM)": 674.53,  "Consolidado v3 1 ($ MM)": _secop_v3("3. Tiquetes", 2026)},
        ])
        max_caso = float(casos_df["Consolidado v1 ($ MM)"].max()) if not casos_df.empty else 1000.0
        fig_casos = go.Figure()
        fig_casos.add_trace(go.Bar(x=casos_df["Caso"], y=casos_df["Consolidado v1 ($ MM)"], name="Consolidado v1 (original)", marker_color="#CBD5E1", text=[fmt_mm(v, 0) for v in casos_df["Consolidado v1 ($ MM)"]], textposition="outside"))
        fig_casos.add_trace(go.Bar(x=casos_df["Caso"], y=casos_df["Consolidado v3 1 ($ MM)"], name="Consolidado v3 1 (actual)", marker_color=CCE_NAVY, text=[fmt_mm(v, 0) for v in casos_df["Consolidado v3 1 ($ MM)"]], textposition="outside"))
        fig_casos.update_layout(barmode="group", title="Corrección Oficial en v3 1 de los 4 Casos Críticos (SECOP $ MM)", yaxis=dict(range=[0, max_caso * 1.18]))
        st.plotly_chart(style_plotly(fig_casos, height=340), width="stretch")

    # Tabla de auditoría y alertas residuales en v3 1
    if not df_audit.empty:
        has_status = "Estado_en_v3" in df_audit.columns
        n_res = int((df_audit["Estado_en_v3"] == "Aún presente en v3 1").sum()) if has_status else 0
        val_res = float(df_audit.loc[df_audit["Estado_en_v3"] == "Aún presente en v3 1", "Valor_MM"].sum()) if has_status else 0.0
        st.markdown(
            f"#### 🧾 Auditoría de Atípicos en v3 1 — {fmt_int(n_res)} alertas residuales ({fmt_mm(val_res)}) · "
            f"{fmt_int(len(df_audit) - n_res)} ya corregidos en v3 1"
        )
        fa0, fa1, fa2 = st.columns([1.2, 1.0, 1.5])
        est_sel = fa0.multiselect(
            "Estado en Consolidado v3 1:",
            options=["Aún presente en v3 1", "Corregido / Removido en v3 1"],
            default=["Aún presente en v3 1"] if has_status else [],
        )
        rub_aud_sel = fa1.multiselect("Filtrar por rubro:", sorted(df_audit["Rubro"].dropna().unique().tolist()))
        txt_aud_sel = fa2.text_input("Buscar (Entidad / Motivo / Objeto):", placeholder="Ej: Puerto Nare, Cerrito, Pasaportes, Tumaco, INVIAS...")
        aud_view = df_audit.copy()
        if has_status and est_sel:
            aud_view = aud_view[aud_view["Estado_en_v3"].isin(est_sel)]
        if rub_aud_sel:
            aud_view = aud_view[aud_view["Rubro"].isin(rub_aud_sel)]
        if txt_aud_sel.strip():
            q = txt_aud_sel.strip()
            aud_view = aud_view[
                aud_view["Entidad"].astype(str).str.contains(q, case=False, na=False)
                | aud_view["Motivo_Exclusion"].astype(str).str.contains(q, case=False, na=False)
                | aud_view["Objeto_Contractual"].astype(str).str.contains(q, case=False, na=False)
            ]
        cols_aud = (["Estado_en_v3"] if has_status else []) + ["ID_Contrato", "Rubro", "Plataforma", "Anio", "Entidad", "Valor_MM", "Motivo_Exclusion", "Objeto_Contractual", "Enlace"]
        st.dataframe(
            aud_view[cols_aud].sort_values("Valor_MM", ascending=False),
            hide_index=True,
            width="stretch",
            height=360,
            column_config={
                "Estado_en_v3": st.column_config.TextColumn("Estado en v3 1", width="medium"),
                "ID_Contrato": st.column_config.TextColumn("ID Contrato"),
                "Anio": st.column_config.NumberColumn("Año", format="%d"),
                "Valor_MM": st.column_config.NumberColumn("Valor ($ MM)", format="$ %,.2f"),
                "Motivo_Exclusion": st.column_config.TextColumn("Motivo / Alerta", width="medium"),
                "Objeto_Contractual": st.column_config.TextColumn("Objeto", width="large"),
                "Enlace": st.column_config.LinkColumn("SECOP", display_text="Verificar 🔗"),
            },
        )

# Footer institucional
st.markdown(
    "<hr style='margin:16px 0 8px 0;border-color:#D8E0EA;'/>"
    "<div style='font-size:0.78rem;color:#64748B;text-align:center;'>"
    "Agencia Nacional de Contratación Pública – Colombia Compra Eficiente (ANCP–CCE) · "
    "Fuente: <code>Consolidado_SECOP_TVEC_Rubros_2021_2026_v3 1.xlsx</code> (Corte 21/12/2026) · "
    "Unidad monetaria unificada: Miles de Millones COP ($ MM)"
    "</div>",
    unsafe_allow_html=True,
)
