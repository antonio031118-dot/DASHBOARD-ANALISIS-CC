import io
import math
from datetime import timedelta
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from st_aggrid import AgGrid, GridOptionsBuilder, ColumnsAutoSizeMode
from streamlit_echarts import st_echarts
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

APP_TITLE = "ANÁLISIS MODELO CAPACIDAD-CARGA"
DEFAULT_FILE = Path("data/modelo_capacidad_carga.xlsx")
INDRA_LOGO_URL = "https://www.indragroup.com/cms-content/2025/06/indra-group-logo.svg"
INDRA_BLUE = "#1D4ED8"
INDRA_DARK = "#0F172A"
BG = "#F3F5F8"
TEXT = "#2F3B4C"
MUTED = "#6B7280"

st.set_page_config(page_title=APP_TITLE, layout="wide")


def inject_custom_css():
    st.markdown(
        f"""
        <style>
            :root {{
                --indra-blue: {INDRA_BLUE};
                --indra-dark: {INDRA_DARK};
                --bg: {BG};
                --text: {TEXT};
                --muted: {MUTED};
            }}
            .stApp {{background: var(--bg);}}
            .block-container {{
                max-width: 1480px;
                padding-top: 1.1rem;
                padding-bottom: 2.5rem;
            }}
            h1,h2,h3,h4,h5 {{color: var(--indra-dark); letter-spacing: -0.02em;}}
            p, li, span, div {{color: var(--text);}}
            
            /* -------- SIDEBAR CORPORATIVO -------- */
            [data-testid="stSidebar"] {{
                background: #0F172A;
                border-right: 1px solid rgba(148, 163, 184, .10);
            }}
            [data-testid="stSidebar"] h1, 
            [data-testid="stSidebar"] h2, 
            [data-testid="stSidebar"] h3, 
            [data-testid="stSidebar"] p,
            [data-testid="stSidebar"] label p,
            [data-testid="stSidebar"] .stMarkdown p {{
                color: #F8FAFC !important;
            }}
            [data-testid="stFileUploadDropzone"] {{
                background-color: rgba(255, 255, 255, 0.05) !important;
                border: 1px dashed rgba(255, 255, 255, 0.3) !important;
                border-radius: 12px;
            }}
            [data-testid="stFileUploadDropzone"] div,
            [data-testid="stFileUploadDropzone"] span {{
                color: #F8FAFC !important;
            }}
            [data-testid="stFileUploadDropzone"] button {{
                background-color: rgba(255, 255, 255, 0.1) !important;
                color: #F8FAFC !important;
                border: 1px solid rgba(255, 255, 255, 0.2) !important;
            }}
            /* Mantenemos inputs legibles */
            [data-testid="stSidebar"] input,
            [data-testid="stSidebar"] .stMultiSelect div[data-baseweb="select"] * {{
                color: #0F172A !important;
            }}
            /* BOTON CERRAR SESION Y EXPORTACIONES ROJOS */
            [data-testid="stSidebar"] button[kind="primary"] {{
                background-color: #B91C1C !important;
                color: white !important;
                border: none !important;
            }}
            /* ------------------------------------ */

            .hero {{
                background: linear-gradient(135deg, #111827 0%, #1F2937 48%, #334155 100%);
                border-radius: 24px;
                padding: 28px 30px;
                box-shadow: 0 18px 48px rgba(15, 23, 42, 0.16);
                margin-bottom: 1rem;
            }}
            .hero-grid {{display:flex; justify-content:space-between; gap:18px; align-items:flex-start;}}
            .hero h1 {{color:white; margin:0 0 8px 0; font-size:2.35rem; line-height:1.04;}}
            .hero p {{color:rgba(255,255,255,.92); font-size:1rem; margin:0; line-height:1.6; max-width:880px;}}
            .hero-badges {{display:flex; gap:10px; flex-wrap:wrap; margin-top:14px;}}
            .hero-badge {{
                color:white; background:rgba(255,255,255,.12); border:1px solid rgba(255,255,255,.18);
                padding:8px 12px; border-radius:999px; font-size:.92rem;
            }}
            .hero-side {{text-align:right; min-width:220px;}}
            .hero-side img {{max-width:180px; height:auto; filter:brightness(0) invert(1);}}
            .hero-side small {{display:block; color:rgba(255,255,255,.82); margin-top:10px;}}
            .section-title {{font-size:1.1rem; font-weight:700; color:var(--indra-dark); margin-bottom:2px;}}
            .section-subtitle {{font-size:.93rem; color:var(--muted); margin-bottom:14px;}}
            
            .summary-card {{
                background:white; border:1px solid rgba(148,163,184,.18); border-radius:20px;
                padding:18px 18px 10px 18px; box-shadow:0 10px 30px rgba(15,23,42,.05); height:100%;
            }}
            .summary-card ul {{padding-left:1rem; margin-top:.4rem;}}
            .summary-card li {{margin-bottom:.65rem; line-height:1.5;}}
            .alert-card {{border-radius:18px; padding:14px 16px; margin-bottom:10px; border:1px solid transparent;}}
            .alert-card.red {{background:#FEF2F2; border-color:#FECACA;}}
            .alert-card.amber {{background:#FFFBEB; border-color:#FDE68A;}}
            .alert-card.blue {{background:#EFF6FF; border-color:#BFDBFE;}}
            .alert-title {{font-weight:700; margin-bottom:6px; color:var(--indra-dark);}}
            
            .kpi-card {{
                background: #FFFFFF;
                border: 1px solid rgba(148,163,184,.22);
                border-radius: 18px;
                padding: 18px 18px 16px 18px;
                box-shadow: 0 12px 30px rgba(15,23,42,.05);
                min-height: 138px;
            }}
            .kpi-title {{
                color: var(--muted);
                font-size: .92rem;
                font-weight: 700;
                margin-bottom: 12px;
                text-transform: uppercase;
                letter-spacing: .04em;
            }}
            .kpi-value {{
                color: var(--indra-dark);
                font-size: 2.45rem;
                line-height: 1.0;
                font-weight: 800;
                letter-spacing: -0.03em;
                margin-bottom: 10px;
                white-space: nowrap;
            }}
            .kpi-note {{
                color: var(--text);
                font-size: .92rem;
                line-height: 1.45;
            }}
            .support-card {{
                background: #FFFFFF;
                border: 1px solid rgba(148,163,184,.22);
                border-radius: 18px;
                padding: 18px 20px;
                box-shadow: 0 12px 30px rgba(15,23,42,.05);
                margin-bottom: 14px;
            }}
            .support-card h4 {{
                margin: 0 0 10px 0;
                font-size: 1.02rem;
                color: var(--indra-dark);
            }}
            .support-card p, .support-card li {{
                margin: 0;
                font-size: .98rem;
                line-height: 1.6;
                color: var(--text);
            }}
            div[data-testid="stTabs"] button[role="tab"] {{padding: .75rem 1rem; font-weight:600;}}
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_professional_table(df, height=400):
    gb = GridOptionsBuilder.from_dataframe(df)
    gb.configure_default_column(resizable=True, filter=True, sortable=True)
    
    for col in df.columns:
        if df[col].dtype in ['float64', 'float32', 'int64', 'int32']:
            if "%" in col or "OCUPACION %" in col:
                gb.configure_column(col, type=["numericColumn"], valueFormatter="x.toFixed(1) + '%'")
            else:
                gb.configure_column(col, type=["numericColumn"], valueFormatter="x.toFixed(1)")
                
    go = gb.build()
    
    AgGrid(
        df,
        gridOptions=go,
        height=height,
        columns_auto_size_mode=ColumnsAutoSizeMode.FIT_CONTENTS,
        theme='alpine',
        fit_columns_on_grid_load=True,
        allow_unsafe_jscode=True 
    )


def get_credentials():
    return {"admin": "admin123", "pmo": "pmo123", "direccion": "direccion123"}


def login():
    credentials = get_credentials()
    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False
        st.session_state.user = None

    if st.session_state.authenticated:
        st.sidebar.markdown(f"<div style='text-align: center; margin-bottom: 25px;'><img src='{INDRA_LOGO_URL}' width='150' style='filter: brightness(0) invert(1);'></div>", unsafe_allow_html=True)
        st.sidebar.success(f"Sesión activa: {st.session_state.user}")
        if st.sidebar.button("Cerrar sesión", use_container_width=True, type="primary"):
            st.session_state.authenticated = False
            st.session_state.user = None
            st.rerun()
        return True

    st.markdown("<br><br>", unsafe_allow_html=True)
    col1, col2, col3 = st.columns([1, 1.5, 1])
    with col2:
        st.markdown(
            f"""
            <div class="hero" style="text-align: center; padding: 35px 20px; border-bottom-left-radius: 0; border-bottom-right-radius: 0; margin-bottom: 0;">
                <img src='{INDRA_LOGO_URL}' width='180' style='filter: brightness(0) invert(1); margin-bottom: 15px;'>
                <h3 style='color: white; margin: 0; letter-spacing: 0.5px;'>Acceso Privado</h3>
            </div>
            """, 
            unsafe_allow_html=True
        )
        with st.container(border=True):
            st.markdown("<div style='padding: 15px 5px;'>", unsafe_allow_html=True)
            user = st.text_input("Usuario")
            password = st.text_input("Contraseña", type="password")
            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("Entrar al sistema", use_container_width=True, type="primary"):
                if user in credentials and credentials[user] == password:
                    st.session_state.authenticated = True
                    st.session_state.user = user
                    st.rerun()
                else:
                    st.error("Credenciales incorrectas. Verifique usuario y contraseña.")
            st.markdown("</div>", unsafe_allow_html=True)
    return False


def excel_date_to_datetime(series: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(series, errors="coerce")

    numeric = pd.to_numeric(series.astype(str).str.replace(",", ".", regex=False), errors="coerce")
    serial_mask = numeric.notna() & (numeric > 0) & (numeric < 100000)
    result = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")

    if serial_mask.any():
        result.loc[serial_mask] = pd.to_datetime(
            numeric.loc[serial_mask], unit="D", origin="1899-12-30", errors="coerce"
        )

    if (~serial_mask).any():
        result.loc[~serial_mask] = pd.to_datetime(series.loc[~serial_mask], errors="coerce", dayfirst=True)

    return result


@st.cache_data(show_spinner=False)
def load_excel(uploaded_file):
    source = uploaded_file if uploaded_file is not None else DEFAULT_FILE
    capacidad = pd.read_excel(source, sheet_name="CAPACIDAD")
    carga = pd.read_excel(source, sheet_name="CARGA")

    capacidad.columns = [str(c).strip() for c in capacidad.columns]
    carga.columns = [str(c).strip() for c in carga.columns]

    required_capacidad = ["PERFIL", "Nº TRABAJADORES", "CAPACIDAD DIARIA (h)", "CAPACIDAD SEMANAL (h)"]
    required_carga = ["PROYECTO", "PERFIL", "CARGA TOTAL (h)", "FECHA INICIO", "FECHA FIN"]

    missing_capacidad = [c for c in required_capacidad if c not in capacidad.columns]
    missing_carga = [c for c in required_carga if c not in carga.columns]
    if missing_capacidad or missing_carga:
        raise ValueError(f"Faltan columnas. CAPACIDAD: {missing_capacidad}. CARGA: {missing_carga}")

    capacidad = capacidad[required_capacidad].copy()
    carga = carga[required_carga].copy()

    for col in ["Nº TRABAJADORES", "CAPACIDAD DIARIA (h)", "CAPACIDAD SEMANAL (h)"]:
        capacidad[col] = pd.to_numeric(capacidad[col], errors="coerce")
    
    carga["CARGA TOTAL (h)"] = pd.to_numeric(carga["CARGA TOTAL (h)"], errors="coerce")
    carga["FECHA INICIO"] = excel_date_to_datetime(carga["FECHA INICIO"])
    carga["FECHA FIN"] = excel_date_to_datetime(carga["FECHA FIN"])
    carga["PROYECTO"] = carga["PROYECTO"].astype(str)

    capacidad = capacidad.dropna(subset=["PERFIL", "CAPACIDAD SEMANAL (h)"])
    carga = carga.dropna(subset=["PROYECTO", "PERFIL", "CARGA TOTAL (h)", "FECHA INICIO", "FECHA FIN"])
    return capacidad, carga


def calculate_weekly_occupation(capacidad: pd.DataFrame, carga: pd.DataFrame):
    rows = []
    cap_map = capacidad.set_index("PERFIL")["CAPACIDAD SEMANAL (h)"].to_dict()

    for _, row in carga.iterrows():
        inicio = row["FECHA INICIO"]
        fin = row["FECHA FIN"]
        if pd.isna(inicio) or pd.isna(fin) or fin <= inicio:
            continue

        duration_days = max((fin - inicio).days, 1)
        n_weeks = max(math.ceil(duration_days / 7), 1)
        weekly_hours = float(row["CARGA TOTAL (h)"]) / n_weeks
        perfil = row["PERFIL"]
        capacidad_semanal = cap_map.get(perfil, 0)

        for i in range(n_weeks):
            semana = inicio + timedelta(days=7 * i)
            ocupacion = weekly_hours / capacidad_semanal if capacidad_semanal else None
            rows.append(
                {
                    "PROYECTO": row["PROYECTO"],
                    "PERFIL": perfil,
                    "SEMANA": semana,
                    "CARGA SEMANAL (h)": weekly_hours,
                    "CAPACIDAD SEMANAL (h)": capacidad_semanal,
                    "OCUPACION": ocupacion,
                    "OCUPACION %": ocupacion * 100 if ocupacion is not None else None,
                }
            )

    detalle = pd.DataFrame(rows)
    if detalle.empty:
        return detalle, detalle

    agregado = (
        detalle.groupby(["PERFIL", "SEMANA"], as_index=False)
        .agg({"CARGA SEMANAL (h)": "sum", "CAPACIDAD SEMANAL (h)": "first"})
    )
    agregado["OCUPACION"] = agregado["CARGA SEMANAL (h)"] / agregado["CAPACIDAD SEMANAL (h)"]
    agregado["OCUPACION %"] = agregado["OCUPACION"] * 100
    return detalle, agregado


def format_week(value):
    ts = pd.to_datetime(value, errors="coerce")
    return "-" if pd.isna(ts) else ts.strftime("%d/%m/%Y")


def classify_occupation(value):
    if pd.isna(value): return "Sin datos"
    if value < 60: return "Baja ocupación"
    if value < 85: return "Equilibrado"
    if value <= 100: return "Alta ocupación"
    return "Sobrecarga"


def build_comments(agregado: pd.DataFrame, detalle: pd.DataFrame):
    comments = []
    if agregado.empty:
        return ["No hay datos suficientes para generar comentarios."]

    max_row = agregado.loc[agregado["OCUPACION %"].idxmax()]
    comments.append(
        f"El perfil más tensionado es <b>{max_row['PERFIL']}</b>, con un pico del <b>{max_row['OCUPACION %']:.1f}%</b> en la semana del {format_week(max_row['SEMANA'])}."
    )

    overloaded = agregado[agregado["OCUPACION %"] > 100]
    if not overloaded.empty:
        n_profiles = overloaded["PERFIL"].nunique()
        n_weeks = overloaded[["PERFIL", "SEMANA"]].drop_duplicates().shape[0]
        comments.append(
            f"Se detectan <b>{n_profiles} perfiles</b> con sobrecarga y <b>{n_weeks} combinaciones perfil-semana</b> por encima del 100%."
        )
    else:
        comments.append("No se observan perfiles por encima del 100% en el periodo analizado.")

    project_impact = (
        detalle.groupby("PROYECTO", as_index=False)["CARGA SEMANAL (h)"]
        .sum()
        .sort_values("CARGA SEMANAL (h)", ascending=False)
        .head(1)
    )
    if not project_impact.empty:
        p = project_impact.iloc[0]
        comments.append(
            f"El proyecto con mayor peso en el periodo es <b>{p['PROYECTO']}</b>, con <b>{p['CARGA SEMANAL (h)']:.0f} h</b> acumuladas en sus semanas activas."
        )

    low = agregado.groupby("PERFIL", as_index=False)["OCUPACION %"].mean()
    low = low[low["OCUPACION %"] < 60]
    if not low.empty:
        profiles = ", ".join(low["PERFIL"].head(3).tolist())
        comments.append(
            f"Existe capacidad adicional potencial en perfiles como <b>{profiles}</b>, con ocupación media inferior al 60%."
        )
    return comments


def smart_alerts(filtered_agg: pd.DataFrame, filtered_detail: pd.DataFrame):
    alerts = []
    overloaded = filtered_agg[filtered_agg["OCUPACION %"] > 100].copy()
    if not overloaded.empty:
        top = (
            overloaded.groupby("PERFIL", as_index=False)
            .agg(semanas=("SEMANA", "count"), pico=("OCUPACION %", "max"))
            .sort_values(["semanas", "pico"], ascending=False)
            .iloc[0]
        )
        alerts.append(("red", "Sobrecarga prioritaria", f"{top['PERFIL']} registra la mayor tensión: {int(top['semanas'])} semanas por encima del 100% y un pico del {top['pico']:.1f}%"))

    high = filtered_agg[(filtered_agg["OCUPACION %"] >= 85) & (filtered_agg["OCUPACION %"] <= 100)]
    if not high.empty:
        hz = (
            high.groupby("PERFIL", as_index=False)
            .agg(semanas=("SEMANA", "count"), media=("OCUPACION %", "mean"))
            .sort_values(["semanas", "media"], ascending=False)
            .iloc[0]
        )
        alerts.append(("amber", "Perfil en vigilancia", f"{hz['PERFIL']} se mantiene en zona alta durante {int(hz['semanas'])} semanas, con ocupación media del {hz['media']:.1f}%"))

    slack = (
        filtered_agg.groupby("PERFIL", as_index=False)["OCUPACION %"]
        .mean().query("`OCUPACION %` < 60").sort_values("OCUPACION %")
    )
    if not slack.empty:
        s = slack.iloc[0]
        alerts.append(("blue", "Capacidad disponible", f"{s['PERFIL']} presenta una ocupación media del {s['OCUPACION %']:.1f}% y podría absorber carga compatible"))

    if not filtered_detail.empty:
        p = (
            filtered_detail.groupby("PROYECTO", as_index=False)["CARGA SEMANAL (h)"]
            .sum().sort_values("CARGA SEMANAL (h)", ascending=False).iloc[0]
        )
        alerts.append(("blue", "Proyecto tractor", f"{p['PROYECTO']} es el proyecto con mayor carga acumulada del periodo ({p['CARGA SEMANAL (h)']:.0f} h)"))
    return alerts


def generate_pdf(metrics, comments, alerts, ranking_profiles, ranking_projects):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=1.5*cm, leftMargin=1.5*cm, topMargin=1.2*cm, bottomMargin=1.2*cm)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="BlueTitle", parent=styles["Title"], textColor=colors.HexColor(INDRA_BLUE), fontSize=22, leading=26, spaceAfter=8))
    styles.add(ParagraphStyle(name="Subtle", parent=styles["BodyText"], textColor=colors.HexColor(MUTED), leading=15))
    styles.add(ParagraphStyle(name="Head", parent=styles["Heading2"], textColor=colors.HexColor(INDRA_DARK), fontSize=13, spaceAfter=6, spaceBefore=10))

    story = [
        Paragraph("INDRA GROUP · Dashboard Capacidad-Carga", styles["BlueTitle"]),
        Paragraph("Informe ejecutivo generado automáticamente desde la aplicación.", styles["Subtle"]),
        Spacer(1, 10),
    ]

    metric_table = Table([
        ["Ocupación media", "Pico", "Semana crítica", "Alertas >100%", "Perfiles críticos", "Proyectos activos"],
        [metrics["ocupacion_media"], metrics["ocupacion_max"], metrics["semana_critica"], metrics["overload_count"], metrics["critical_profiles"], metrics["active_projects"]],
    ], colWidths=[2.8*cm, 2.3*cm, 3.1*cm, 2.7*cm, 3.1*cm, 3.1*cm])
    metric_table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#DBEAFE")),
        ("BACKGROUND", (0,1), (-1,1), colors.white),
        ("GRID", (0,0), (-1,-1), .4, colors.HexColor("#CBD5E1")),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("ALIGN", (0,0), (-1,-1), "CENTER"),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("TOPPADDING", (0,0), (-1,-1), 7),
        ("BOTTOMPADDING", (0,0), (-1,-1), 7),
    ]))
    story.append(metric_table)

    story.append(Paragraph("Resumen ejecutivo", styles["Head"]))
    for c in comments:
        story.append(Paragraph(f"• {c.replace('<b>', '').replace('</b>', '')}", styles["BodyText"]))

    story.append(Paragraph("Alertas inteligentes", styles["Head"]))
    for _, title, body in alerts:
        story.append(Paragraph(f"• <b>{title}:</b> {body}", styles["BodyText"]))

    if not ranking_profiles.empty:
        story.append(Paragraph("Ranking de perfiles críticos", styles["Head"]))
        prof_data = [["Perfil", "Pico %", "Semanas >100%"]] + [[r["PERFIL"], f"{r['pico']:.1f}%", int(r["semanas_sobrecarga"])] for _, r in ranking_profiles.head(8).iterrows()]
        t = Table(prof_data, colWidths=[9.5*cm, 3.2*cm, 4.2*cm])
        t.setStyle(TableStyle([("BACKGROUND", (0,0), (-1,0), colors.HexColor("#E2E8F0")), ("GRID", (0,0), (-1,-1), .4, colors.HexColor("#CBD5E1")), ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"), ("ALIGN", (1,1), (-1,-1), "CENTER")]))
        story.append(t)

    if not ranking_projects.empty:
        story.append(Paragraph("Ranking de proyectos que más tensan la capacidad", styles["Head"]))
        proj_data = [["Proyecto", "Carga acumulada (h)"]] + [[str(r["PROYECTO"]), f"{r['CARGA SEMANAL (h)']:.1f}"] for _, r in ranking_projects.head(8).iterrows()]
        t = Table(proj_data, colWidths=[11.0*cm, 5.3*cm])
        t.setStyle(TableStyle([("BACKGROUND", (0,0), (-1,0), colors.HexColor("#E2E8F0")), ("GRID", (0,0), (-1,-1), .4, colors.HexColor("#CBD5E1")), ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"), ("ALIGN", (1,1), (-1,-1), "CENTER")]))
        story.append(t)

    doc.build(story)
    pdf = buffer.getvalue()
    buffer.close()
    return pdf


# =========================================================
# EXPORTACIÓN A POWERPOINT (añadido)
# =========================================================
# ---- Paleta de marca (coherente con la app) ----
PX_NAVY   = RGBColor(0x0F, 0x17, 0x2A)   # INDRA_DARK
PX_BLUE   = RGBColor(0x1D, 0x4E, 0xD8)   # INDRA_BLUE
PX_TINT   = RGBColor(0xDB, 0xEA, 0xFE)   # azul muy claro para tarjetas
PX_LIGHT  = RGBColor(0xF3, 0xF5, 0xF8)   # fondo claro
PX_TEXT   = RGBColor(0x2F, 0x3B, 0x4C)
PX_MUTED  = RGBColor(0x6B, 0x72, 0x80)
PX_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
PX_RED    = RGBColor(0xDC, 0x26, 0x26)
PX_AMBER  = RGBColor(0xD9, 0x77, 0x06)
PX_GREEN  = RGBColor(0x16, 0xA3, 0x4A)

PX_FONT = "Calibri"
PX_SLIDE_W = Inches(13.333)
PX_SLIDE_H = Inches(7.5)


# ---------------------------------------------------------
# Utilidades de bajo nivel (cajas de texto, formas, etc.)
# ---------------------------------------------------------
def _strip_html(text: str) -> str:
    """Quita etiquetas <b>...</b> que vienen de los comentarios de la app."""
    return re.sub(r"<[^>]+>", "", str(text))


def _bg(slide, color):
    """Pinta el fondo de una diapositiva de un color sólido."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _textbox(slide, left, top, width, height, text, size, color,
             bold=False, align=PP_ALIGN.LEFT, font=PX_FONT, anchor=MSO_ANCHOR.TOP,
             line_spacing=1.0):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = font
    run.font.color.rgb = color
    return box


def _rounded(slide, left, top, width, height, fill_color, line_color=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(1)
    shape.shadow.inherit = False
    return shape


def _circle(slide, left, top, diameter, fill_color):
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, diameter, diameter)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def _slide_title(slide, title, subtitle=None):
    """Título de diapositiva de contenido (sobre fondo claro)."""
    _textbox(slide, Inches(0.6), Inches(0.45), Inches(12.1), Inches(0.7),
             title, 30, PX_NAVY, bold=True)
    if subtitle:
        _textbox(slide, Inches(0.6), Inches(1.12), Inches(12.1), Inches(0.5),
                 subtitle, 14, PX_MUTED)


# ---------------------------------------------------------
# Diapositivas
# ---------------------------------------------------------
def _add_cover(prs, period_txt, status_global):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # layout en blanco
    _bg(slide, PX_NAVY)

    # Marca / motivo: círculo azul como sello
    _circle(slide, Inches(0.7), Inches(0.7), Inches(0.55), PX_BLUE)
    _textbox(slide, Inches(1.4), Inches(0.72), Inches(6), Inches(0.5),
             "INDRA GROUP", 16, PX_WHITE, bold=True)

    _textbox(slide, Inches(0.7), Inches(2.7), Inches(11.9), Inches(1.4),
             "Dashboard Capacidad-Carga", 48, PX_WHITE, bold=True)
    _textbox(slide, Inches(0.72), Inches(4.0), Inches(11.0), Inches(0.6),
             "Informe ejecutivo de ocupación de recursos", 20, PX_TINT)

    _textbox(slide, Inches(0.72), Inches(6.4), Inches(8), Inches(0.5),
             f"Horizonte analizado: {period_txt}", 13, PX_MUTED)
    _textbox(slide, Inches(0.72), Inches(6.8), Inches(8), Inches(0.5),
             f"Estado global de la empresa: {status_global}", 13, PX_MUTED)
    return slide


def _add_kpis(prs, metrics, status_global):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(slide, PX_WHITE)
    _slide_title(slide, "Indicadores clave del periodo",
                 "Lectura inmediata del estado de la capacidad frente a la carga comprometida.")

    cards = [
        ("Ocupación media", metrics["ocupacion_media"], "Nivel medio del periodo"),
        ("Pico de ocupación", metrics["ocupacion_max"], "Máxima tensión detectada"),
        ("Semana crítica", metrics["semana_critica"], "Semana de mayor ocupación"),
        ("Alertas >100%", metrics["overload_count"], "Combinaciones perfil-semana"),
        ("Perfiles críticos", metrics["critical_profiles"], "En sobrecarga al menos 1 vez"),
        ("Proyectos activos", metrics["active_projects"], "Presentes en el periodo"),
    ]

    # Rejilla 3 columnas x 2 filas
    cols, gap = 3, Inches(0.35)
    margin_x = Inches(0.6)
    card_w = (PX_SLIDE_W - 2 * margin_x - (cols - 1) * gap) / cols
    card_h = Inches(1.85)
    top0 = Inches(1.9)

    for i, (label, value, note) in enumerate(cards):
        r, c = divmod(i, cols)
        left = margin_x + c * (card_w + gap)
        top = top0 + r * (card_h + gap)
        _rounded(slide, left, top, card_w, card_h, PX_LIGHT)
        # número grande
        _textbox(slide, left + Inches(0.3), top + Inches(0.22),
                 card_w - Inches(0.6), Inches(0.85),
                 str(value), 40, PX_BLUE, bold=True)
        # etiqueta
        _textbox(slide, left + Inches(0.3), top + Inches(1.05),
                 card_w - Inches(0.6), Inches(0.4),
                 label, 15, PX_NAVY, bold=True)
        # nota
        _textbox(slide, left + Inches(0.3), top + Inches(1.42),
                 card_w - Inches(0.6), Inches(0.35),
                 note, 11, PX_MUTED)
    return slide


def _add_comments(prs, comments):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(slide, PX_WHITE)
    _slide_title(slide, "Lectura ejecutiva",
                 "Conclusiones automáticas extraídas del análisis de los datos.")

    top = Inches(2.0)
    for i, c in enumerate(comments[:6], start=1):
        # círculo numerado (motivo visual recurrente)
        _circle(slide, Inches(0.7), top, Inches(0.45), PX_BLUE)
        _textbox(slide, Inches(0.7), top + Inches(0.02), Inches(0.45), Inches(0.45),
                 str(i), 16, PX_WHITE, bold=True, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        _textbox(slide, Inches(1.35), top - Inches(0.05), Inches(11.2), Inches(0.8),
                 _strip_html(c), 15, PX_TEXT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.05)
        top += Inches(0.82)
    return slide


def _add_line_chart(prs, weekly_global):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(slide, PX_WHITE)
    _slide_title(slide, "Evolución semanal de la ocupación global",
                 "Permite ver en qué semanas la empresa entra en zona de tensión (>100%).")

    wg = weekly_global.sort_values("SEMANA").copy()
    cats = [pd.to_datetime(s).strftime("%d/%m") for s in wg["SEMANA"]]
    vals = [round(float(v), 1) for v in wg["OCUPACION %"]]

    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series("Ocupación %", vals)

    x, y = Inches(0.6), Inches(1.9)
    cx, cy = Inches(12.1), Inches(5.0)
    gframe = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, x, y, cx, cy, cd)
    chart = gframe.chart
    chart.has_legend = False
    plot = chart.plots[0]
    series = plot.series[0]
    series.format.line.color.rgb = PX_BLUE
    series.format.line.width = Pt(2.5)
    chart.font.size = Pt(10)
    chart.font.name = PX_FONT
    return slide


def _add_capacity_vs_load(prs, weekly_global):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(slide, PX_WHITE)
    _slide_title(slide, "Carga frente a capacidad por semana",
                 "Compara las horas comprometidas con las horas disponibles totales.")

    wg = weekly_global.sort_values("SEMANA").copy()
    cats = [pd.to_datetime(s).strftime("%d/%m") for s in wg["SEMANA"]]

    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series("Carga (h)", [round(float(v), 0) for v in wg["CARGA SEMANAL (h)"]])
    cd.add_series("Capacidad (h)", [round(float(v), 0) for v in wg["CAPACIDAD SEMANAL (h)"]])

    gframe = slide.shapes.add_chart(
        XL_CHART_TYPE.LINE, Inches(0.6), Inches(1.9), Inches(12.1), Inches(5.0), cd)
    chart = gframe.chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.TOP
    chart.legend.include_in_layout = False
    chart.plots[0].series[0].format.line.color.rgb = PX_BLUE
    chart.plots[0].series[0].format.line.width = Pt(2.5)
    chart.plots[0].series[1].format.line.color.rgb = PX_MUTED
    chart.plots[0].series[1].format.line.width = Pt(2.5)
    chart.font.size = Pt(10)
    chart.font.name = PX_FONT
    return slide


def _add_profile_bar(prs, profile_avg):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(slide, PX_WHITE)
    _slide_title(slide, "Ocupación media por perfil",
                 "Identifica qué perfiles están más cerca del límite y cuáles tienen margen.")

    pa = profile_avg.sort_values("OCUPACION %", ascending=True).copy()
    # nombres largos -> recortar para que quepan en el eje
    cats = [(_strip_html(p)[:26] + "…") if len(str(p)) > 27 else str(p)
            for p in pa["PERFIL"]]
    vals = [round(float(v), 1) for v in pa["OCUPACION %"]]

    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series("Ocupación media %", vals)

    gframe = slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.6), Inches(1.85), Inches(12.1), Inches(5.1), cd)
    chart = gframe.chart
    chart.has_legend = False
    chart.plots[0].series[0].format.fill.solid()
    chart.plots[0].series[0].format.fill.fore_color.rgb = PX_BLUE
    chart.font.size = Pt(10)
    chart.font.name = PX_FONT
    return slide


def _add_alerts(prs, alerts):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(slide, PX_WHITE)
    _slide_title(slide, "Alertas inteligentes",
                 "Señales prioritarias que requieren atención de planificación.")

    color_map = {"red": PX_RED, "amber": PX_AMBER, "blue": PX_BLUE, "green": PX_GREEN}
    top = Inches(1.95)
    card_h = Inches(1.05)
    for color_key, title, body in alerts[:4]:
        sev = color_map.get(color_key, PX_BLUE)
        _rounded(slide, Inches(0.6), top, Inches(12.1), card_h, PX_LIGHT)
        # marcador de color: círculo (no barra lateral, para no parecer plantilla)
        _circle(slide, Inches(0.85), top + Inches(0.34), Inches(0.36), sev)
        _textbox(slide, Inches(1.45), top + Inches(0.16), Inches(11.0), Inches(0.4),
                 _strip_html(title), 15, sev, bold=True)
        _textbox(slide, Inches(1.45), top + Inches(0.56), Inches(11.0), Inches(0.45),
                 _strip_html(body), 12, PX_TEXT, line_spacing=1.0)
        top += card_h + Inches(0.2)
    return slide


def _add_table_slide(prs, title, subtitle, headers, rows, col_widths):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(slide, PX_WHITE)
    _slide_title(slide, title, subtitle)

    n_rows = len(rows) + 1
    n_cols = len(headers)
    left, top = Inches(0.6), Inches(1.95)
    width = Inches(12.1)
    height = Inches(0.45) * n_rows
    gtable = slide.shapes.add_table(n_rows, n_cols, left, top, width, height).table

    for j, w in enumerate(col_widths):
        gtable.columns[j].width = w

    # cabecera
    for j, h in enumerate(headers):
        cell = gtable.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = PX_NAVY
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = h
        run.font.size = Pt(12)
        run.font.bold = True
        run.font.name = PX_FONT
        run.font.color.rgb = PX_WHITE

    # filas (cebra)
    for i, row in enumerate(rows, start=1):
        for j, val in enumerate(row):
            cell = gtable.cell(i, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = PX_LIGHT if i % 2 else PX_WHITE
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
            run = p.add_run()
            run.text = str(val)
            run.font.size = Pt(11)
            run.font.name = PX_FONT
            run.font.color.rgb = PX_TEXT
    return slide


def _add_closing(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(slide, PX_NAVY)
    _circle(slide, Inches(0.7), Inches(0.7), Inches(0.55), PX_BLUE)
    _textbox(slide, Inches(1.4), Inches(0.72), Inches(6), Inches(0.5),
             "INDRA GROUP", 16, PX_WHITE, bold=True)
    _textbox(slide, Inches(0.7), Inches(3.0), Inches(11.9), Inches(1.0),
             "Recomendaciones de planificación", 36, PX_WHITE, bold=True)
    body = ("Reequilibrar la carga de los perfiles en sobrecarga hacia perfiles "
            "compatibles con margen disponible, vigilar las semanas críticas y "
            "valorar refuerzos puntuales en los picos detectados.")
    _textbox(slide, Inches(0.72), Inches(4.1), Inches(11.0), Inches(1.5),
             body, 17, PX_TINT, line_spacing=1.15)
    _textbox(slide, Inches(0.72), Inches(6.7), Inches(11), Inches(0.5),
             "Informe generado automáticamente desde el Dashboard Capacidad-Carga.",
             12, PX_MUTED)
    return slide


# ---------------------------------------------------------
# FUNCIÓN PRINCIPAL (la que llamarás desde app.py)
# ---------------------------------------------------------
def generate_pptx(metrics, comments, alerts, ranking_profiles, ranking_projects,
                  weekly_global, profile_avg, status_global, period_txt):
    prs = Presentation()
    prs.slide_width = PX_SLIDE_W
    prs.slide_height = PX_SLIDE_H

    _add_cover(prs, period_txt, status_global)
    _add_kpis(prs, metrics, status_global)
    _add_comments(prs, comments)
    _add_line_chart(prs, weekly_global)
    _add_capacity_vs_load(prs, weekly_global)
    _add_profile_bar(prs, profile_avg)
    _add_alerts(prs, alerts)

    if not ranking_profiles.empty:
        rows = [[_strip_html(r["PERFIL"]), f"{r['pico']:.1f}%",
                 f"{r['media']:.1f}%", int(r["semanas_sobrecarga"])]
                for _, r in ranking_profiles.head(8).iterrows()]
        _add_table_slide(
            prs, "Ranking de perfiles críticos",
            "Perfiles ordenados por tensión: semanas en sobrecarga y pico máximo.",
            ["Perfil", "Pico %", "Media %", "Semanas >100%"], rows,
            [Inches(7.3), Inches(1.6), Inches(1.6), Inches(1.6)])

    if not ranking_projects.empty:
        rows = [[_strip_html(r["PROYECTO"]), f"{r['CARGA SEMANAL (h)']:.0f} h"]
                for _, r in ranking_projects.head(8).iterrows()]
        _add_table_slide(
            prs, "Ranking de proyectos por consumo de horas",
            "Proyectos que más tensan la capacidad en el periodo analizado.",
            ["Proyecto", "Carga acumulada"], rows,
            [Inches(9.6), Inches(2.5)])

    _add_closing(prs)

    buffer = io.BytesIO()
    prs.save(buffer)
    data = buffer.getvalue()
    buffer.close()
    return data


def render_header(status_global, filtered_detail, weekly_global):
    start = format_week(filtered_detail["SEMANA"].min()) if not filtered_detail.empty else "-"
    end = format_week(filtered_detail["SEMANA"].max()) if not filtered_detail.empty else "-"
    n_profiles = filtered_detail["PERFIL"].nunique() if not filtered_detail.empty else 0
    n_weeks = weekly_global["SEMANA"].nunique() if not weekly_global.empty else 0
    st.markdown(
        f"""
        <div class="hero">
          <div class="hero-grid">
            <div>
              <h1>Dashboard Capacidad-Carga</h1>
              <p>Cuadro de mando para visualizar de forma inmediata la ocupación de la empresa, detectar cuellos de botella y anticipar decisiones de planificación. Diseñado para una lectura clara y rápida por parte de Dirección y PMO.</p>
              <div class="hero-badges">
                <span class="hero-badge">Estado global: <b>{status_global}</b></span>
                <span class="hero-badge">Horizonte: <b>{start} - {end}</b></span>
                <span class="hero-badge">Perfiles: <b>{n_profiles}</b></span>
                <span class="hero-badge">Semanas activas: <b>{n_weeks}</b></span>
              </div>
            </div>
            <div class="hero-side">
                <img src="{INDRA_LOGO_URL}" alt="Indra Group logo" onerror="this.style.display='none'" />
                <small>INDRA GROUP · Tech for the future</small>
            </div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------
# FUNCIONES DE GRÁFICOS PRINCIPALES (ECHARTS / PLOTLY)
# ---------------------------------------------------------

def render_global_line(weekly_global):
    x_data = weekly_global["SEMANA"].dt.strftime("%d/%m/%Y").tolist()
    y_data = weekly_global["OCUPACION %"].round(1).tolist()
    
    options = {
        "tooltip": {
            "trigger": "axis",
            "formatter": "<b>{b}</b><br/>Ocupación global: <b>{c}%</b>",
            "backgroundColor": "rgba(255, 255, 255, 0.95)",
            "borderColor": "#E2E8F0",
            "textStyle": {"color": "#1E293B"}
        },
        "grid": {"left": "3%", "right": "5%", "bottom": "5%", "top": "12%", "containLabel": True},
        "xAxis": {
            "type": "category", 
            "boundaryGap": False, 
            "data": x_data,
            "axisLine": {"lineStyle": {"color": "#94A3B8"}},
            "axisLabel": {"color": "#475569"}
        },
        "yAxis": {
            "type": "value", 
            "axisLabel": {"formatter": "{value} %", "color": "#475569"},
            "splitLine": {"lineStyle": {"color": "#F1F5F9"}}
        },
        "series": [
            {
                "name": "Ocupación global",
                "type": "line",
                "smooth": True,
                "data": y_data,
                "symbolSize": 8,
                "itemStyle": {"color": INDRA_BLUE},
                "areaStyle": {
                    "color": {
                        "type": "linear", "x": 0, "y": 0, "x2": 0, "y2": 1,
                        "colorStops": [
                            {"offset": 0, "color": "rgba(29, 78, 216, 0.35)"},
                            {"offset": 1, "color": "rgba(29, 78, 216, 0.02)"}
                        ]
                    }
                },
                "markLine": {
                    "symbol": ["none", "none"],
                    "label": {"position": "insideStartTop"},
                    "data": [
                        {"yAxis": 85, "name": "85%", "lineStyle": {"color": "#B45309", "type": "dashed", "width": 2}},
                        {"yAxis": 100, "name": "100%", "lineStyle": {"color": "#B91C1C", "type": "dashed", "width": 2}}
                    ]
                }
            }
        ]
    }
    st_echarts(options=options, height="420px", key="global_line")


def render_profile_bar(profile_avg):
    df = profile_avg.sort_values("OCUPACION %", ascending=True)
    y_data = df["PERFIL"].astype(str).tolist()
    x_data = df["OCUPACION %"].round(1).tolist()

    colors = []
    for val in x_data:
        if pd.isna(val): colors.append("#CBD5E1")
        elif val < 60: colors.append("#CBD5E1")    
        elif val < 85: colors.append("#94A3B8")    
        elif val <= 100: colors.append("#64748B")  
        else: colors.append("#475569")             

    series_data = [{"value": val, "itemStyle": {"color": col, "borderRadius": [0, 4, 4, 0]}} for val, col in zip(x_data, colors)]

    options = {
        "tooltip": {
            "trigger": "axis", 
            "axisPointer": {"type": "shadow"},
            "formatter": "<b>{b}</b><br/>Ocupación media: <b>{c}%</b>",
            "backgroundColor": "rgba(255, 255, 255, 0.95)",
            "textStyle": {"color": "#1E293B"}
        },
        "grid": {"left": "1%", "right": "8%", "bottom": "2%", "top": "2%", "containLabel": True},
        "xAxis": {
            "type": "value", 
            "axisLabel": {"formatter": "{value} %", "color": "#475569"},
            "splitLine": {"lineStyle": {"color": "#F1F5F9"}}
        },
        "yAxis": {
            "type": "category", 
            "data": y_data,
            "axisLine": {"lineStyle": {"color": "#94A3B8"}},
            "axisLabel": {"color": "#1E293B", "fontWeight": "bold"}
        },
        "series": [
            {
                "name": "Ocupación media",
                "type": "bar",
                "data": series_data,
                "label": {"show": True, "position": "right", "formatter": "{c}%", "color": "#1E293B"},
                "barMaxWidth": 40
            }
        ]
    }
    st_echarts(options=options, height=f"{max(400, 45 * len(y_data))}px", key="profile_bar")


def render_capacity_vs_load(weekly_global):
    x_data = weekly_global["SEMANA"].dt.strftime("%d/%m/%Y").tolist()
    cap_data = weekly_global["CAPACIDAD SEMANAL (h)"].round(1).tolist()
    load_data = weekly_global["CARGA SEMANAL (h)"].round(1).tolist()

    options = {
        "tooltip": {
            "trigger": "axis", 
            "axisPointer": {"type": "shadow"},
            "formatter": "<b>{b}</b><br/>{a0}: <b>{c0} h</b><br/>{a1}: <b>{c1} h</b>",
            "backgroundColor": "rgba(255, 255, 255, 0.95)",
            "textStyle": {"color": "#1E293B"}
        },
        "legend": {"data": ["Capacidad semanal", "Carga semanal"], "bottom": 0, "icon": "roundRect"},
        "grid": {"left": "3%", "right": "4%", "bottom": "12%", "top": "8%", "containLabel": True},
        "xAxis": {
            "type": "category", 
            "data": x_data,
            "axisLine": {"lineStyle": {"color": "#94A3B8"}},
            "axisLabel": {"color": "#475569"}
        },
        "yAxis": {
            "type": "value",
            "name": "Horas",
            "axisLabel": {"color": "#475569"},
            "splitLine": {"lineStyle": {"color": "#F1F5F9"}}
        },
        "series": [
            {
                "name": "Capacidad semanal", 
                "type": "bar", 
                "data": cap_data,
                "itemStyle": {"color": "#E2E8F0", "borderRadius": [4, 4, 0, 0]},
                "barGap": "-100%",
                "barMaxWidth": 60
            },
            {
                "name": "Carga semanal", 
                "type": "bar", 
                "data": load_data,
                "itemStyle": {"color": INDRA_BLUE, "borderRadius": [4, 4, 0, 0]},
                "barMaxWidth": 60
            }
        ]
    }
    st_echarts(options=options, height="420px", key="cap_vs_load")


def render_heatmap_plotly(filtered_agg):
    heatmap_src = filtered_agg.copy()
    heatmap_src["SEMANA_TXT"] = heatmap_src["SEMANA"].dt.strftime("%d/%m/%Y")
    
    heatmap_data = heatmap_src.pivot_table(
        index="PERFIL", columns="SEMANA_TXT", values="OCUPACION %", aggfunc="mean"
    )
    
    y_cats = sorted(heatmap_data.index.tolist(), reverse=True)
    x_cats_raw = sorted(heatmap_src["SEMANA"].unique().tolist())
    x_cats_str = [pd.to_datetime(d).strftime("%d/%m/%Y") for d in x_cats_raw]
    
    heatmap_data = heatmap_data.reindex(index=y_cats, columns=x_cats_str)
    
    fig = go.Figure(data=go.Heatmap(
        z=heatmap_data.values, x=x_cats_str, y=y_cats,
        colorscale=[[0.0, "#F8FAFC"], [0.45, "#BAE6FD"], [0.70, "#38BDF8"], [0.85, "#0284C7"], [1.0, "#1E3A8A"], [1.0, "#991B1B"]],
        hovertemplate="<b>Perfil:</b> %{y}<br><b>Fecha:</b> %{x}<br><b>Ocupación:</b> %{z:.1f}%<extra></extra>",
        zmin=0, zmax=max(110, float(filtered_agg["OCUPACION %"].max()) if not filtered_agg.empty else 110),
        xgap=3, ygap=3, showscale=True,
        colorbar=dict(title="%", thickness=15, len=0.8, yanchor="bottom", y=0)
    ))
    
    fig.update_layout(
        template="plotly_white", paper_bgcolor="white", plot_bgcolor="white",
        height=max(400, 45 * len(y_cats) + 120), margin=dict(l=10, r=10, t=10, b=10),
        xaxis=dict(tickangle=-45, tickfont=dict(color="#475569")),
        yaxis=dict(tickfont=dict(color="#1E293B", weight="bold")),
        hoverlabel=dict(bgcolor="rgba(15, 23, 42, 0.95)", font_color="white")
    )
    st.plotly_chart(fig, use_container_width=True, config={'displayModeBar': False})


# ---------------------------------------------------------
# FUNCIONES DE GRÁFICOS DE PESTAÑAS (PLOTLY DISFRAZADO DE ECHARTS)
# ---------------------------------------------------------

def render_rank_profiles_plotly(ranking_profiles):
    df = ranking_profiles.head(10).sort_values("pico", ascending=True)
    
    # Asignar los mismos colores de la lógica ECharts
    colors = ["#B91C1C" if val > 100 else "#64748B" if val > 85 else "#94A3B8" for val in df["pico"]]
    
    fig = go.Figure(go.Bar(
        x=df["pico"], y=df["PERFIL"].astype(str), orientation='h',
        marker_color=colors, text=[f"{val:.1f}%" for val in df["pico"]], textposition="outside",
        hovertemplate="<b>%{y}</b><br>Pico máximo: <b>%{x:.1f}%</b><extra></extra>"
    ))
    fig.update_layout(
        template="plotly_white", height=450, margin=dict(l=10, r=60, t=20, b=20),
        xaxis=dict(showgrid=True, gridcolor="#F1F5F9", ticksuffix=" %", tickfont=dict(color="#475569")),
        yaxis=dict(showgrid=False, tickfont=dict(color="#1E293B", weight="bold")),
        paper_bgcolor="white", plot_bgcolor="white",
        hoverlabel=dict(bgcolor="rgba(255, 255, 255, 0.95)", font_color="#1E293B", bordercolor="#E2E8F0")
    )
    st.plotly_chart(fig, use_container_width=True, config={'displayModeBar': False})


def render_rank_projects_plotly(ranking_projects):
    df = ranking_projects.head(10).sort_values("CARGA SEMANAL (h)", ascending=True)
    max_val = df["CARGA SEMANAL (h)"].max() if not df.empty else 1
    
    # Asignar los mismos colores de la lógica ECharts
    colors = ["#1D4ED8" if val >= max_val * 0.8 else "#3B82F6" if val >= max_val * 0.5 else "#94A3B8" for val in df["CARGA SEMANAL (h)"]]
    
    fig = go.Figure(go.Bar(
        x=df["CARGA SEMANAL (h)"], y=df["PROYECTO"].astype(str), orientation='h',
        marker_color=colors, text=[f"{val:.0f} h" for val in df["CARGA SEMANAL (h)"]], textposition="outside",
        hovertemplate="<b>%{y}</b><br>Carga acumulada: <b>%{x:.0f} h</b><extra></extra>"
    ))
    fig.update_layout(
        template="plotly_white", height=450, margin=dict(l=10, r=60, t=20, b=20),
        xaxis=dict(showgrid=True, gridcolor="#F1F5F9", ticksuffix=" h", tickfont=dict(color="#475569")),
        yaxis=dict(showgrid=False, tickfont=dict(color="#1E293B", weight="bold"), type='category'),
        paper_bgcolor="white", plot_bgcolor="white",
        hoverlabel=dict(bgcolor="rgba(255, 255, 255, 0.95)", font_color="#1E293B", bordercolor="#E2E8F0")
    )
    st.plotly_chart(fig, use_container_width=True, config={'displayModeBar': False})


def render_simulation_comparison_plotly(compare):
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=compare["SEMANA"], y=compare["Actual"], mode="lines+markers",
        name="Situación actual", line=dict(color="#1D4ED8", width=3, shape="spline"), marker=dict(size=8),
        hovertemplate="<b>%{x|%d/%m/%Y}</b><br>Situación actual: <b>%{y:.1f}%</b><extra></extra>"
    ))
    fig.add_trace(go.Scatter(
        x=compare["SEMANA"], y=compare["Escenario"], mode="lines+markers",
        name="Con proyecto simulado", line=dict(color="#B91C1C", width=3, shape="spline"), marker=dict(size=8),
        hovertemplate="<b>%{x|%d/%m/%Y}</b><br>Con proyecto simulado: <b>%{y:.1f}%</b><extra></extra>"
    ))
    fig.add_hline(y=100, line_dash="solid", line_color="#B91C1C", line_width=2, annotation_text="Límite 100%", annotation_position="top left", annotation_font_color="#B91C1C")
    fig.update_layout(
        template="plotly_white", height=450, margin=dict(l=20, r=20, t=30, b=20),
        xaxis=dict(showgrid=False, tickfont=dict(color="#475569")),
        yaxis=dict(showgrid=True, gridcolor="#F1F5F9", ticksuffix=" %", tickfont=dict(color="#475569")),
        legend=dict(orientation="h", yanchor="bottom", y=-0.2, xanchor="center", x=0.5),
        paper_bgcolor="white", plot_bgcolor="white",
        hoverlabel=dict(bgcolor="rgba(255, 255, 255, 0.95)", font_color="#1E293B", bordercolor="#E2E8F0")
    )
    st.plotly_chart(fig, use_container_width=True, config={'displayModeBar': False})


def render_alert_boxes(alerts):
    for severity, title, body in alerts:
        st.markdown(
            f'<div class="alert-card {severity}"><div class="alert-title">{title}</div><div>{body}</div></div>',
            unsafe_allow_html=True,
        )


def calendar_week_start(value):
    ts = pd.to_datetime(value)
    return ts.to_period("W-SUN").start_time


def build_calendar_weekly_global(detail_df, capacidad_df, start_date, end_date, profiles):
    start_week = calendar_week_start(start_date)
    end_week = calendar_week_start(end_date)
    weeks = pd.date_range(start_week, end_week, freq="W-MON")

    profile_list = sorted(set([p for p in profiles if pd.notna(p)]))
    if not profile_list:
        profile_list = sorted(capacidad_df["PERFIL"].dropna().unique().tolist())

    total_capacity = capacidad_df[
        capacidad_df["PERFIL"].isin(profile_list)
    ]["CAPACIDAD SEMANAL (h)"].sum()

    base = pd.DataFrame({"SEMANA": weeks})
    if detail_df.empty:
        base["CARGA SEMANAL (h)"] = 0.0
    else:
        d = detail_df.copy()
        d["SEMANA"] = pd.to_datetime(d["SEMANA"])
        d = d[(d["SEMANA"] >= start_week) & (d["SEMANA"] <= end_week)]
        d = d[d["PERFIL"].isin(profile_list)]
        d["SEMANA_CAL"] = d["SEMANA"].apply(calendar_week_start)
        load = d.groupby("SEMANA_CAL", as_index=False)["CARGA SEMANAL (h)"].sum()
        base = base.merge(load.rename(columns={"SEMANA_CAL": "SEMANA"}), on="SEMANA", how="left")
        base["CARGA SEMANAL (h)"] = base["CARGA SEMANAL (h)"].fillna(0.0)

    base["CAPACIDAD SEMANAL (h)"] = float(total_capacity) if total_capacity else 0.0
    base["OCUPACION %"] = (
        base["CARGA SEMANAL (h)"] / base["CAPACIDAD SEMANAL (h)"] * 100
        if total_capacity else 0.0
    )
    return base


def build_calendar_profile_agg(detail_df, capacidad_df, start_date, end_date, profiles):
    if detail_df.empty:
        return pd.DataFrame(columns=["PERFIL", "SEMANA", "CARGA SEMANAL (h)", "CAPACIDAD SEMANAL (h)", "OCUPACION %"])

    profile_list = sorted(set([p for p in profiles if pd.notna(p)]))
    if not profile_list:
        profile_list = sorted(capacidad_df["PERFIL"].dropna().unique().tolist())

    cap_map = capacidad_df.set_index("PERFIL")["CAPACIDAD SEMANAL (h)"].to_dict()
    start_week = calendar_week_start(start_date)
    end_week = calendar_week_start(end_date)

    d = detail_df.copy()
    d["SEMANA"] = pd.to_datetime(d["SEMANA"])
    d = d[(d["SEMANA"] >= start_week) & (d["SEMANA"] <= end_week)]
    d = d[d["PERFIL"].isin(profile_list)]
    d["SEMANA"] = d["SEMANA"].apply(calendar_week_start)

    agg = (
        d.groupby(["PERFIL", "SEMANA"], as_index=False)["CARGA SEMANAL (h)"]
        .sum()
    )
    agg["CAPACIDAD SEMANAL (h)"] = agg["PERFIL"].map(cap_map).fillna(0.0)
    agg["OCUPACION %"] = agg["CARGA SEMANAL (h)"] / agg["CAPACIDAD SEMANAL (h)"] * 100
    return agg.replace([float("inf"), -float("inf")], 0)


def simulate_new_project(capacidad_df, project_name, profile, total_hours, start_date, end_date):
    sim_carga = pd.DataFrame([
        {
            "PROYECTO": project_name,
            "PERFIL": profile,
            "CARGA TOTAL (h)": float(total_hours),
            "FECHA INICIO": pd.to_datetime(start_date),
            "FECHA FIN": pd.to_datetime(end_date),
        }
    ])
    return calculate_weekly_occupation(capacidad_df, sim_carga)


def render_kpi_card(title: str, value: str, note: str = ""):
    st.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-title">{title}</div>
            <div class="kpi-value">{value}</div>
            <div class="kpi-note">{note}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_support_card(title: str, body_html: str):
    st.markdown(
        f"""
        <div class="support-card">
            <h4>{title}</h4>
            {body_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


# INICIO EJECUCIÓN
inject_custom_css()

if not login():
    st.markdown("<br><br>", unsafe_allow_html=True)
    col1, col2, col3 = st.columns([1, 1.5, 1])
    with col2:
        st.markdown(
            f"""
            <div class="hero" style="background: linear-gradient(135deg, #0F172A 0%, #1E293B 100%); text-align: center; padding: 40px;">
                <img src="{INDRA_LOGO_URL}" alt="Indra Group logo" onerror="this.style.display='none'" style="filter: brightness(0) invert(1); width: 180px; margin-bottom: 25px;" />
                <h2 style="color: white; margin-bottom: 15px; font-size: 2rem;">Bienvenido al Dashboard de Capacidad-Carga</h2>
                <p style="color: #CBD5E1; font-size: 1.05rem; line-height: 1.6;">La herramienta analítica de INDRA GROUP diseñada para anticipar cuellos de botella y equilibrar la asignación de equipos.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    
    st.markdown("<h3 style='color: var(--indra-dark); margin-top: 2rem; margin-bottom: 1rem; text-align: center;'>Visión de herramientas disponibles</h3>", unsafe_allow_html=True)
    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown("""<div class="support-card" style="height: 100%;"><h4 style="color: var(--indra-blue);">Visión Ejecutiva</h4><p>Perspectiva clara del estado actual. Análisis de la ocupación media, detección de picos de tensión y semanas críticas.</p></div>""", unsafe_allow_html=True)
    with c2:
        st.markdown("""<div class="support-card" style="height: 100%;"><h4 style="color: var(--indra-blue);">Alertas Inteligentes</h4><p>El sistema identifica de forma precisa qué perfiles presentan sobrecarga y qué proyectos consumen el mayor volumen de recursos.</p></div>""", unsafe_allow_html=True)
    with c3:
        st.markdown("""<div class="support-card" style="height: 100%;"><h4 style="color: var(--indra-blue);">Simulador de Impacto</h4><p>Ingreso de nuevos proyectos para proyectar su impacto en la capacidad operativa base, sin alterar los datos reales estructurados.</p></div>""", unsafe_allow_html=True)
    
    st.markdown("<br>", unsafe_allow_html=True)
    st.info("Una vez inicie sesión de forma segura, el sistema le solicitará el archivo Excel de Capacidad-Carga para generar el análisis interactivo.")
    st.stop()


# ESTADO POST-LOGIN (Gestión ultra-segura del archivo Excel)
with st.sidebar:
    st.header("Origen de datos")
    uploaded_file = st.file_uploader("Subir Excel actualizado", type=["xlsx", "xlsm"])

source = uploaded_file if uploaded_file is not None else DEFAULT_FILE

# Si el usuario no ha subido archivo y el por defecto no existe físicamente en el servidor:
if uploaded_file is None and not Path(DEFAULT_FILE).is_file():
    st.markdown("<br><br><br><br>", unsafe_allow_html=True)
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown(
            f"""
            <div class="hero" style="background: linear-gradient(135deg, #0F172A 0%, #1E293B 100%); text-align: center; padding: 40px;">
                <img src="{INDRA_LOGO_URL}" alt="Indra Group logo" onerror="this.style.display='none'" style="filter: brightness(0) invert(1); width: 180px; margin-bottom: 25px;" />
                <h2 style="color: white; margin-bottom: 15px; font-size: 2rem;">Esperando datos de origen</h2>
                <p style="color: #CBD5E1; font-size: 1.05rem; line-height: 1.6;">Por favor, utilice el panel lateral para cargar el archivo Excel de Capacidad-Carga. Una vez procesado, el sistema desplegará automáticamente la visión ejecutiva, el detalle analítico y el simulador de impacto.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    st.stop()


# CARGA NORMAL DE EXCEL (A prueba de fallos)
try:
    capacidad_df, carga_df = load_excel(source)
except Exception as exc:
    st.markdown("<br><br>", unsafe_allow_html=True)
    st.warning("⚠️ No se ha detectado un archivo válido. Por favor, asegúrese de subir el documento Excel con las hojas 'CAPACIDAD' y 'CARGA' estandarizadas y libres de contraseñas de protección.")
    st.stop()

detalle_df, agregado_df = calculate_weekly_occupation(capacidad_df, carga_df)
if agregado_df.empty:
    st.warning("No hay datos suficientes para calcular ocupación.")
    st.stop()

with st.sidebar:
    st.header("Filtros")
    min_date = agregado_df["SEMANA"].min().date()
    max_date = agregado_df["SEMANA"].max().date()
    date_range = st.date_input("Rango de semanas", value=(min_date, max_date), min_value=min_date, max_value=max_date)
    profiles = sorted(agregado_df["PERFIL"].dropna().unique().tolist())
    selected_profiles = st.multiselect("Perfiles", profiles, default=profiles)
    projects = sorted(detalle_df["PROYECTO"].dropna().unique().tolist())
    selected_projects = st.multiselect("Proyectos", projects, default=projects)

if isinstance(date_range, tuple) and len(date_range) == 2:
    start_date, end_date = pd.to_datetime(date_range[0]), pd.to_datetime(date_range[1])
else:
    start_date, end_date = pd.to_datetime(min_date), pd.to_datetime(max_date)

filtered_detail = detalle_df[
    (detalle_df["SEMANA"] >= start_date)
    & (detalle_df["SEMANA"] <= end_date)
    & (detalle_df["PERFIL"].isin(selected_profiles))
    & (detalle_df["PROYECTO"].isin(selected_projects))
].copy()

filtered_agg = (
    filtered_detail.groupby(["PERFIL", "SEMANA"], as_index=False)
    .agg({"CARGA SEMANAL (h)": "sum", "CAPACIDAD SEMANAL (h)": "first"})
)
filtered_agg["OCUPACION"] = filtered_agg["CARGA SEMANAL (h)"] / filtered_agg["CAPACIDAD SEMANAL (h)"]
filtered_agg["OCUPACION %"] = filtered_agg["OCUPACION"] * 100
filtered_agg["ESTADO"] = filtered_agg["OCUPACION %"].apply(classify_occupation)
if filtered_agg.empty:
    st.warning("No hay datos para los filtros seleccionados.")
    st.stop()

weekly_global = (
    filtered_agg.groupby("SEMANA", as_index=False)
    .agg({"CARGA SEMANAL (h)": "sum", "CAPACIDAD SEMANAL (h)": "sum"})
)
weekly_global["OCUPACION %"] = weekly_global["CARGA SEMANAL (h)"] / weekly_global["CAPACIDAD SEMANAL (h)"] * 100
weekly_global["CAPACIDAD LIBRE (h)"] = weekly_global["CAPACIDAD SEMANAL (h)"] - weekly_global["CARGA SEMANAL (h)"]

ocupacion_media = weekly_global["OCUPACION %"].mean()
ocupacion_max = weekly_global["OCUPACION %"].max()
semana_critica = weekly_global.loc[weekly_global["OCUPACION %"].idxmax(), "SEMANA"]
semana_critica_txt = format_week(semana_critica)
overload_count = filtered_agg[filtered_agg["OCUPACION %"] > 100][["PERFIL", "SEMANA"]].drop_duplicates().shape[0]
critical_profiles_count = filtered_agg[filtered_agg["OCUPACION %"] > 100]["PERFIL"].nunique()
active_projects = filtered_detail["PROYECTO"].nunique()
capacidad_libre_media = weekly_global["CAPACIDAD LIBRE (h)"].mean()
status_global = classify_occupation(ocupacion_media)
comments = build_comments(filtered_agg, filtered_detail)
alerts = smart_alerts(filtered_agg, filtered_detail)

ranking_profiles = (
    filtered_agg.assign(sobrecarga=filtered_agg["OCUPACION %"] > 100)
    .groupby("PERFIL", as_index=False)
    .agg(pico=("OCUPACION %", "max"), media=("OCUPACION %", "mean"), semanas_sobrecarga=("sobrecarga", "sum"))
    .sort_values(["semanas_sobrecarga", "pico", "media"], ascending=False)
)
ranking_projects = (
    filtered_detail.groupby("PROYECTO", as_index=False)["CARGA SEMANAL (h)"]
    .sum().sort_values("CARGA SEMANAL (h)", ascending=False)
)
profile_avg = (
    filtered_agg.groupby("PERFIL", as_index=False)["OCUPACION %"]
    .mean().sort_values("OCUPACION %", ascending=True)
)

pdf_bytes = generate_pdf(
    {
        "ocupacion_media": f"{ocupacion_media:.1f}%",
        "ocupacion_max": f"{ocupacion_max:.1f}%",
        "semana_critica": semana_critica_txt,
        "overload_count": str(int(overload_count)),
        "critical_profiles": str(int(critical_profiles_count)),
        "active_projects": str(int(active_projects)),
    },
    comments,
    alerts,
    ranking_profiles,
    ranking_projects,
)

metrics_dict = {
    "ocupacion_media": f"{ocupacion_media:.1f}%",
    "ocupacion_max": f"{ocupacion_max:.1f}%",
    "semana_critica": semana_critica_txt,
    "overload_count": str(int(overload_count)),
    "critical_profiles": str(int(critical_profiles_count)),
    "active_projects": str(int(active_projects)),
}
period_txt = f"{format_week(weekly_global['SEMANA'].min())} - {format_week(weekly_global['SEMANA'].max())}"
pptx_bytes = generate_pptx(
    metrics_dict, comments, alerts, ranking_profiles, ranking_projects,
    weekly_global, profile_avg, status_global, period_txt,
)

with st.sidebar:
    st.header("Exportación")
    st.download_button("Descargar informe PDF", data=pdf_bytes, file_name="informe_capacidad_carga.pdf", mime="application/pdf", use_container_width=True, type="primary")
    st.download_button("Descargar informe PowerPoint", data=pptx_bytes, file_name="informe_capacidad_carga.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", use_container_width=True, type="primary")
    csv = filtered_agg.to_csv(index=False).encode("utf-8")
    st.download_button("Descargar datos CSV", data=csv, file_name="ocupacion_filtrada.csv", mime="text/csv", use_container_width=True, type="primary")

render_header(status_global, filtered_detail, weekly_global)

kpi_row_1 = st.columns(3, gap="large")
with kpi_row_1[0]:
    render_kpi_card("Ocupación media", f"{ocupacion_media:.1f}%", "Nivel medio de ocupación del periodo")
with kpi_row_1[1]:
    render_kpi_card("Pico de ocupación", f"{ocupacion_max:.1f}%", "Máximo nivel de tensión detectado")
with kpi_row_1[2]:
    render_kpi_card("Semana crítica", semana_critica_txt, "Semana con la mayor ocupación global")

kpi_row_2 = st.columns(3, gap="large")
with kpi_row_2[0]:
    render_kpi_card("Alertas >100%", str(int(overload_count)), "Combinaciones perfil-semana sobre el límite")
with kpi_row_2[1]:
    render_kpi_card("Perfiles críticos", str(int(critical_profiles_count)), "Perfiles en sobrecarga al menos una vez")
with kpi_row_2[2]:
    render_kpi_card("Proyectos activos", str(int(active_projects)), "Proyectos presentes en este periodo")

st.markdown("<div style='height:15px'></div>", unsafe_allow_html=True)

summary_tab, detail_tab, simulator_tab, data_tab = st.tabs(["Visión ejecutiva", "Detalle analítico", "Simulador", "Datos base"])

with summary_tab:
    with st.container(border=True):
        st.markdown("<div class='section-title'>Evolución semanal de ocupación global</div>", unsafe_allow_html=True)
        st.markdown("<div class='section-subtitle'>Primera lectura del cuadro de mando. Permite ver si la empresa entra en zona de tensión.</div>", unsafe_allow_html=True)
        render_global_line(weekly_global)

    with st.container(border=True):
        st.markdown("<div class='section-title'>Ocupación media por perfil</div>", unsafe_allow_html=True)
        st.markdown("<div class='section-subtitle'>Identifica qué perfiles están más cerca del límite y cuáles mantienen margen operativo.</div>", unsafe_allow_html=True)
        render_profile_bar(profile_avg)

    with st.container(border=True):
        st.markdown("<div class='section-title'>Carga vs capacidad por semana</div>", unsafe_allow_html=True)
        st.markdown("<div class='section-subtitle'>Compara las horas comprometidas frente a la capacidad total disponible.</div>", unsafe_allow_html=True)
        render_capacity_vs_load(weekly_global)

    with st.container(border=True):
        st.markdown("<div class='section-title'>Mapa de calor perfil-semana</div>", unsafe_allow_html=True)
        st.markdown("<div class='section-subtitle'>Vista de detalle para detectar con precisión los cuellos de botella. Pasa el ratón para ver el dato.</div>", unsafe_allow_html=True)
        render_heatmap_plotly(filtered_agg)

    st.markdown("### Lectura ejecutiva")
    st.markdown(
        "<div class='summary-card'><div class='section-title'>Resumen ejecutivo</div><ul>"
        + "".join([f"<li>{c}</li>" for c in comments])
        + "</ul></div>",
        unsafe_allow_html=True,
    )

    with st.container(border=True):
        st.markdown("<div class='section-title'>Alertas inteligentes</div>", unsafe_allow_html=True)
        render_alert_boxes(alerts)

    st.markdown("### Indicadores de apoyo")
    c_a, c_b = st.columns(2)
    with c_a:
        render_support_card(
            "Estado global",
            f"<p><b>Clasificación actual:</b> {status_global}.<br><b>Capacidad libre media:</b> {capacidad_libre_media:.1f} h/sem.</p>",
        )
    with c_b:
        render_support_card(
            "Semana crítica",
            f"<p>La semana más exigente es <b>{semana_critica_txt}</b>, con ocupación del <b>{ocupacion_max:.1f}%</b>.</p>",
        )

with detail_tab:
    with st.container(border=True):
        st.markdown("<div class='section-title'>Ranking de perfiles críticos</div>", unsafe_allow_html=True)
        st.markdown("<div class='section-subtitle'>Prioriza los perfiles con mayor pico de ocupación.</div>", unsafe_allow_html=True)
        render_rank_profiles_plotly(ranking_profiles)

    with st.container(border=True):
        st.markdown("<div class='section-title'>Ranking de proyectos por consumo de horas</div>", unsafe_allow_html=True)
        st.markdown("<div class='section-subtitle'>Identifica los proyectos con mayor peso de carga.</div>", unsafe_allow_html=True)
        render_rank_projects_plotly(ranking_projects)

    with st.container(border=True):
        st.markdown("<div class='section-title'>Alertas de sobrecarga detalladas</div>", unsafe_allow_html=True)
        alerts_table = filtered_agg[filtered_agg["OCUPACION %"] > 100].sort_values("OCUPACION %", ascending=False).copy()
        alerts_table["SEMANA"] = alerts_table["SEMANA"].apply(format_week)
        if not alerts_table.empty:
            render_professional_table(alerts_table[["SEMANA", "PERFIL", "CARGA SEMANAL (h)", "CAPACIDAD SEMANAL (h)", "OCUPACION %"]], height=350)
        else:
            st.success("El análisis no ha detectado ninguna sobrecarga por encima del 100% en el periodo actual.")

    with st.container(border=True):
        st.markdown("<div class='section-title'>Detalle de carga por proyecto y perfil</div>", unsafe_allow_html=True)
        project_summary = (
            filtered_detail.groupby(["PROYECTO", "PERFIL"], as_index=False)
            .agg({"CARGA SEMANAL (h)": "sum", "CAPACIDAD SEMANAL (h)": "first"})
        )
        project_summary["PESO SOBRE CAPACIDAD SEMANAL %"] = project_summary["CARGA SEMANAL (h)"] / project_summary["CAPACIDAD SEMANAL (h)"] * 100
        render_professional_table(project_summary.sort_values("CARGA SEMANAL (h)", ascending=False), height=450)

with simulator_tab:
    with st.container(border=True):
        st.markdown("<div class='section-title'>Simulador de entrada de nuevo proyecto</div>", unsafe_allow_html=True)
        st.markdown("<div class='section-subtitle'>Añade un proyecto para estimar su impacto, sin modificar la base real.</div>", unsafe_allow_html=True)
        with st.form("sim_form"):
            s1, s2, s3 = st.columns(3)
            with s1:
                sim_project = st.text_input("Nombre del proyecto", value="PROYECTO_SIMULADO")
                sim_profile = st.selectbox("Perfil principal", sorted(capacidad_df["PERFIL"].dropna().unique().tolist()))
            with s2:
                sim_hours = st.number_input("Carga total (h)", min_value=1.0, value=300.0, step=10.0)
                sim_start = st.date_input("Fecha inicio", value=start_date.date())
            with s3:
                default_end = end_date.date() if end_date.date() >= start_date.date() else start_date.date()
                sim_end = st.date_input("Fecha fin", value=default_end)
                run_sim = st.form_submit_button("Simular impacto", use_container_width=True)

        if run_sim:
            if pd.to_datetime(sim_end) <= pd.to_datetime(sim_start):
                st.error("La fecha de fin debe ser posterior a la fecha de inicio.")
            else:
                sim_detail, _ = simulate_new_project(capacidad_df, sim_project, sim_profile, sim_hours, sim_start, sim_end)
                sim_range_start = min(pd.to_datetime(start_date), pd.to_datetime(sim_start), filtered_detail["SEMANA"].min())
                sim_range_end = max(pd.to_datetime(end_date), pd.to_datetime(sim_end), filtered_detail["SEMANA"].max())
                profiles_for_sim = sorted(set(selected_profiles + [sim_profile]))

                actual_calendar = build_calendar_weekly_global(filtered_detail, capacidad_df, sim_range_start, sim_range_end, profiles_for_sim)
                combined_detail = pd.concat([filtered_detail, sim_detail], ignore_index=True)
                scenario_calendar = build_calendar_weekly_global(combined_detail, capacidad_df, sim_range_start, sim_range_end, profiles_for_sim)
                actual_profile_calendar = build_calendar_profile_agg(filtered_detail, capacidad_df, sim_range_start, sim_range_end, profiles_for_sim)
                scenario_profile_calendar = build_calendar_profile_agg(combined_detail, capacidad_df, sim_range_start, sim_range_end, profiles_for_sim)

                actual_mean = actual_calendar["OCUPACION %"].mean()
                actual_peak = actual_calendar["OCUPACION %"].max()
                scenario_mean = scenario_calendar["OCUPACION %"].mean()
                scenario_peak = scenario_calendar["OCUPACION %"].max()

                current_over = actual_profile_calendar[actual_profile_calendar["OCUPACION %"] > 100][["PERFIL", "SEMANA"]].drop_duplicates().shape[0]
                scenario_over = scenario_profile_calendar[scenario_profile_calendar["OCUPACION %"] > 100][["PERFIL", "SEMANA"]].drop_duplicates().shape[0]

                sA, sB, sC = st.columns(3)
                sA.metric("Ocupación media simulada", f"{scenario_mean:.1f}%", delta=f"{scenario_mean - actual_mean:+.1f} p.p.")
                sB.metric("Pico simulado", f"{scenario_peak:.1f}%", delta=f"{scenario_peak - actual_peak:+.1f} p.p.")
                sC.metric("Nuevas alertas >100%", int(max(scenario_over - current_over, 0)))

                compare = actual_calendar[["SEMANA", "OCUPACION %"]].rename(columns={"OCUPACION %": "Actual"}).merge(
                    scenario_calendar[["SEMANA", "OCUPACION %"]].rename(columns={"OCUPACION %": "Escenario"}), on="SEMANA", how="outer").sort_values("SEMANA")

                st.markdown("<br>", unsafe_allow_html=True)
                render_simulation_comparison_plotly(compare)

                impact_table = scenario_profile_calendar[scenario_profile_calendar["PERFIL"] == sim_profile].copy()
                impact_table["SEMANA"] = impact_table["SEMANA"].apply(format_week)
                st.markdown(f"**Detalle del perfil impactado ({sim_profile}):**")
                render_professional_table(impact_table[["SEMANA", "PERFIL", "CARGA SEMANAL (h)", "CAPACIDAD SEMANAL (h)", "OCUPACION %"]], height=300)

with data_tab:
    with st.container(border=True):
        st.markdown("<div class='section-title'>Datos originales leídos</div>", unsafe_allow_html=True)
        st.write("CAPACIDAD")
        render_professional_table(capacidad_df, height=300)
        st.markdown("<br>", unsafe_allow_html=True)
        st.write("CARGA")
        render_professional_table(carga_df, height=450)