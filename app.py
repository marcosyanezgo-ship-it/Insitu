import io
from datetime import datetime

import pandas as pd
import plotly.express as px
import streamlit as st
from fpdf import FPDF

st.set_page_config(page_title="Dashboard SGS - Insitu", page_icon="💧", layout="wide")

# ============================
# CONFIGURACIÓN / LOGIN SIMPLE
# ============================
def login():
    st.sidebar.title("🔐 Acceso")
    password_config = st.secrets.get("APP_PASSWORD", "") if hasattr(st, "secrets") else ""
    if not password_config:
        st.sidebar.info("Modo sin contraseña. Para activar login, configure APP_PASSWORD en Streamlit secrets.")
        return True
    clave = st.sidebar.text_input("Contraseña", type="password")
    if clave == password_config:
        return True
    st.warning("Ingrese contraseña para acceder al dashboard.")
    return False


def limpiar_columna(c):
    return str(c).strip().replace("\n", " ").replace("  ", " ")


def detectar_columna(df, opciones):
    cols = list(df.columns)
    lower = {str(c).lower().strip(): c for c in cols}
    for op in opciones:
        for k, original in lower.items():
            if op.lower() in k:
                return original
    return None


def preparar_df(df):
    df = df.copy()
    df.columns = [limpiar_columna(c) for c in df.columns]
    return df


def crear_pdf_resumen(df, metricas, titulo="Reporte SGS Insitu"):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial", "B", 14)
    pdf.cell(0, 10, titulo, ln=True, align="C")
    pdf.set_font("Arial", "", 9)
    pdf.cell(0, 8, f"Generado: {datetime.now().strftime('%d-%m-%Y %H:%M')}", ln=True)
    pdf.ln(4)

    pdf.set_font("Arial", "B", 10)
    pdf.cell(0, 8, "Resumen de datos filtrados", ln=True)
    pdf.set_font("Arial", "", 8)
    pdf.cell(0, 6, f"Registros: {len(df)}", ln=True)
    pdf.ln(3)

    for met in metricas:
        if met in df.columns:
            serie = pd.to_numeric(df[met], errors="coerce").dropna()
            if not serie.empty:
                pdf.cell(0, 6, f"{met}: Promedio={serie.mean():.2f} | Max={serie.max():.2f} | Min={serie.min():.2f}", ln=True)

    salida = io.BytesIO()
    pdf.output(salida)
    salida.seek(0)
    return salida


# ============================
# DISEÑO PRINCIPAL
# ============================
st.markdown("""
<style>
.block-container {padding-top: 1.3rem;}
.metric-card {background:#ffffff;border:1px solid #e5e7eb;border-radius:18px;padding:16px;box-shadow:0 4px 14px rgba(0,0,0,.06)}
.small-note {font-size:12px;color:#6b7280;}
</style>
""", unsafe_allow_html=True)

st.title("💧 Dashboard Corporativo SGS - Hoja Insitu")
st.caption("Carga Excel · Filtros automáticos · Tendencias ±2σ · Mapas si existen coordenadas · Exportar Excel/PDF · Versión móvil")

if not login():
    st.stop()

archivo = st.file_uploader("Subir planilla Excel (.xlsx / .xlsm)", type=["xlsx", "xlsm"])

if not archivo:
    st.info("Sube la planilla para visualizar la hoja Insitu.")
    st.stop()

try:
    xls = pd.ExcelFile(archivo)
except Exception as e:
    st.error(f"No se pudo leer el archivo: {e}")
    st.stop()

hoja_default = "Insitu" if "Insitu" in xls.sheet_names else xls.sheet_names[0]
hoja = st.sidebar.selectbox("Hoja", xls.sheet_names, index=xls.sheet_names.index(hoja_default))

df = pd.read_excel(xls, sheet_name=hoja)
df = preparar_df(df)

if df.empty:
    st.warning("La hoja seleccionada no tiene datos.")
    st.stop()

# Detectores flexibles
col_punto = detectar_columna(df, ["punto", "nombre punto", "nombre del punto"])
col_fecha = detectar_columna(df, ["fecha", "date"])
col_sector = detectar_columna(df, ["sector"])
col_programa = detectar_columna(df, ["programa", "plan"])

# Fallback por posición habitual Insitu si los encabezados no coinciden
if col_punto is None and len(df.columns) >= 2:
    col_punto = df.columns[1]
if col_fecha is None and len(df.columns) >= 3:
    col_fecha = df.columns[2]

# Convertir fecha
if col_fecha in df.columns:
    df[col_fecha] = pd.to_datetime(df[col_fecha], errors="coerce", dayfirst=True)

# Columnas numéricas candidatas
num_cols = []
for c in df.columns:
    if c == col_fecha:
        continue
    conv = pd.to_numeric(df[c], errors="coerce")
    if conv.notna().sum() > 0:
        num_cols.append(c)

st.sidebar.header("Filtros")

fdf = df.copy()

if col_punto in df.columns:
    puntos = sorted([str(x) for x in df[col_punto].dropna().unique()])
    sel_puntos = st.sidebar.multiselect("Punto", puntos, default=puntos)
    fdf = fdf[fdf[col_punto].astype(str).isin(sel_puntos)]

if col_sector in df.columns:
    sectores = sorted([str(x) for x in df[col_sector].dropna().unique()])
    sel_sector = st.sidebar.multiselect("Sector", sectores, default=sectores)
    fdf = fdf[fdf[col_sector].astype(str).isin(sel_sector)]

if col_programa in df.columns:
    programas = sorted([str(x) for x in df[col_programa].dropna().unique()])
    sel_programa = st.sidebar.multiselect("Programa", programas, default=programas)
    fdf = fdf[fdf[col_programa].astype(str).isin(sel_programa)]

if col_fecha in df.columns and df[col_fecha].notna().any():
    min_fecha = df[col_fecha].min().date()
    max_fecha = df[col_fecha].max().date()
    rango = st.sidebar.date_input("Rango de fecha", value=(min_fecha, max_fecha), min_value=min_fecha, max_value=max_fecha)
    if isinstance(rango, tuple) and len(rango) == 2:
        ini, fin = rango
        fdf = fdf[(fdf[col_fecha].dt.date >= ini) & (fdf[col_fecha].dt.date <= fin)]

variables = st.sidebar.multiselect("Variables para gráficos", num_cols, default=num_cols[:4])

# ============================
# KPIs
# ============================
st.subheader("Indicadores generales")
col1, col2, col3, col4 = st.columns(4)
col1.metric("Registros filtrados", len(fdf))
col2.metric("Puntos", fdf[col_punto].nunique() if col_punto in fdf.columns else "-")
col3.metric("Variables numéricas", len(num_cols))
if col_fecha in fdf.columns and fdf[col_fecha].notna().any():
    col4.metric("Días", fdf[col_fecha].dt.date.nunique())
else:
    col4.metric("Días", "-")

# ============================
# TABLA
# ============================
st.subheader("Tabla filtrada")
st.dataframe(fdf, use_container_width=True, height=420)

# ============================
# GRÁFICOS
# ============================
st.subheader("Gráficos de tendencia")
if variables:
    for v in variables:
        plot_df = fdf.copy()
        plot_df[v] = pd.to_numeric(plot_df[v], errors="coerce")
        plot_df = plot_df.dropna(subset=[v])
        if not plot_df.empty:
            if col_fecha in plot_df.columns:
                if col_punto in plot_df.columns:
                    fig = px.line(plot_df, x=col_fecha, y=v, color=col_punto, markers=True, title=v)
                else:
                    fig = px.line(plot_df, x=col_fecha, y=v, markers=True, title=v)
            else:
                fig = px.line(plot_df, y=v, markers=True, title=v)
            st.plotly_chart(fig, use_container_width=True)
else:
    st.info("Selecciona una o más variables numéricas en el panel lateral.")

# ============================
# TENDENCIAS ±2σ
# ============================
st.subheader("Control de tendencia ±2σ")
st.caption("Marca datos fuera del rango: promedio histórico ± 2 desviaciones estándar por punto.")

if col_punto in fdf.columns and variables:
    variable_t = st.selectbox("Variable para evaluar tendencia", variables)
    tmp = fdf[[col_punto, variable_t]].copy()
    tmp[variable_t] = pd.to_numeric(tmp[variable_t], errors="coerce")
    tmp = tmp.dropna()
    if not tmp.empty:
        stats = tmp.groupby(col_punto)[variable_t].agg(["mean", "std", "count"]).reset_index()
        stats["Limite inferior"] = stats["mean"] - 2 * stats["std"]
        stats["Limite superior"] = stats["mean"] + 2 * stats["std"]
        evaluado = tmp.merge(stats, on=col_punto, how="left")
        evaluado["Fuera tendencia"] = (evaluado[variable_t] < evaluado["Limite inferior"]) | (evaluado[variable_t] > evaluado["Limite superior"])
        st.dataframe(evaluado[evaluado["Fuera tendencia"]], use_container_width=True)
    else:
        st.info("No hay datos numéricos para evaluar tendencia.")

# ============================
# MAPA
# ============================
st.subheader("Mapa")
lat = detectar_columna(fdf, ["lat", "latitude", "latitud"])
lon = detectar_columna(fdf, ["lon", "lng", "longitude", "longitud"])
if lat and lon:
    mapa_df = fdf.copy()
    mapa_df[lat] = pd.to_numeric(mapa_df[lat], errors="coerce")
    mapa_df[lon] = pd.to_numeric(mapa_df[lon], errors="coerce")
    mapa_df = mapa_df.dropna(subset=[lat, lon])
    if not mapa_df.empty:
        st.map(mapa_df.rename(columns={lat: "lat", lon: "lon"})[["lat", "lon"]])
    else:
        st.info("Existen columnas de coordenadas, pero no contienen datos válidos.")
else:
    st.info("No se detectaron columnas Latitud/Longitud. Si las agregas, el mapa aparecerá automáticamente.")

# ============================
# EXPORTACIÓN
# ============================
st.subheader("Exportar")
excel_buffer = io.BytesIO()
with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
    fdf.to_excel(writer, index=False, sheet_name="Datos_Filtrados")
excel_buffer.seek(0)

st.download_button(
    "⬇️ Descargar datos filtrados en Excel",
    data=excel_buffer,
    file_name="SGS_datos_filtrados.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

try:
    pdf_buffer = crear_pdf_resumen(fdf, variables)
    st.download_button(
        "⬇️ Descargar resumen PDF",
        data=pdf_buffer,
        file_name="SGS_reporte_resumen.pdf",
        mime="application/pdf",
    )
except Exception as e:
    st.warning(f"PDF no disponible: {e}")

st.caption("Desarrollado para visualización SGS · Compatible con Streamlit Cloud gratuito")
