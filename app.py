import io
from pathlib import Path
import joblib
import numpy as np
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="FinanRed | Regresión múltiple",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# --- ESTILOS CSS ADAPTABLES (MODO CLARO Y OSCURO) ---
st.markdown("""
    <style>
    .hero-banner {
        background: linear-gradient(135deg, #0F2027 0%, #203A43 50%, #2C5364 100%);
        padding: 1.8rem 2.2rem;
        border-radius: 16px;
        color: #FFFFFF;
        margin-bottom: 1.2rem;
        box-shadow: 0 8px 20px rgba(0, 0, 0, 0.18);
    }
    .hero-title {
        font-size: 2rem;
        font-weight: 700;
        margin: 0;
        color: #FFFFFF !important;
        letter-spacing: -0.4px;
    }
    .hero-subtitle {
        font-size: 1rem;
        color: #D1E3EC !important;
        margin-top: 0.4rem;
        margin-bottom: 0;
    }
    .disclaimer-box {
        background-color: rgba(30, 136, 229, 0.12);
        border-left: 5px solid #1E88E5;
        padding: 0.9rem 1.2rem;
        border-radius: 8px;
        color: var(--text-color);
        font-size: 0.92rem;
        margin-bottom: 1.5rem;
    }
    .info-card {
        background-color: var(--secondary-background-color);
        padding: 1.3rem 1.5rem;
        border-radius: 14px;
        border: 1px solid rgba(128, 128, 128, 0.22);
        height: 100%;
        margin-bottom: 1rem;
    }
    .info-card h4 {
        color: var(--text-color);
        margin-top: 0;
        margin-bottom: 0.5rem;
    }
    .info-card p {
        color: var(--text-color);
        opacity: 0.85;
        font-size: 0.94rem;
        margin-bottom: 0;
    }
    .result-card {
        background-color: var(--secondary-background-color);
        padding: 2rem 1.5rem;
        border-radius: 16px;
        border: 1px solid rgba(128, 128, 128, 0.25);
        text-align: center;
    }
    .result-label {
        font-size: 0.9rem;
        text-transform: uppercase;
        letter-spacing: 1px;
        color: var(--text-color);
        opacity: 0.75;
        font-weight: 600;
        margin-bottom: 0.3rem;
    }
    .result-value {
        font-size: 3.3rem;
        font-weight: 800;
        margin: 0.2rem 0;
    }
    .result-badge {
        display: inline-block;
        padding: 0.35rem 0.95rem;
        border-radius: 20px;
        font-size: 0.85rem;
        font-weight: 600;
        margin-top: 0.5rem;
    }
/* Pestañas adaptables (corregidas) */
    .stTabs [data-baseweb="tab-list"] {
        gap: 10px;
        border-bottom: 1px solid rgba(128, 128, 128, 0.25);
        padding-bottom: 6px;
    }
    .stTabs [data-baseweb="tab"] {
        background-color: var(--secondary-background-color) !important;
        color: var(--text-color) !important;
        border-radius: 10px !important;
        padding: 0.55rem 1.25rem !important;
        font-weight: 600 !important;
        border: 1px solid rgba(128, 128, 128, 0.22) !important;
        height: auto !important;
        white-space: nowrap !important;
    }
    .stTabs [data-baseweb="tab"][aria-selected="true"] {
        background-color: #203A43 !important;
        color: #FFFFFF !important;
        border-color: #203A43 !important;
    }
    .stTabs [data-baseweb="tab"][aria-selected="true"] p {
        color: #FFFFFF !important;
    }
    /* Oculta la línea roja inferior por defecto de Streamlit */
    .stTabs [data-baseweb="tab-highlight"] {
        background-color: transparent !important;
    }
    .stButton > button[kind="primary"] {
        background: linear-gradient(90deg, #1F6E8C 0%, #2C5364 100%);
        color: #FFFFFF;
        border: none;
        border-radius: 10px;
        padding: 0.65rem 1.5rem;
        font-weight: 600;
        transition: all 0.2s ease;
    }
    .stButton > button[kind="primary"]:hover {
        transform: translateY(-1px);
        box-shadow: 0 4px 12px rgba(31, 110, 140, 0.4);
    }
    [data-testid="stMetric"] {
        background-color: var(--secondary-background-color);
        padding: 1rem 1.2rem;
        border-radius: 12px;
        border: 1px solid rgba(128, 128, 128, 0.2);
    }
    </style>
""", unsafe_allow_html=True)

# --- CONFIGURACIÓN DEL MODELO ---
BASE_DIR = Path(__file__).resolve().parent
MODELO_PATH = BASE_DIR / "modelo_finanred_regresion.pkl"

VARIABLES = [
    "ingreso_mensual_cop",
    "retrasos_pago_12m",
    "utilizacion_credito_pct",
    "antiguedad_crediticia_meses"
]
ETIQUETAS = {
    "ingreso_mensual_cop": "Ingreso mensual (COP)",
    "retrasos_pago_12m": "Retrasos de pago en los últimos 12 meses",
    "utilizacion_credito_pct": "Utilización del crédito (%)",
    "antiguedad_crediticia_meses": "Antigüedad crediticia (meses)"
}

@st.cache_resource
def cargar_modelo():
    return joblib.load(MODELO_PATH)

def leer_archivo(archivo):
    """Lee Excel o CSV detectando separador y codificación comunes en español."""
    if archivo.name.lower().endswith(".csv"):
        contenido = archivo.getvalue()
        for encoding in ("utf-8-sig", "utf-8", "latin-1"):
            try:
                return pd.read_csv(io.BytesIO(contenido), sep=None, engine="python", encoding=encoding)
            except UnicodeDecodeError:
                continue
        raise ValueError("No se pudo decodificar el archivo CSV. Guárdelo en formato UTF-8.")
    return pd.read_excel(archivo)

def generar_plantilla_excel():
    ejemplo = pd.DataFrame([{
        "ingreso_mensual_cop": 3500000,
        "retrasos_pago_12m": 2,
        "utilizacion_credito_pct": 55.0,
        "antiguedad_crediticia_meses": 48
    }])
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        ejemplo.to_excel(writer, index=False, sheet_name="plantilla")
    return buffer.getvalue()

# --- ENCABEZADO HERO ---
st.markdown("""
    <div class="hero-banner">
        <p class="hero-title">📊 FinanRed &nbsp;|&nbsp; Estimación de Endeudamiento</p>
        <p class="hero-subtitle">
            Aplicación didáctica basada en un modelo de regresión lineal múltiple entrenado con datos sintéticos.
        </p>
    </div>
    <div class="disclaimer-box">
        ℹ️ <strong>Aviso importante:</strong> La estimación no es una decisión ni una calificación de riesgo crediticio. 
        No debe utilizarse para decisiones financieras reales.
    </div>
""", unsafe_allow_html=True)

try:
    modelo = cargar_modelo()
except Exception as e:
    st.error(f"No fue posible cargar `{MODELO_PATH.name}` en `{BASE_DIR}`. Detalle: {e}")
    st.stop()

# --- PESTAÑAS ---
tab1, tab2, tab3 = st.tabs([
    "👤 Predicción individual",
    "📂 Carga masiva",
    "ℹ️ Acerca del modelo"
])

# ==================== TAB 1: PREDICCIÓN INDIVIDUAL ====================
with tab1:
    col_form, col_res = st.columns([1.2, 1], gap="large")

    with col_form:
        with st.container(border=True):
            st.subheader("Características del cliente")
            st.caption("Ajuste los valores para simular el perfil crediticio.")

            c1, c2 = st.columns(2)
            with c1:
                ingreso = st.number_input(
                    "💵 Ingreso mensual (COP)",
                    min_value=0,
                    value=3500000,
                    step=100000,
                    format="%d"
                )
                retrasos = st.number_input(
                    "⏰ Retrasos de pago (últimos 12 meses)",
                    min_value=0,
                    max_value=30,
                    value=2,
                    step=1
                )
            with c2:
                utilizacion = st.slider(
                    "💳 Utilización del crédito (%)",
                    min_value=0.0,
                    max_value=100.0,
                    value=55.0,
                    step=1.0
                )
                antiguedad = st.number_input(
                    "📅 Antigüedad crediticia (meses)",
                    min_value=0,
                    value=48,
                    step=1
                )

            st.markdown("<br>", unsafe_allow_html=True)
            calcular = st.button("Estimar endeudamiento", type="primary", use_container_width=True)

    with col_res:
        if calcular:
            entrada = pd.DataFrame([{
                "ingreso_mensual_cop": ingreso,
                "retrasos_pago_12m": retrasos,
                "utilizacion_credito_pct": utilizacion,
                "antiguedad_crediticia_meses": antiguedad
            }], columns=VARIABLES)

            estimacion = float(modelo.predict(entrada)[0])
            valor_barra = min(max(estimacion / 100.0, 0.0), 1.0)

            if estimacion < 30:
                color = "#2E9E5B"
                bg_badge = "rgba(46, 158, 91, 0.16)"
                nivel = "Nivel bajo"
            elif estimacion < 60:
                color = "#F59E0B"
                bg_badge = "rgba(245, 158, 11, 0.16)"
                nivel = "Nivel moderado"
            else:
                color = "#EF4444"
                bg_badge = "rgba(239, 68, 68, 0.16)"
                nivel = "Nivel elevado"

            st.markdown(f"""
                <div class="result-card">
                    <div class="result-label">Porcentaje de endeudamiento estimado</div>
                    <div class="result-value" style="color: {color};">{estimacion:.2f}%</div>
                    <span class="result-badge" style="background-color: {bg_badge}; color: {color};">
                        {nivel} (referencia visual)
                    </span>
                </div>
            """, unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)
            st.progress(valor_barra)
            if estimacion < 0 or estimacion > 100:
                st.warning(
                    "El valor estimado está fuera del rango 0%–100% por extrapolación lineal "
                    "del modelo ante valores extremos."
                )
            st.caption("Es una estimación del modelo; no representa una medición observada.")
        else:
            st.markdown("""
                <div class="result-card">
                    <div class="result-label">Resultado de la estimación</div>
                    <div class="result-value" style="opacity: 0.4;">— %</div>
                    <p style="opacity: 0.7; font-size: 0.92rem; margin-top: 0.5rem;">
                        Presione <strong>Estimar endeudamiento</strong> para visualizar el cálculo.
                    </p>
                </div>
            """, unsafe_allow_html=True)

# ==================== TAB 2: CARGA MASIVA ====================
with tab2:
    with st.container(border=True):
        col_head, col_tpl = st.columns([3, 1])
        with col_head:
            st.subheader("Estimar varios clientes")
            st.write("Cargue un archivo **Excel (`.xlsx`)** o **CSV (`.csv`)** con estas cuatro columnas:")
        with col_tpl:
            st.markdown("<br>", unsafe_allow_html=True)
            st.download_button(
                "📄 Descargar plantilla",
                data=generar_plantilla_excel(),
                file_name="plantilla_FinanRed.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        st.code(", ".join(VARIABLES), language="text")
        archivo = st.file_uploader("Seleccione un archivo", type=["xlsx", "csv"])

    if archivo is not None:
        try:
            datos = leer_archivo(archivo)
            datos.columns = datos.columns.astype(str).str.strip()

            if datos.empty:
                st.warning("El archivo cargado no contiene filas de datos.")
            else:
                faltantes = [col for col in VARIABLES if col not in datos.columns]
                if faltantes:
                    st.error("Faltan columnas requeridas: " + ", ".join(faltantes))
                else:
                    X_nuevo = datos[VARIABLES].copy()
                    errores_col = {}
                    for col in VARIABLES:
                        X_nuevo[col] = pd.to_numeric(X_nuevo[col], errors="coerce")
                        n_invalidos = int((~np.isfinite(X_nuevo[col])).sum())
                        if n_invalidos > 0:
                            errores_col[col] = n_invalidos

                    if errores_col:
                        detalle = ", ".join(f"`{c}` ({n} fila(s))" for c, n in errores_col.items())
                        st.error(f"Hay valores vacíos o no numéricos en: {detalle}. Corrija el archivo.")
                    else:
                        predicciones = modelo.predict(X_nuevo)
                        salida = datos.copy()
                        salida["porcentaje_endeudamiento_estimado"] = np.round(predicciones, 2)

                        st.success(f"Se calcularon **{len(salida):,}** estimaciones correctamente.")

                        # Tarjetas KPI de resumen
                        m1, m2, m3, m4 = st.columns(4)
                        m1.metric("Clientes evaluados", f"{len(salida):,}")
                        m2.metric("Promedio estimado", f"{predicciones.mean():.2f}%")
                        m3.metric("Mínimo", f"{predicciones.min():.2f}%")
                        m4.metric("Máximo", f"{predicciones.max():.2f}%")

                        st.markdown("<br>", unsafe_allow_html=True)
                        col_tabla, col_graf = st.columns([1.4, 1], gap="medium")

                        with col_tabla:
                            st.markdown("**Vista previa de resultados (primeros 20 registros)**")
                            st.dataframe(
                                salida.head(20).style.format({
                                    "porcentaje_endeudamiento_estimado": "{:.2f}%"
                                }),
                                use_container_width=True
                            )

                        with col_graf:
                            st.markdown("**Distribución de estimaciones**")
                            if len(predicciones) > 1 and np.ptp(predicciones) > 0:
                                n_bins = min(10, max(2, int(np.sqrt(len(predicciones)))))
                                conteos, bordes = np.histogram(predicciones, bins=n_bins)
                                centros = np.round((bordes[:-1] + bordes[1:]) / 2, 1)
                                df_hist = pd.DataFrame({
                                    "Endeudamiento (%)": centros,
                                    "Cantidad": conteos
                                }).set_index("Endeudamiento (%)")
                                st.bar_chart(df_hist, color="#1F6E8C")
                            else:
                                st.info("Se necesitan al menos 2 valores distintos para graficar la distribución.")

                        buffer = io.BytesIO()
                        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                            salida.to_excel(writer, index=False, sheet_name="estimaciones")

                        st.download_button(
                            "📥 Descargar resultados en Excel",
                            data=buffer.getvalue(),
                            file_name="FinanRed_estimaciones.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary"
                        )
        except Exception as e:
            st.error(f"No fue posible procesar el archivo: {e}")

# ==================== TAB 3: ACERCA DEL MODELO ====================
with tab3:
    st.subheader("¿Qué hace este modelo?")
    c_info1, c_info2, c_info3 = st.columns(3)

    with c_info1:
        st.markdown("""
            <div class="info-card">
                <h4>🎯 Objetivo</h4>
                <p>
                    Estima <code>porcentaje_endeudamiento</code> a partir de ingreso mensual, 
                    retrasos de pago, utilización del crédito y antigüedad crediticia.
                </p>
            </div>
        """, unsafe_allow_html=True)

    with c_info2:
        st.markdown("""
            <div class="info-card">
                <h4>⚙️ Algoritmo</h4>
                <p>
                    Regresión lineal múltiple (<code>LinearRegression</code>) con 
                    estandarización de variables predictoras.
                </p>
            </div>
        """, unsafe_allow_html=True)

    with c_info3:
        st.markdown("""
            <div class="info-card">
                <h4>📚 Alcance</h4>
                <p>
                    Base de entrenamiento sintética preparada con fines pedagógicos. 
                    Los coeficientes expresan asociaciones del modelo, no efectos causales.
                </p>
            </div>
        """, unsafe_allow_html=True)

    with st.container(border=True):
        st.markdown("**Variables predictoras utilizadas**")
        st.table(pd.DataFrame([
            {"Columna": k, "Descripción": v} for k, v in ETIQUETAS.items()
        ]))
