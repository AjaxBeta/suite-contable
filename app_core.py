import streamlit as st
# Importamos la función desde tu carpeta herramientas
from herramientas.depreciaciones import render_depreciaciones

st.set_page_config(page_title="Suite Contable & Financiera", layout="wide")

st.title("📊 Suite Contable & Financiera")

# Menú multinivel
opciones_menu = {
    "📉 Depreciaciones": [
        "Línea Recta",
        "Saldos Decrecientes",
        "Suma de Dígitos de los Años",
        "Unidades Producidas",
    ],
    "📋 Amortizaciones": [
        "Amortización Lineal / Constante",
        "Amortización Gradual / Variable",
    ],
}

# Barra Lateral
st.sidebar.title("Navegación")

apartado = st.sidebar.selectbox(
    "Selecciona la herramienta:", list(opciones_menu.keys())
)
submetodo = st.sidebar.radio("Selecciona el método:", opciones_menu[apartado])

# Renderizado
if apartado == "📉 Depreciaciones":
    render_depreciaciones(submetodo)
elif apartado == "📋 Amortizaciones":
    st.header(f"Módulo de Amortización: {submetodo}")
    st.info("Próximamente: Fórmulas y tablas de amortización.")