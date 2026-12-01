"""Dashboard de EDA con datos sintéticos de cultivos en Colombia.

Ejecutar localmente:  streamlit run app.py
"""

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title="Cultivos en Colombia · EDA", page_icon="🌱", layout="wide")

N_FILAS = 1000

# Parámetros aproximados por cultivo (datos ficticios, solo ilustrativos)
# alt: rango de altitud (msnm) | rend: (media, desv) t/ha | precio: (media, desv) COP/kg
# lluvia: precipitación media anual (mm)
CULTIVOS = {
    "Café": dict(alt=(900, 2000), rend=(0.9, 0.25), precio=(9500, 1500), lluvia=2000,
                 deptos=["Huila", "Antioquia", "Caldas", "Risaralda", "Quindío", "Tolima", "Cauca", "Nariño"]),
    "Arroz": dict(alt=(0, 600), rend=(5.5, 1.0), precio=(2200, 350), lluvia=1500,
                  deptos=["Tolima", "Meta", "Casanare", "Huila", "Córdoba", "Santander"]),
    "Maíz": dict(alt=(0, 1500), rend=(3.8, 1.0), precio=(1600, 300), lluvia=1400,
                 deptos=["Córdoba", "Tolima", "Meta", "Valle del Cauca", "Cesar", "Antioquia"]),
    "Papa": dict(alt=(2000, 3200), rend=(20.0, 4.0), precio=(1400, 400), lluvia=1100,
                 deptos=["Cundinamarca", "Boyacá", "Nariño", "Antioquia"]),
    "Caña de azúcar": dict(alt=(900, 1200), rend=(110.0, 12.0), precio=(180, 30), lluvia=1200,
                           deptos=["Valle del Cauca", "Cauca", "Risaralda", "Caldas"]),
    "Plátano": dict(alt=(0, 1600), rend=(9.5, 2.5), precio=(1300, 300), lluvia=2200,
                    deptos=["Arauca", "Quindío", "Antioquia", "Meta", "Valle del Cauca", "Tolima"]),
    "Palma de aceite": dict(alt=(0, 500), rend=(3.8, 0.7), precio=(950, 150), lluvia=2500,
                            deptos=["Meta", "Cesar", "Magdalena", "Santander", "Nariño"]),
    "Banano": dict(alt=(0, 300), rend=(35.0, 6.0), precio=(1100, 200), lluvia=2400,
                   deptos=["Magdalena", "Antioquia", "La Guajira"]),
    "Cacao": dict(alt=(0, 1200), rend=(0.6, 0.2), precio=(11000, 2000), lluvia=2300,
                  deptos=["Santander", "Arauca", "Antioquia", "Huila", "Nariño"]),
    "Yuca": dict(alt=(0, 1500), rend=(11.0, 3.0), precio=(1200, 300), lluvia=1600,
                 deptos=["Córdoba", "Bolívar", "Sucre", "Cesar", "Meta"]),
    "Aguacate Hass": dict(alt=(1500, 2400), rend=(11.0, 3.0), precio=(5500, 1100), lluvia=1500,
                          deptos=["Antioquia", "Tolima", "Caldas", "Risaralda", "Valle del Cauca"]),
}

COLUMNAS_NUM = [
    "anio", "altitud_msnm", "temperatura_c", "precipitacion_mm",
    "area_sembrada_ha", "rendimiento_t_ha", "produccion_t", "precio_cop_kg",
]


@st.cache_data(show_spinner=False)
def generar_datos(semilla: int, n: int = N_FILAS) -> pd.DataFrame:
    """Genera un DataFrame sintético con 10 columnas y n filas."""
    rng = np.random.default_rng(semilla)
    filas = []
    nombres = list(CULTIVOS)

    for _ in range(n):
        cultivo = rng.choice(nombres)
        p = CULTIVOS[cultivo]
        depto = rng.choice(p["deptos"])
        anio = int(rng.integers(2018, 2026))

        altitud = rng.uniform(*p["alt"])
        temperatura = 28.0 - 0.0065 * altitud + rng.normal(0, 1.2)
        precipitacion = max(300.0, rng.gamma(shape=12, scale=p["lluvia"] / 12))

        area = float(np.clip(rng.lognormal(np.log(60), 1.0), 1, 5000))

        # El rendimiento depende un poco de la lluvia respecto a su valor ideal
        efecto_lluvia = 1 - 0.10 * abs(precipitacion - p["lluvia"]) / p["lluvia"]
        rendimiento = max(0.1, rng.normal(*p["rend"]) * efecto_lluvia)

        produccion = area * rendimiento * rng.uniform(0.85, 1.0)

        inflacion = 1.06 ** (anio - 2018)
        precio = max(50.0, rng.normal(*p["precio"]) * inflacion)

        filas.append((depto, cultivo, anio, altitud, temperatura, precipitacion,
                      area, rendimiento, produccion, precio))

    df = pd.DataFrame(filas, columns=[
        "departamento", "cultivo", "anio", "altitud_msnm", "temperatura_c",
        "precipitacion_mm", "area_sembrada_ha", "rendimiento_t_ha",
        "produccion_t", "precio_cop_kg",
    ])

    # Algunos datos faltantes para que el EDA sea más interesante
    for col, frac in [("precipitacion_mm", 0.03), ("temperatura_c", 0.02)]:
        idx = rng.choice(df.index, size=int(len(df) * frac), replace=False)
        df.loc[idx, col] = np.nan

    return df.round({
        "altitud_msnm": 0, "temperatura_c": 1, "precipitacion_mm": 0,
        "area_sembrada_ha": 1, "rendimiento_t_ha": 2, "produccion_t": 1,
        "precio_cop_kg": 0,
    })


# ---------------------------------------------------------------- Barra lateral
st.sidebar.title("⚙️ Configuración")
semilla = st.sidebar.number_input("Semilla aleatoria", min_value=0, value=42, step=1)
if st.sidebar.button("🎲 Generar nueva muestra"):
    semilla = int(np.random.default_rng().integers(0, 1_000_000))
    st.session_state["semilla_rand"] = semilla
semilla = st.session_state.get("semilla_rand", semilla)
st.sidebar.caption(f"Semilla en uso: **{semilla}**")

df_total = generar_datos(int(semilla))

st.sidebar.header("Filtros")
cultivos_sel = st.sidebar.multiselect("Cultivo", sorted(df_total["cultivo"].unique()),
                                      default=sorted(df_total["cultivo"].unique()))
deptos_sel = st.sidebar.multiselect("Departamento", sorted(df_total["departamento"].unique()),
                                    default=sorted(df_total["departamento"].unique()))
anio_min, anio_max = int(df_total["anio"].min()), int(df_total["anio"].max())
rango_anio = st.sidebar.slider("Año", anio_min, anio_max, (anio_min, anio_max))

df = df_total[
    df_total["cultivo"].isin(cultivos_sel)
    & df_total["departamento"].isin(deptos_sel)
    & df_total["anio"].between(*rango_anio)
]

# ---------------------------------------------------------------- Encabezado
st.title("🌱 Cultivos en Colombia · Análisis Exploratorio (EDA)")
st.caption("Datos aleatorios generados con fines demostrativos. No corresponden a estadísticas oficiales.")

if df.empty:
    st.warning("No hay datos con los filtros seleccionados.")
    st.stop()

c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Registros", f"{len(df):,}")
c2.metric("Columnas", df.shape[1])
c3.metric("Cultivos", df["cultivo"].nunique())
c4.metric("Departamentos", df["departamento"].nunique())
c5.metric("Valores nulos", int(df.isna().sum().sum()))

tab_datos, tab_resumen, tab_dist, tab_cat, tab_corr, tab_rel = st.tabs(
    ["📋 Datos", "📊 Resumen", "📈 Distribuciones", "🗂️ Categorías", "🔗 Correlaciones", "🔍 Relaciones"]
)

# ---------------------------------------------------------------- Datos
with tab_datos:
    st.subheader("Vista de los datos")
    st.dataframe(df, width="stretch", height=400)
    st.download_button("⬇️ Descargar CSV", df.to_csv(index=False).encode("utf-8"),
                       file_name="cultivos_colombia.csv", mime="text/csv")
    st.subheader("Tipos de datos")
    tipos = pd.DataFrame({"columna": df.columns, "tipo": df.dtypes.astype(str).values,
                          "nulos": df.isna().sum().values,
                          "únicos": df.nunique().values})
    st.dataframe(tipos, width="stretch", hide_index=True)

# ---------------------------------------------------------------- Resumen
with tab_resumen:
    st.subheader("Estadísticas descriptivas (numéricas)")
    st.dataframe(df[COLUMNAS_NUM].describe().T.round(2), width="stretch")

    st.subheader("Valores nulos por columna")
    nulos = df.isna().mean().mul(100).round(2).reset_index()
    nulos.columns = ["columna", "% nulos"]
    fig = px.bar(nulos, x="columna", y="% nulos", text="% nulos")
    st.plotly_chart(fig, width="stretch")

    st.subheader("Producción y rendimiento por cultivo")
    resumen = (df.groupby("cultivo")
                 .agg(registros=("cultivo", "size"),
                      produccion_total_t=("produccion_t", "sum"),
                      rendimiento_medio=("rendimiento_t_ha", "mean"),
                      precio_medio=("precio_cop_kg", "mean"))
                 .round(1).sort_values("produccion_total_t", ascending=False))
    st.dataframe(resumen, width="stretch")

# ---------------------------------------------------------------- Distribuciones
with tab_dist:
    st.subheader("Distribución de una variable numérica")
    col = st.selectbox("Variable", COLUMNAS_NUM, index=COLUMNAS_NUM.index("rendimiento_t_ha"))
    colorear = st.checkbox("Colorear por cultivo", value=False)
    color = "cultivo" if colorear else None

    a, b = st.columns(2)
    a.plotly_chart(px.histogram(df, x=col, color=color, nbins=40, marginal="rug",
                                title=f"Histograma de {col}"), width="stretch")
    b.plotly_chart(px.box(df, y=col, x=color, color=color, points="outliers",
                          title=f"Diagrama de caja de {col}"), width="stretch")

    s = df[col].dropna()
    st.write(f"**Media:** {s.mean():,.2f} · **Mediana:** {s.median():,.2f} · "
             f"**Desv. est.:** {s.std():,.2f} · **Asimetría:** {s.skew():.2f} · "
             f"**Curtosis:** {s.kurt():.2f}")

# ---------------------------------------------------------------- Categorías
with tab_cat:
    a, b = st.columns(2)
    por_cultivo = df["cultivo"].value_counts().reset_index()
    por_cultivo.columns = ["cultivo", "registros"]
    a.plotly_chart(px.bar(por_cultivo, x="cultivo", y="registros",
                          title="Registros por cultivo"), width="stretch")

    por_depto = df["departamento"].value_counts().reset_index()
    por_depto.columns = ["departamento", "registros"]
    b.plotly_chart(px.bar(por_depto, x="registros", y="departamento", orientation="h",
                          title="Registros por departamento"), width="stretch")

    prod = df.groupby(["departamento", "cultivo"], as_index=False)["produccion_t"].sum()
    st.plotly_chart(px.treemap(prod, path=["departamento", "cultivo"], values="produccion_t",
                               title="Producción (t) por departamento y cultivo"),
                    width="stretch")

    evol = df.groupby(["anio", "cultivo"], as_index=False)["produccion_t"].sum()
    st.plotly_chart(px.line(evol, x="anio", y="produccion_t", color="cultivo", markers=True,
                            title="Producción total por año"), width="stretch")

# ---------------------------------------------------------------- Correlaciones
with tab_corr:
    st.subheader("Matriz de correlación (Pearson)")
    corr = df[COLUMNAS_NUM].corr().round(2)
    st.plotly_chart(px.imshow(corr, text_auto=True, color_continuous_scale="RdBu_r",
                              zmin=-1, zmax=1, aspect="auto"), width="stretch")
    st.caption("Esperable en los datos: la temperatura baja con la altitud y la producción "
               "crece con el área sembrada.")

# ---------------------------------------------------------------- Relaciones
with tab_rel:
    st.subheader("Relación entre dos variables")
    x_col, y_col = st.columns(2)
    x = x_col.selectbox("Eje X", COLUMNAS_NUM, index=COLUMNAS_NUM.index("altitud_msnm"))
    y = y_col.selectbox("Eje Y", COLUMNAS_NUM, index=COLUMNAS_NUM.index("temperatura_c"))
    st.plotly_chart(px.scatter(df, x=x, y=y, color="cultivo", hover_data=["departamento", "anio"],
                               opacity=0.7), width="stretch")

    st.subheader("Matriz de dispersión")
    vars_sel = st.multiselect("Variables", COLUMNAS_NUM,
                              default=["altitud_msnm", "temperatura_c", "rendimiento_t_ha", "precio_cop_kg"])
    if len(vars_sel) >= 2:
        st.plotly_chart(px.scatter_matrix(df, dimensions=vars_sel, color="cultivo", height=700),
                        width="stretch")
