
# Streamlit Aging App v5.2 – Antigüedad desde fecha_recepcion + Monto USD obligatorio + Heatmap mejorado
import io
import datetime as dt
import unicodedata
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px

# ==========================
# Utilidades
# ==========================
def normalize(name:str)->str:
    if not isinstance(name,str):
        name = str(name)
    nf = unicodedata.normalize('NFKD', name)
    nf = ''.join(c for c in nf if not unicodedata.combining(c))
    nf = nf.strip().lower()
    nf = ' '.join(nf.split()).replace(' ', '_')
    return nf

def load_excel(f):
    """Carga .xlsx/.xls con fallback de engine."""
    try:
        return pd.read_excel(f)
    except Exception:
        try:
            f.seek(0); return pd.read_excel(f, engine='openpyxl')
        except Exception:
            f.seek(0); return pd.read_excel(f, engine='xlrd')

# ==========================
# App
# ==========================
def main():
    st.set_page_config(page_title="Aging v5.2", layout="wide")
    st.title("Clasificación por Bandas + Gráficos (v5.2)")

    # --- Carga de archivo ---
    uploaded = st.file_uploader("Subir Excel (.xlsx o .xls)", type=["xlsx","xls"])
    if not uploaded:
        st.info("Sube un archivo para iniciar el análisis.")
        st.stop()

    df = load_excel(uploaded)
    if df is None or df.empty:
        st.error("No se pudo leer el archivo o está vacío.")
        st.stop()

    st.subheader("Vista previa")
    st.dataframe(df.head(20), use_container_width=True)

    orig = list(df.columns)
    norm = {c: normalize(c) for c in orig}

    # --- Detección de columnas de fecha ---
    # Regla: para ANTIGÜEDAD la base por defecto es fecha_recepcion
    f_recep_default = next((o for o,n in norm.items() if n == 'fecha_recepcion'), orig[0])
    f_vto_default   = next((o for o,n in norm.items() if n == 'fecha_vencimiento'), orig[0])

    rep_date = st.date_input("Fecha de emisión del reporte", dt.date.today())
    base = st.radio("Base de cálculo", [
        "Antigüedad (fecha_recepcion)",
        "Vencidas (fecha_vencimiento)"
    ], index=0)

    c1, c2 = st.columns(2)
    sel_frecep = c1.selectbox("Columna de *fecha de recepción*", orig, index=orig.index(f_recep_default))
    sel_fvto   = c2.selectbox("Columna de *fecha de vencimiento*", orig, index=orig.index(f_vto_default))

    # Parseo de fechas (dd/mm/aaaa es común)
    f_recep = pd.to_datetime(df[sel_frecep], errors='coerce', dayfirst=True)
    f_vto   = pd.to_datetime(df[sel_fvto], errors='coerce', dayfirst=True)

    rep = pd.Timestamp(rep_date)

    # --- Cálculo de días ---
    # Antigüedad desde fecha_recepcion (nunca negativa)
    dias_antig = (rep - f_recep).dt.days.clip(lower=0)
    # Días vencidos desde fecha_vencimiento (no vencidos = 0 para bandas)
    dias_venc  = (rep - f_vto).dt.days
    dias_venc_pos = dias_venc.clip(lower=0)

    dfw = df.copy()
    if base.startswith("Antigüedad"):
        dfw['dias_clasificar'] = dias_antig
        dfw['base_calculo'] = 'antiguedad_desde_fecha_recepcion'
    else:
        dfw['dias_clasificar'] = dias_venc_pos
        dfw['base_calculo'] = 'vencida_desde_fecha_vencimiento'

    # --- Bandas ---
    bins   = [-np.inf, 30, 60, 90, 120, 180, 365, np.inf]
    labels = ['≤30','31–60','61–90','91–120','120–180','181–364','≥365']
    dfw['banda'] = pd.cut(dfw['dias_clasificar'], bins=bins, labels=labels, right=False)

    # ===============================
    # Monto en dólares (monto_us) OBLIGATORIO
    # ===============================
    col_monto_us = None
    for c, n in norm.items():
        if n == 'monto_us':
            col_monto_us = c
            break

    if col_monto_us is None:
        st.error("❌ No existe la columna 'monto_us' en el archivo. Es obligatoria para el análisis.")
        st.stop()

    st.success(f"Usando automáticamente el monto en dólares: **{col_monto_us}**")

    m = pd.to_numeric(dfw[col_monto_us], errors='coerce')

    # --- Resumen por banda con % de cantidad y % de monto ---
    st.subheader("Resumen por banda")
    tmp = (
        dfw.assign(_m=m)
          .groupby('banda', observed=True)
          .agg(n=('banda','size'), monto_total=('_m','sum'))
          .reindex(labels)
    )
    tmp['%n']     = (tmp['n'] / tmp['n'].sum() * 100).fillna(0)
    tmp['%monto'] = (tmp['monto_total'] / tmp['monto_total'].sum() * 100).fillna(0)

    st.dataframe(tmp, use_container_width=True)

    # --- Menú de gráficos ---
    st.subheader("Menú de Gráficos (v5.2)")
    g = st.selectbox("Selecciona gráfico", [
        "Barras: Cantidad por banda",
        "Barras: Monto por banda",
        "Circular: % por cantidad",
        "Circular: % por monto",
        "Barras + línea",
        "Histograma de días",
        "Barras por proveedor",
        "Heatmap proveedor vs banda (mejorado)"
    ])

    # --- Gráficos ---
    if g == "Barras: Cantidad por banda":
        fig = px.bar(tmp, x=tmp.index, y='n', title="Cantidad por Banda")
        st.plotly_chart(fig, use_container_width=True)

    elif g == "Barras: Monto por banda":
        fig = px.bar(tmp, x=tmp.index, y='monto_total', title="Monto (USD) por Banda")
        st.plotly_chart(fig, use_container_width=True)

    elif g == "Circular: % por cantidad":
        fig = px.pie(tmp, names=tmp.index, values='%n', title="Participación (%n) por Banda")
        st.plotly_chart(fig, use_container_width=True)

    elif g == "Circular: % por monto":
        fig = px.pie(tmp, names=tmp.index, values='%monto', title="Participación (%monto) por Banda")
        st.plotly_chart(fig, use_container_width=True)

    elif g == "Barras + línea":
        # Barras de monto USD + línea de %n
        fig = px.bar(tmp, x=tmp.index, y='monto_total', title="Monto (USD) + % Cantidad")
        fig2 = px.line(tmp, x=tmp.index, y='%n')
        for d in fig2.data:
            fig.add_trace(d)
        st.plotly_chart(fig, use_container_width=True)

    elif g == "Histograma de días":
        fig = px.histogram(dfw, x='dias_clasificar', nbins=40, title="Distribución de días clasificados")
        st.plotly_chart(fig, use_container_width=True)

    elif g == "Barras por proveedor":
        # Buscar vendor_name
        prov_col = next((o for o,n in norm.items() if n=='vendor_name'), None)
        if prov_col is not None:
            t = dfw.groupby(prov_col).size().sort_values(ascending=False).head(20)
            fig = px.bar(t, title="Top 20 Proveedores por Cantidad")
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("No existe columna vendor_name en el archivo cargado.")

    elif g == "Heatmap proveedor vs banda (mejorado)":
        prov_col = next((o for o,n in norm.items() if n=='vendor_name'), None)
        if prov_col is not None:
            pivot = pd.crosstab(dfw[prov_col], dfw['banda'])
            fig = px.imshow(
                pivot,
                labels=dict(x="Banda de vencimiento", y="Proveedor", color="Cantidad"),
                title="Heatmap Proveedor vs Banda",
                color_continuous_scale="Blues",
                aspect='auto'
            )
            fig.update_layout(
                height=max(600, len(pivot) * 25),
                width=1300,
                margin=dict(l=250, r=60, t=80, b=80)
            )
            fig.update_xaxes(tickangle=0)
            fig.update_yaxes(automargin=True)
            st.plotly_chart(fig, use_container_width=False)
        else:
            st.info("No existe columna vendor_name en el archivo cargado.")

    # --- Exportación ---
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as w:
        dfw.to_excel(w, index=False, sheet_name='clasificado')
        tmp.to_excel(w, sheet_name='resumen')
        params = pd.DataFrame({
            'parametro': ['fecha_reporte','base_calculo','col_monto'],
            'valor': [str(rep_date), dfw['base_calculo'].iloc[0] if not dfw.empty else '', col_monto_us]
        })
        params.to_excel(w, index=False, sheet_name='parametros')
    out.seek(0)

    st.download_button("Descargar Excel (v5.2)", out, "resultado_v52.xlsx")

if __name__ == '__main__':
    main()
