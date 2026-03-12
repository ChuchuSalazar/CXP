# Streamlit Aging App v5.3 – Antigüedad desde fecha_recepcion + Monto USD obligatorio + Resumen pivotado
import io
import datetime as dt
import unicodedata
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px


def normalize(name: str) -> str:
    if not isinstance(name, str):
        name = str(name)
    nf = unicodedata.normalize("NFKD", name)
    nf = "".join(c for c in nf if not unicodedata.combining(c))
    nf = nf.strip().lower()
    nf = " ".join(nf.split()).replace(" ", "_")
    return nf


def load_excel(f):
    try:
        return pd.read_excel(f)
    except:
        try:
            f.seek(0)
            return pd.read_excel(f, engine="openpyxl")
        except:
            f.seek(0)
            return pd.read_excel(f, engine="xlrd")


def main():
    st.set_page_config(page_title="Aging v5.3", layout="wide")
    st.title("Clasificación por Bandas de Vencimientos + Gráficos (v5.3)")

    uploaded = st.file_uploader("Subir Excel (.xlsx o .xls)", type=["xlsx", "xls"])
    if not uploaded:
        st.info("⌛ Esperando archivo... Nada se calcula hasta subir un Excel.")
        st.stop()

    df = load_excel(uploaded)
    if df is None or df.empty:
        st.error("No se pudo leer el archivo.")
        st.stop()

    st.subheader("Vista previa")
    st.dataframe(df.head(15), use_container_width=True)

    orig = list(df.columns)
    norm = {c: normalize(c) for c in orig}

    col_recep = next((o for o, n in norm.items() if n == "fecha_recepcion"), orig[0])
    col_vto = next((o for o, n in norm.items() if n == "fecha_vencimiento"), orig[0])

    rep_date = st.date_input("Fecha de reporte", dt.date.today())
    rep = pd.Timestamp(rep_date)

    frec = pd.to_datetime(df[col_recep], errors="coerce", dayfirst=True)
    fvto = pd.to_datetime(df[col_vto], errors="coerce", dayfirst=True)

    dias_antig = (rep - frec).dt.days.clip(lower=0)

    dfw = df.copy()
    dfw["dias_clasificar"] = dias_antig
    dfw["base_calculo"] = "antiguedad_desde_fecha_recepcion"

    bins = [-np.inf, 30, 60, 90, 120, 180, 365, np.inf]
    labels = ["≤30", "31–60", "61–90", "91–120", "120–180", "181–364", "≥365"]
    dfw["banda"] = pd.cut(dfw["dias_clasificar"], bins=bins, labels=labels, right=False)

    col_us = next((o for o, n in norm.items() if n == "monto_us"), None)
    if col_us is None:
        st.error("❌ La columna monto_us es obligatoria.")
        st.stop()

    m = pd.to_numeric(dfw[col_us], errors="coerce")

    tmp = (
        dfw.assign(_m=m)
        .groupby("banda", observed=True)
        .agg(n=("banda", "size"), monto_total=("_m", "sum"))
        .reindex(labels)
    )
    tmp["%n"] = (tmp["n"] / tmp["n"].sum() * 100).fillna(0)
    tmp["%monto"] = (tmp["monto_total"] / tmp["monto_total"].sum() * 100).fillna(0)

    def fmt_monto(x):
        return f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    def fmt_pct(x):
        return f"{x:.2f}%"

    tabla = pd.DataFrame(
        {
            "≤30": [
                tmp.loc["≤30", "n"],
                tmp.loc["≤30", "monto_total"],
                tmp.loc["≤30", "%n"],
                tmp.loc["≤30", "%monto"],
            ],
            "31–60": [
                tmp.loc["31–60", "n"],
                tmp.loc["31–60", "monto_total"],
                tmp.loc["31–60", "%n"],
                tmp.loc["31–60", "%monto"],
            ],
            "61–90": [
                tmp.loc["61–90", "n"],
                tmp.loc["61–90", "monto_total"],
                tmp.loc["61–90", "%n"],
                tmp.loc["61–90", "%monto"],
            ],
            "91–120": [
                tmp.loc["91–120", "n"],
                tmp.loc["91–120", "monto_total"],
                tmp.loc["91–120", "%n"],
                tmp.loc["91–120", "%monto"],
            ],
            "120–180": [
                tmp.loc["120–180", "n"],
                tmp.loc["120–180", "monto_total"],
                tmp.loc["120–180", "%n"],
                tmp.loc["120–180", "%monto"],
            ],
            "181–364": [
                tmp.loc["181–364", "n"],
                tmp.loc["181–364", "monto_total"],
                tmp.loc["181–364", "%n"],
                tmp.loc["181–364", "%monto"],
            ],
            "≥365": [
                tmp.loc["≥365", "n"],
                tmp.loc["≥365", "monto_total"],
                tmp.loc["≥365", "%n"],
                tmp.loc["≥365", "%monto"],
            ],
        },
        index=["n", "monto_total", "%n", "%monto"],
    )

    tabla_fmt = tabla.copy()
    for c in tabla_fmt.columns:
        tabla_fmt.loc["monto_total", c] = fmt_monto(tabla_fmt.loc["monto_total", c])
        tabla_fmt.loc["%n", c] = fmt_pct(tabla_fmt.loc["%n", c])
        tabla_fmt.loc["%monto", c] = fmt_pct(tabla_fmt.loc["%monto", c])

    st.subheader("Resumen pivotado (formato final)")
    st.dataframe(tabla_fmt, use_container_width=True)

    # EXPORT EXCEL
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        dfw.to_excel(w, index=False, sheet_name="clasificado")
        tabla.to_excel(w, sheet_name="resumen_pivot")
    out.seek(0)
    st.download_button(
        "Descargar Excel (v5.3)", data=out, file_name="resultado_v53.xlsx"
    )


if __name__ == "__main__":
    main()
