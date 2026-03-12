
# Streamlit Aging App v4: includes % by count, % by amount, full chart menu
import io
import datetime as dt
import unicodedata
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px

# ----------------------------
# Utils
# ----------------------------
def normalize(name):
    nf=unicodedata.normalize('NFKD',name)
    nf=''.join(c for c in nf if not unicodedata.combining(c))
    nf=nf.strip().lower()
    nf=' '.join(nf.split()).replace(' ','_')
    return nf

def load_excel(f):
    try:return pd.read_excel(f)
    except:pass
    try:f.seek(0);return pd.read_excel(f,engine='openpyxl')
    except:pass
    f.seek(0);return pd.read_excel(f,engine='xlrd')

# ----------------------------
# App
# ----------------------------
def main():
    st.set_page_config(page_title="Aging v4", layout="wide")
    st.title("Clasificación por Bandas + Gráficos (v4)")

    uploaded=st.file_uploader("Subir Excel",type=["xlsx","xls"])
    if not uploaded: st.stop()
    df=load_excel(uploaded)
    if df is None or df.empty: st.stop()

    orig=list(df.columns)
    norm={c:normalize(c) for c in orig}

    # Detect dates
    fdoc=next((o for o,n in norm.items() if n=='fecha_documento'), orig[0])
    fvto=next((o for o,n in norm.items() if n=='fecha_vencimiento'), orig[0])

    rep_date=st.date_input("Fecha reporte", dt.date.today())
    base=st.radio("Base",["Antigüedad (fecha_documento)","Vencidas (fecha_vencimiento)"])

    col1,col2=st.columns(2)
    sel_fdoc=col1.selectbox("Fecha factura", orig, index=orig.index(fdoc))
    sel_fvto=col2.selectbox("Fecha vencimiento", orig, index=orig.index(fvto))

    fdoc=pd.to_datetime(df[sel_fdoc],errors='coerce',dayfirst=True)
    fvto=pd.to_datetime(df[sel_fvto],errors='coerce',dayfirst=True)
    rep=pd.Timestamp(rep_date)

    dias_antig=(rep-fdoc).dt.days.clip(lower=0)
    dias_venc=(rep-fvto).dt.days
    dias_venc_pos=dias_venc.clip(lower=0)

    dfw=df.copy()
    if base.startswith("Antigüedad"):
        dfw['dias_clasificar']=dias_antig
    else:
        dfw['dias_clasificar']=dias_venc_pos

    bins=[-np.inf,30,60,90,120,180,365,np.inf]
    labels=['≤30','31–60','61–90','91–120','120–180','181–364','≥365']
    dfw['banda']=pd.cut(dfw['dias_clasificar'],bins=bins,labels=labels,right=False)

    # Summary with %
    st.subheader("Resumen por banda")
    monto_sel=st.selectbox("Monto a sumar (opcional)",["(ninguno)"]+orig)
    if monto_sel!="(ninguno)":
        m=pd.to_numeric(dfw[monto_sel],errors='coerce')
        tmp=dfw.assign(_m=m).groupby('banda').agg(n=('banda','size'),monto_total=('_m','sum')).reindex(labels)
        tmp['%n']=tmp['n']/tmp['n'].sum()*100
        tmp['%monto']=tmp['monto_total']/tmp['monto_total'].sum()*100
    else:
        tmp=dfw.groupby('banda').size().rename('n').to_frame().reindex(labels)
        tmp['%n']=tmp['n']/tmp['n'].sum()*100
    st.dataframe(tmp,use_container_width=True)

    # Chart Menu
    st.subheader("Menú de Gráficos")
    g=st.selectbox("Selecciona gráfico",[
        "Barras: Cantidad por banda",
        "Barras: Monto por banda",
        "Circular: % por cantidad",
        "Circular: % por monto",
        "Barras + línea (dual axis simulado)",
        "Histograma de días",
        "Barras por proveedor",
        "Heatmap proveedor vs banda"
    ])

    if g.startswith("Barras: Cantidad"):
        fig=px.bar(tmp, x=tmp.index, y='n', title="Cantidad por Banda")
        st.plotly_chart(fig,use_container_width=True)
    elif g.startswith("Barras: Monto") and 'monto_total' in tmp.columns:
        fig=px.bar(tmp, x=tmp.index, y='monto_total', title="Monto por Banda")
        st.plotly_chart(fig,use_container_width=True)
    elif g.startswith("Circular: % por cantidad"):
        fig=px.pie(tmp, names=tmp.index, values='%n', title="% por Cantidad")
        st.plotly_chart(fig,use_container_width=True)
    elif g.startswith("Circular: % por monto") and '%monto' in tmp.columns:
        fig=px.pie(tmp, names=tmp.index, values='%monto', title="% por Monto")
        st.plotly_chart(fig,use_container_width=True)
    elif g.startswith("Barras + línea") and 'monto_total' in tmp.columns:
        fig=px.bar(tmp, x=tmp.index, y='monto_total')
        fig2=px.line(tmp, x=tmp.index, y='%n')
        for d in fig2.data: fig.add_trace(d)
        fig.update_layout(title="Monto + % Cantidad")
        st.plotly_chart(fig,use_container_width=True)
    elif g.startswith("Histograma"):
        fig=px.histogram(dfw, x='dias_clasificar')
        st.plotly_chart(fig,use_container_width=True)
    elif g.startswith("Barras por proveedor"):
        if 'vendor_name' in norm.values():
            prov=[o for o,n in norm.items() if n=='vendor_name'][0]
            t=dfw.groupby(prov).size().sort_values(ascending=False).head(20)
            fig=px.bar(t,title="Top 20 Proveedores por Cantidad")
            st.plotly_chart(fig,use_container_width=True)
        else:
            st.info("No existe columna vendor_name")
    elif g.startswith("Heatmap"):
        if 'vendor_name' in norm.values():
            prov=[o for o,n in norm.items() if n=='vendor_name'][0]
            pivot=pd.crosstab(dfw[prov],dfw['banda'])
            fig=px.imshow(pivot,title="Heatmap Proveedor vs Banda")
            st.plotly_chart(fig,use_container_width=True)
        else:
            st.info("No existe vendor_name")

    # Export
    out=io.BytesIO()
    with pd.ExcelWriter(out,engine='openpyxl') as w:
        dfw.to_excel(w,index=False,sheet_name='clasificado')
        tmp.to_excel(w,sheet_name='resumen')
    out.seek(0)
    st.download_button("Descargar Excel",out,"resultado_v4.xlsx")

if __name__=='__main__': main()
