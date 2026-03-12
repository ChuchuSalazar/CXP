
# Streamlit Aging App v5.5 – Antigüedad desde fecha_recepcion + monto_us obligatorio
# – Resumen pivotado con columna de TOTALES (diseño solicitado)
# – Gráfico inicial: barras USD con rótulo del % por monto
# – Menú completo de gráficos + heatmap mejorado

import io
import datetime as dt
import unicodedata
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px

# --------------------
# Utilidades
# --------------------

def normalize(name: str) -> str:
    if not isinstance(name, str):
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
            f.seek(0)
        except Exception:
            pass
        try:
            return pd.read_excel(f, engine='openpyxl')
        except Exception:
            try:
                f.seek(0)
            except Exception:
                pass
            return pd.read_excel(f, engine='xlrd')


# --------------------
# App
# --------------------

def main():
    st.set_page_config(page_title='Aging v5.5', layout='wide')
    st.title('Clasificación por Bandas + Gráficos (v5.5)')

    # 1) Entrada: no se carga nada por defecto
    uploaded = st.file_uploader('Subir Excel (.xlsx o .xls)', type=['xlsx', 'xls'])
    if not uploaded:
        st.info('⌛ Esperando archivo... Nada se calcula hasta subir un Excel.')
        st.stop()

    # 2) Carga y vista previa
    df = load_excel(uploaded)
    if df is None or df.empty:
        st.error('No se pudo leer el archivo o está vacío.')
        st.stop()

    st.subheader('Vista previa')
    st.dataframe(df.head(15), use_container_width=True)

    # 3) Normalización de encabezados
    orig = list(df.columns)
    norm = {c: normalize(c) for c in orig}

    # 4) Columnas de fecha (base = fecha_recepcion)
    col_recep = next((o for o, n in norm.items() if n == 'fecha_recepcion'), orig[0])
    col_vto = next((o for o, n in norm.items() if n == 'fecha_vencimiento'), orig[0])

    rep_date = st.date_input('Fecha de reporte', dt.date.today())
    rep = pd.Timestamp(rep_date)

    frec = pd.to_datetime(df[col_recep], errors='coerce', dayfirst=True)
    fvto = pd.to_datetime(df[col_vto], errors='coerce', dayfirst=True)

    # 5) Cálculo de días (antigüedad desde fecha_recepcion)
    dias_antig = (rep - frec).dt.days.clip(lower=0)

    dfw = df.copy()
    dfw['dias_clasificar'] = dias_antig
    dfw['base_calculo'] = 'antiguedad_desde_fecha_recepcion'

    # 6) Bandas
    bins = [-np.inf, 30, 60, 90, 120, 180, 365, np.inf]
    labels = ['≤30', '31–60', '61–90', '91–120', '120–180', '181–364', '≥365']
    dfw['banda'] = pd.cut(dfw['dias_clasificar'], bins=bins, labels=labels, right=False)

    # 7) monto_us obligatorio
    col_us = next((o for o, n in norm.items() if n == 'monto_us'), None)
    if col_us is None:
        st.error('❌ La columna "monto_us" no existe. Es obligatoria para el análisis.')
        st.stop()
    m = pd.to_numeric(dfw[col_us], errors='coerce')

    # 8) Resumen por banda + porcentajes
    tmp = (
        dfw.assign(_m=m)
          .groupby('banda', observed=True)
          .agg(n=('banda', 'size'), monto_total=('_m', 'sum'))
          .reindex(labels)
    )
    total_n = int(tmp['n'].sum()) if tmp['n'].sum() == tmp['n'].sum() else 0
    total_monto = float(tmp['monto_total'].sum()) if tmp['monto_total'].sum() == tmp['monto_total'].sum() else 0.0

    # Manejo robusto de división por cero
    tmp['%n'] = np.where(total_n > 0, (tmp['n'] / total_n) * 100, 0.0)
    tmp['%monto'] = np.where(total_monto > 0, (tmp['monto_total'] / total_monto) * 100, 0.0)

    # 9) Tabla pivotada CON columna TOTALES (valores numéricos para Excel)
    tabla_numeric = pd.DataFrame({
        '≤30':     [tmp.loc['≤30', 'n'],     tmp.loc['≤30', 'monto_total'],     tmp.loc['≤30', '%n'],     tmp.loc['≤30', '%monto']],
        '31–60':   [tmp.loc['31–60', 'n'],   tmp.loc['31–60', 'monto_total'],   tmp.loc['31–60', '%n'],   tmp.loc['31–60', '%monto']],
        '61–90':   [tmp.loc['61–90', 'n'],   tmp.loc['61–90', 'monto_total'],   tmp.loc['61–90', '%n'],   tmp.loc['61–90', '%monto']],
        '91–120':  [tmp.loc['91–120', 'n'],  tmp.loc['91–120', 'monto_total'],  tmp.loc['91–120', '%n'],  tmp.loc['91–120', '%monto']],
        '120–180': [tmp.loc['120–180', 'n'], tmp.loc['120–180', 'monto_total'], tmp.loc['120–180', '%n'], tmp.loc['120–180', '%monto']],
        '181–364': [tmp.loc['181–364', 'n'], tmp.loc['181–364', 'monto_total'], tmp.loc['181–364', '%n'], tmp.loc['181–364', '%monto']],
        '≥365':    [tmp.loc['≥365', 'n'],    tmp.loc['≥365', 'monto_total'],    tmp.loc['≥365', '%n'],    tmp.loc['≥365', '%monto']],
        'totales': [total_n,                   total_monto,                        100.00,                   100.00]
    }, index=['Cant. De Fact', 'Total US$', '%n', '%monto'])

    # 10) Tabla formateada para pantalla (miles y coma decimal; % con 2 decimales + '%')
    def fmt_monto(x):
        return f"{x:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')
    def fmt_pct(x):
        return f"{x:.2f}%"

    tabla_fmt = tabla_numeric.copy()
    for col in tabla_fmt.columns:
        # Montos
        tabla_fmt.loc['Total US$', col] = fmt_monto(float(tabla_fmt.loc['Total US$', col]))
        # %
        tabla_fmt.loc['%n', col] = fmt_pct(float(tabla_fmt.loc['%n', col]))
        tabla_fmt.loc['%monto', col] = fmt_pct(float(tabla_fmt.loc['%monto', col]))
        # Cantidades (enteros sin separador)
        try:
            tabla_fmt.loc['Cant. De Fact', col] = int(round(float(tabla_fmt.loc['Cant. De Fact', col])))
        except Exception:
            pass

    st.subheader('Resumen pivotado (formato final)')
    st.dataframe(tabla_fmt, use_container_width=True)

    # 11) Gráfico inicial: barras USD con rótulo del % por monto
    st.subheader('Distribución de bandas en USD (con % sobre monto)')
    perc_labels = (tmp['%monto'].round(2).astype(str) + '%').tolist()
    fig_init = px.bar(
        tmp.reset_index(),
        x='banda', y='monto_total',
        text=perc_labels,
        title='Monto (USD) por Banda con % del total'
    )
    fig_init.update_traces(textposition='outside')
    fig_init.update_layout(yaxis_title='Monto (USD)', xaxis_title='Banda', uniformtext_minsize=10, uniformtext_mode='show')
    fig_init.update_yaxes(tickformat=',.2f')
    st.plotly_chart(fig_init, use_container_width=True)

    # 12) Menú completo de gráficos (batería completa)
    st.subheader('Menú de Gráficos')
    g = st.selectbox('Selecciona gráfico', [
        'Barras: Cantidad por banda',
        'Barras: Monto por banda',
        'Circular: % por cantidad',
        'Circular: % por monto',
        'Barras + línea (Monto USD + % Cantidad)',
        'Histograma de días',
        'Barras por proveedor (Top 20)',
        'Heatmap proveedor vs banda (mejorado)'
    ])

    if g == 'Barras: Cantidad por banda':
        fig = px.bar(tmp, x=tmp.index, y='n', title='Cantidad por Banda')
        st.plotly_chart(fig, use_container_width=True)

    elif g == 'Barras: Monto por banda':
        fig = px.bar(tmp, x=tmp.index, y='monto_total', title='Monto (USD) por Banda')
        fig.update_yaxes(tickformat=',.2f')
        st.plotly_chart(fig, use_container_width=True)

    elif g == 'Circular: % por cantidad':
        fig = px.pie(tmp, names=tmp.index, values='%n', title='% por Cantidad')
        st.plotly_chart(fig, use_container_width=True)

    elif g == 'Circular: % por monto':
        fig = px.pie(tmp, names=tmp.index, values='%monto', title='% por Monto (USD)')
        st.plotly_chart(fig, use_container_width=True)

    elif g == 'Barras + línea (Monto USD + % Cantidad)':
        fig = px.bar(tmp, x=tmp.index, y='monto_total')
        fig2 = px.line(tmp, x=tmp.index, y='%n')
        for d in fig2.data:
            fig.add_trace(d)
        fig.update_layout(title='Monto USD + % Cantidad')
        fig.update_yaxes(tickformat=',.2f')
        st.plotly_chart(fig, use_container_width=True)

    elif g == 'Histograma de días':
        fig = px.histogram(dfw, x='dias_clasificar', nbins=40, title='Distribución de días clasificados')
        st.plotly_chart(fig, use_container_width=True)

    elif g == 'Barras por proveedor (Top 20)':
        prov_col = next((o for o, n in norm.items() if n == 'vendor_name'), None)
        if prov_col is not None:
            t = dfw.groupby(prov_col).size().sort_values(ascending=False).head(20)
            fig = px.bar(t, title='Top 20 Proveedores por Cantidad')
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info('No existe columna vendor_name en el archivo cargado.')

    elif g == 'Heatmap proveedor vs banda (mejorado)':
        prov_col = next((o for o, n in norm.items() if n == 'vendor_name'), None)
        if prov_col is not None:
            pivot = pd.crosstab(dfw[prov_col], dfw['banda'])
            fig = px.imshow(
                pivot,
                labels=dict(x='Banda de vencimiento', y='Proveedor', color='Cantidad'),
                title='Heatmap Proveedor vs Banda',
                color_continuous_scale='Blues',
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
            st.info('No existe columna vendor_name en el archivo cargado.')

    # 13) Exportación Excel (clasificado + resumen pivot con totales)
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as writer:
        dfw.to_excel(writer, index=False, sheet_name='clasificado')
        tabla_numeric.to_excel(writer, sheet_name='resumen_pivot')

        # Formato de números en Excel (usando openpyxl)
        ws = writer.sheets['resumen_pivot']
        # Determinar rangos: fila 1 = header; fila 2..5 = nuestras filas
        # Columnas: A = índice, B..H = bandas, I = totales
        from openpyxl.styles import numbers
        first_data_row = 2
        rows_map = {
            'Cant. De Fact': first_data_row,
            'Total US$': first_data_row + 1,
            '%n': first_data_row + 2,
            '%monto': first_data_row + 3
        }
        # Column indices: B=2 .. (2+len(labels)) for bandas, then +1 for totales
        start_col = 2
        end_col = start_col + len(labels)  # hasta '≥365'
        total_col = end_col + 1            # columna 'totales'

        # Formatear cantidades (enteros)
        for c in range(start_col, total_col + 1):
            ws.cell(row=rows_map['Cant. De Fact'], column=c).number_format = '0'
        # Formatear montos
        for c in range(start_col, total_col + 1):
            ws.cell(row=rows_map['Total US$'], column=c).number_format = '#,##0.00'
        # Formatear porcentajes (como número con 2 decimales, sin símbolo %)
        for c in range(start_col, total_col + 1):
            ws.cell(row=rows_map['%n'], column=c).number_format = '0.00'
            ws.cell(row=rows_map['%monto'], column=c).number_format = '0.00'

    out.seek(0)
    st.download_button('Descargar Excel (v5.5)', out, 'resultado_v55.xlsx')


if __name__ == '__main__':
    main()
