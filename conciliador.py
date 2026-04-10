import streamlit as st
import pandas as pd
from io import BytesIO

# Configuración de la página web
st.set_page_config(page_title="Conciliador IVA - Odoo vs ARCA", layout="wide")

st.title("📊 Conciliador de Facturas: Odoo vs ARCA")
st.write("Sube los archivos Excel para cruzar la información por número de factura.")

def extraer_solo_numero(texto):
    """Extrae solo números de la factura para comparar sin errores de formato"""
    if pd.isna(texto): return ""
    numeros = "".join(filter(str.isdigit, str(texto)))
    return str(int(numeros)) if numeros else ""

# 1. CARGA DE ARCHIVOS
col1, col2 = st.columns(2)
with col1:
    file_arca = st.file_uploader("1. Subir archivo ARCA (.xlsx)", type=["xlsx"])
with col2:
    file_odoo = st.file_uploader("2. Subir archivo Odoo (.xlsx)", type=["xlsx"])

if file_arca and file_odoo:
    try:
        df_arca = pd.read_excel(file_arca)
        df_odoo = pd.read_excel(file_odoo)
        
        # Estas son las 13 columnas que pediste para la planilla final
        columnas_finales = [
            'FACTURA', 'FECHA', 'NOMBRE', 'CUIT', 'GRAVADO', 'NO GRAVADO', 
            'IVA 10,5%', 'IVA 21%', 'IVA 27%', 'PERC IVA', 'PERC IIBB', 'GCIA. PERC', 'TOTAL'
        ]

        # PROCESAMIENTO ODOO (Referencia principal de datos detallados)
        # Adaptamos nombres por si el Excel de Odoo viene con puntos o nombres distintos
        df_odoo = df_odoo.rename(columns={
            'FACTURAS': 'FACTURA', 
            'IVA 10.5%': 'IVA 10,5%',
            'IVA 21%': 'IVA 21%',
            'IVA 27%': 'IVA 27%'
        })
        df_odoo['ID_KEY'] = df_odoo['FACTURA'].apply(extraer_solo_numero)

        # PROCESAMIENTO ARCA
        df_arca = df_arca.rename(columns={'FACTURAS': 'FACTURA'})
        df_arca['ID_KEY'] = df_arca['FACTURA'].apply(extraer_solo_numero)
        # En ARCA el IVA es total, lo ponemos en la columna de 21% para que no quede vacía
        if 'IVA' in df_arca.columns:
            df_arca['IVA 21%'] = df_arca['IVA']

        # COMPARACIÓN EXHAUSTIVA POR NÚMERO
        conciliadas = df_odoo[df_odoo['ID_KEY'].isin(df_arca['ID_KEY'])].copy()
        faltan_en_odoo = df_arca[~df_arca['ID_KEY'].isin(df_odoo['ID_KEY'])].copy()
        faltan_en_arca = df_odoo[~df_odoo['ID_KEY'].isin(df_arca['ID_KEY'])].copy()

        # BOTÓN PARA GENERAR EXCEL
        if st.button("🚀 Cruce de facturas y Generar Reporte"):
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                hoja = 'Conciliacion'
                fila_actual = 0

                def escribir_seccion(df, titulo, inicio_fila):
                    if df.empty: return inicio_fila
                    
                    # Aseguramos que existan todas las 13 columnas
                    for col in columnas_finales:
                        if col not in df.columns:
                            df[col] = 0
                    
                    # Título de la sección
                    pd.DataFrame([[titulo]]).to_excel(writer, sheet_name=hoja, startrow=inicio_fila, index=False, header=False)
                    # Datos (ordenados según las 13 columnas)
                    df[columnas_finales].to_excel(writer, sheet_name=hoja, startrow=inicio_fila + 1, index=False)
                    
                    # Suma total de la sección
                    total_seccion = df['TOTAL'].sum()
                    fila_total = inicio_fila + len(df) + 2
                    resumen = [["TOTAL SECCION:", "", "", "", "", "", "", "", "", "", "", "", total_seccion]]
                    pd.DataFrame(resumen).to_excel(writer, sheet_name=hoja, startrow=fila_total, index=False, header=False)
                    
                    return fila_total + 3

                # Escribir los 3 bloques en la misma hoja
                fila_actual = escribir_seccion(conciliadas, "--- FACTURAS ENCONTRADAS EN AMBOS ---", fila_actual)
                fila_actual = escribir_seccion(faltan_en_odoo, "--- FALTAN EN ODOO (ESTÁN EN ARCA) ---", fila_actual)
                fila_actual = escribir_seccion(faltan_en_arca, "--- FALTAN EN ARCA (ESTÁN EN ODOO) ---", fila_actual)

            st.success("✅ ¡Proceso terminado!")
            st.download_button(
                label="📥 Descargar Resultado_Conciliacion.xlsx",
                data=output.getvalue(),
                file_name="Resultado_Conciliacion_IVA.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    except Exception as e:
        st.error(f"Error: {e}")