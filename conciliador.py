import streamlit as st
import pandas as pd
import re
import unicodedata
from io import BytesIO
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Conciliador IVA - Odoo vs ARCA", page_icon="📊", layout="wide")

st.title("📊 Conciliador de Comprobantes: Odoo vs ARCA")
st.markdown("Sube directamente las planillas originales descargadas de ARCA y Odoo sin modificar.")

def limpiar_cuit(val):
    if pd.isna(val): return ""
    return re.sub(r'\D', '', str(val))

def normalizar_texto(txt):
    if pd.isna(txt): return ""
    txt = str(txt).upper().strip()
    txt = ''.join(c for c in unicodedata.normalize('NFD', txt) if unicodedata.category(c) != 'Mn')
    txt = re.sub(r'[^A-Z0-9\s]', '', txt)
    return txt

def extraer_pv_nro_enteros(texto):
    """
    Extrae Punto de Venta y Número convertidos a enteros (quita todos los ceros a la izquierda)
    Ejemplo: 'FA-A 01064-01175350' -> ('1064', '1175350')
             '1064-1175350'        -> ('1064', '1175350')
    """
    if pd.isna(texto): return ("", "")
    match = re.search(r'(\d+)\D+(\d+)', str(texto))
    if match:
        try:
            pv = str(int(match.group(1)))
            nro = str(int(match.group(2)))
            return (pv, nro)
        except:
            pass
    match_single = re.search(r'(\d+)', str(texto))
    if match_single:
        try:
            return ("", str(int(match_single.group(1))))
        except:
            pass
    return ("", "")

def leer_excel_directo(archivo):
    encabezados_clave = {'FACTURA', 'FACTURAS', 'FECHA', 'CUIT'}
    for fila in range(10):
        archivo.seek(0)
        muestra = pd.read_excel(archivo, skiprows=fila, nrows=0)
        nombres = {
            re.sub(r'[^A-Z0-9]', '', str(col).upper())
            for col in muestra.columns
        }
        if len(encabezados_clave.intersection(nombres)) >= 3:
            archivo.seek(0)
            df = pd.read_excel(archivo, skiprows=fila)
            break
    else:
        archivo.seek(0)
        df = pd.read_excel(archivo)

    equivalencias = {
        'FACTURA': 'FACTURA',
        'FACTURAS': 'FACTURA',
        'FECHA': 'FECHA',
        'NOMBRE': 'NOMBRE',
        'CUIT': 'CUIT',
        'GRAVADO': 'GRAVADO',
        'NOGRAVADO': 'NO GRAVADO',
        'IVA': 'IVA 21%',
        'TOTAL': 'TOTAL'
    }
    renombres = {}
    for columna in df.columns:
        clave = re.sub(r'[^A-Z0-9]', '', str(columna).upper())
        if clave in equivalencias:
            renombres[columna] = equivalencias[clave]
    return df.rename(columns=renombres)

# 1. CARGA DE ARCHIVOS DIRECTOS
col1, col2 = st.columns(2)
with col1:
    file_arca = st.file_uploader("1. Sube el archivo directo de ARCA (.xlsx)", type=["xlsx"])
with col2:
    file_odoo = st.file_uploader("2. Sube el archivo directo de Odoo (.xlsx)", type=["xlsx"])

if file_arca and file_odoo:
    try:
        df_arca_raw = leer_excel_directo(file_arca)
        df_odoo_raw = leer_excel_directo(file_odoo)

        columnas_finales = [
            'FACTURA', 'FECHA', 'NOMBRE', 'CUIT', 'GRAVADO', 'NO GRAVADO', 
            'IVA 10,5%', 'IVA 21%', 'IVA 27%', 'PERC IVA', 'PERC IIBB', 'GCIA. PERC', 'TOTAL'
        ]

        # -------------------------------------------------------------
        # 2. PROCESAR ODOO
        # -------------------------------------------------------------
        df_odoo = df_odoo_raw.copy()
        col_factura_odoo = df_odoo.columns[0]
        
        df_odoo = df_odoo.rename(columns={
            col_factura_odoo: 'FACTURA',
            'Fecha': 'FECHA',
            'Nombre': 'NOMBRE',
            'CUIT': 'CUIT',
            'Gravado': 'GRAVADO',
            'No gravado': 'NO GRAVADO',
            'IVA 10,5%': 'IVA 10,5%',
            'IVA 21%': 'IVA 21%',
            'IVA 27%': 'IVA 27%',
            'Perc. IVA': 'PERC IVA',
            'Perc. IIBB': 'PERC IIBB',
            'Gcia. perc.': 'GCIA. PERC',
            'Total': 'TOTAL'
        })

        for columna, valor in [('NOMBRE', ''), ('CUIT', ''), ('FECHA', '')]:
            if columna not in df_odoo.columns:
                df_odoo[columna] = valor

        idx_total = df_odoo[df_odoo['FACTURA'].astype(str).str.strip().str.lower() == 'total'].index
        if len(idx_total) > 0:
            df_odoo = df_odoo.loc[:idx_total[0]-1].copy()

        df_odoo = df_odoo[df_odoo['FACTURA'].notna() & (df_odoo['FACTURA'].astype(str).str.strip() != "")].copy()
        
        for c in ['GRAVADO', 'NO GRAVADO', 'IVA 10,5%', 'IVA 21%', 'IVA 27%', 'PERC IVA', 'PERC IIBB', 'GCIA. PERC', 'TOTAL']:
            if c in df_odoo.columns:
                df_odoo[c] = pd.to_numeric(df_odoo[c], errors='coerce').fillna(0)
            else:
                df_odoo[c] = 0

        df_odoo['CUIT_CLEAN'] = df_odoo['CUIT'].apply(limpiar_cuit)
        df_odoo['NOMBRE_NORM'] = df_odoo['NOMBRE'].apply(normalizar_texto)
        
        pv_nro_odoo = df_odoo['FACTURA'].apply(extraer_pv_nro_enteros)
        df_odoo['PV'] = [x[0] for x in pv_nro_odoo]
        df_odoo['NRO'] = [x[1] for x in pv_nro_odoo]
        df_odoo['KEY_PV_NRO'] = df_odoo['PV'] + "_" + df_odoo['NRO']

        # -------------------------------------------------------------
        # 3. PROCESAR ARCA
        # -------------------------------------------------------------
        df_arca = df_arca_raw.copy()

        col_pv = [c for c in df_arca.columns if 'Punto de Venta' in str(c)]
        col_nro = [c for c in df_arca.columns if 'Número Desde' in str(c) or 'Numero Desde' in str(c)]

        def armar_factura_arca(row):
            try:
                pv_val = row[col_pv[0]] if col_pv else row.iloc[2]
                nro_val = row[col_nro[0]] if col_nro else row.iloc[3]
                pv = str(int(pv_val)).zfill(5)
                nro = str(int(nro_val)).zfill(8)
                return f"{pv}-{nro}"
            except:
                return ""

        if 'FACTURA' not in df_arca.columns:
            df_arca['FACTURA'] = df_arca.apply(armar_factura_arca, axis=1)
        if 'FECHA' not in df_arca.columns:
            df_arca['FECHA'] = df_arca['Fecha'] if 'Fecha' in df_arca.columns else df_arca.iloc[:, 0]
        
        if 'NOMBRE' in df_arca.columns:
            df_arca['NOMBRE'] = df_arca['NOMBRE']
        elif 'Denominación Emisor' in df_arca.columns:
            df_arca['NOMBRE'] = df_arca['Denominación Emisor']
        elif 'Denominación Vendedor' in df_arca.columns:
            df_arca['NOMBRE'] = df_arca['Denominación Vendedor']
        else:
            df_arca['NOMBRE'] = ""

        if 'CUIT' in df_arca.columns:
            df_arca['CUIT'] = df_arca['CUIT']
        elif 'Nro. Doc. Emisor' in df_arca.columns:
            df_arca['CUIT'] = df_arca['Nro. Doc. Emisor']
        elif 'Nro. Doc. Vendedor' in df_arca.columns:
            df_arca['CUIT'] = df_arca['Nro. Doc. Vendedor']
        else:
            df_arca['CUIT'] = ""

        def columna_numerica(*nombres):
            for nombre in nombres:
                if nombre in df_arca.columns:
                    return pd.to_numeric(df_arca[nombre], errors='coerce').fillna(0)
            return pd.Series(0, index=df_arca.index, dtype='float64')

        df_arca['GRAVADO'] = columna_numerica('GRAVADO', 'Neto Gravado Total', 'Neto Gravado')
        df_arca['NO GRAVADO'] = columna_numerica('NO GRAVADO', 'Neto No Gravado', 'No Gravado')
        df_arca['IVA 10,5%'] = columna_numerica('IVA 10,5%')
        df_arca['IVA 21%'] = columna_numerica('IVA 21%', 'Total IVA', 'IVA')
        df_arca['IVA 27%'] = columna_numerica('IVA 27%')
        
        df_arca['PERC IVA'] = 0
        df_arca['PERC IIBB'] = 0
        df_arca['GCIA. PERC'] = columna_numerica('Otros Tributos')
        df_arca['TOTAL'] = columna_numerica('TOTAL', 'Imp. Total', 'Total')

        df_arca['CUIT_CLEAN'] = df_arca['CUIT'].apply(limpiar_cuit)
        df_arca['NOMBRE_NORM'] = df_arca['NOMBRE'].apply(normalizar_texto)
        
        pv_nro_arca = df_arca['FACTURA'].apply(extraer_pv_nro_enteros)
        df_arca['PV'] = [x[0] for x in pv_nro_arca]
        df_arca['NRO'] = [x[1] for x in pv_nro_arca]
        df_arca['KEY_PV_NRO'] = df_arca['PV'] + "_" + df_arca['NRO']

        # -------------------------------------------------------------
        # 4. CRUCE MULTIVARIABLE (PV+NRO ENTERO + VALIDACIÓN LÓGICA)
        # -------------------------------------------------------------
        matches_odoo_idx = set()
        matches_arca_idx = set()

        for idx_odoo, r_odoo in df_odoo.iterrows():
            key_pv_nro = r_odoo['KEY_PV_NRO']
            cuit_odoo = r_odoo['CUIT_CLEAN']
            nom_odoo = r_odoo['NOMBRE_NORM']
            total_odoo = r_odoo['TOTAL']
            
            # 1. Buscar todas las facturas en ARCA que coincidan en Punto de Venta y Número entero
            coincidencias_arca = df_arca[df_arca['KEY_PV_NRO'] == key_pv_nro]
            
            for idx_arca, r_arca in coincidencias_arca.iterrows():
                cuit_arca = r_arca['CUIT_CLEAN']
                nom_arca = r_arca['NOMBRE_NORM']
                total_arca = r_arca['TOTAL']
                
                # Criterios lógicos de validación
                cuit_coincide = (cuit_odoo and cuit_arca and cuit_odoo == cuit_arca)
                monto_coincide = abs(total_odoo - total_arca) < 2.0  # Tolerancia de hasta $2 por redondeos
                
                # Coincidencia de palabras clave en el nombre (ignora pequeñas diferencias)
                palabras_odoo = [p for p in nom_odoo.split() if len(p) > 2]
                palabras_arca = [p for p in nom_arca.split() if len(p) > 2]
                nombre_coincide = any(p in palabras_arca for p in palabras_odoo) if palabras_odoo else False

                # Se concilia si coincide el número Y (el CUIT es igual O el Monto es igual O el Nombre es parecido)
                if cuit_coincide or monto_coincide or nombre_coincide or (not cuit_odoo):
                    matches_odoo_idx.add(idx_odoo)
                    matches_arca_idx.add(idx_arca)
                    break

        conciliadas = df_odoo.loc[list(matches_odoo_idx)].copy()
        faltan_en_arca = df_odoo.drop(list(matches_odoo_idx)).copy()
        faltan_en_odoo = df_arca.drop(list(matches_arca_idx)).copy()

        # CÁLCULOS DE IVA TOTAL
        total_iva_odoo = df_odoo['IVA 10,5%'].sum() + df_odoo['IVA 21%'].sum() + df_odoo['IVA 27%'].sum()
        total_iva_arca = df_arca['IVA 10,5%'].sum() + df_arca['IVA 21%'].sum() + df_arca['IVA 27%'].sum()
        diferencia_iva = total_iva_arca - total_iva_odoo

        # RESUMEN EN PANTALLA
        st.divider()
        st.subheader("📌 Resumen General de Comprobantes")
        k1, k2, k3 = st.columns(3)
        k1.metric("Conciliadas (En ambos)", len(conciliadas), f"${conciliadas['TOTAL'].sum():,.2f}" if not conciliadas.empty else "$0")
        k2.metric("Faltan en Odoo", len(faltan_en_odoo), f"${faltan_en_odoo['TOTAL'].sum():,.2f}" if not faltan_en_odoo.empty else "$0")
        k3.metric("Faltan en ARCA", len(faltan_en_arca), f"${faltan_en_arca['TOTAL'].sum():,.2f}" if not faltan_en_arca.empty else "$0")

        st.subheader("💵 Resumen Comparativo de IVA")
        i1, i2, i3 = st.columns(3)
        i1.metric("IVA Total en Odoo (10.5% + 21% + 27%)", f"${total_iva_odoo:,.2f}")
        i2.metric("IVA Total en ARCA", f"${total_iva_arca:,.2f}")
        i3.metric("Diferencia de IVA (ARCA - Odoo)", f"${diferencia_iva:,.2f}", delta=f"${diferencia_iva:,.2f}")

        st.divider()

        tab1, tab2, tab3 = st.tabs(["✅ Conciliadas", "⚠️ Faltan en Odoo", "❓ Faltan en ARCA"])
        with tab1:
            st.dataframe(conciliadas[columnas_finales] if not conciliadas.empty else pd.DataFrame(columns=columnas_finales), use_container_width=True)
        with tab2:
            st.dataframe(faltan_en_odoo[columnas_finales] if not faltan_en_odoo.empty else pd.DataFrame(columns=columnas_finales), use_container_width=True)
        with tab3:
            st.dataframe(faltan_en_arca[columnas_finales] if not faltan_en_arca.empty else pd.DataFrame(columns=columnas_finales), use_container_width=True)

        # GENERAR EXCEL FORMATEADO
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            hoja = 'Conciliacion'
            resumen_hoja = 'Resumen'
            encabezado_fill = PatternFill('solid', fgColor='1F4E78')
            encabezado_font = Font(color='FFFFFF', bold=True)
            blanco_font = Font(color='FFFFFF', bold=True, size=12)
            borde = Border(bottom=Side(style='thin', color='D9E2F3'))
            colores = {
                'conciliadas': PatternFill('solid', fgColor='70AD47'),
                'odoo': PatternFill('solid', fgColor='ED7D31'),
                'arca': PatternFill('solid', fgColor='C00000')
            }
            formatos_moneda = {
                'GRAVADO', 'NO GRAVADO', 'IVA 10,5%', 'IVA 21%', 'IVA 27%',
                'PERC IVA', 'PERC IIBB', 'GCIA. PERC', 'TOTAL'
            }

            def preparar_datos(df):
                datos = df.copy()
                for columna in columnas_finales:
                    if columna not in datos.columns:
                        datos[columna] = 0 if columna not in {'FACTURA', 'FECHA', 'NOMBRE', 'CUIT'} else ''
                return datos[columnas_finales]

            def aplicar_estilos_seccion(ws, fila_titulo, fila_encabezado, fila_inicio_datos,
                                        fila_fin_datos, fila_total, color, total):
                ws.merge_cells(start_row=fila_titulo, start_column=1,
                               end_row=fila_titulo, end_column=len(columnas_finales))
                titulo = ws.cell(fila_titulo, 1)
                titulo.fill = color
                titulo.font = blanco_font
                titulo.alignment = Alignment(horizontal='left', vertical='center')
                ws.row_dimensions[fila_titulo].height = 24

                for celda in ws[fila_encabezado]:
                    celda.fill = encabezado_fill
                    celda.font = encabezado_font
                    celda.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    celda.border = borde
                ws.row_dimensions[fila_encabezado].height = 30

                for fila in range(fila_inicio_datos, fila_fin_datos + 1):
                    for columna, nombre in enumerate(columnas_finales, 1):
                        celda = ws.cell(fila, columna)
                        celda.border = borde
                        if nombre in formatos_moneda:
                            celda.number_format = '$#,##0.00;[Red]-$#,##0.00'
                        if nombre == 'CUIT':
                            celda.number_format = '0'
                        celda.alignment = Alignment(vertical='center')

                ws.cell(fila_total, 1, 'TOTAL DE LA SECCION')
                ws.cell(fila_total, len(columnas_finales), total)
                for columna in range(1, len(columnas_finales) + 1):
                    celda = ws.cell(fila_total, columna)
                    celda.fill = PatternFill('solid', fgColor='D9EAD3')
                    celda.font = Font(bold=True)
                    celda.border = borde
                ws.cell(fila_total, len(columnas_finales)).number_format = '$#,##0.00;[Red]-$#,##0.00'

            def escribir_seccion(df, titulo, inicio_fila, color):
                datos = preparar_datos(df)
                fila_titulo = inicio_fila + 1
                fila_encabezado = fila_titulo + 1
                fila_inicio_datos = fila_encabezado + 1
                datos.to_excel(writer, sheet_name=hoja, startrow=fila_encabezado - 1,
                               index=False, header=True)
                ws = writer.book[hoja]
                ws.cell(fila_titulo, 1, titulo)
                if datos.empty:
                    fila_fin_datos = fila_inicio_datos
                    ws.cell(fila_inicio_datos, 1, 'Sin registros')
                    ws.merge_cells(start_row=fila_inicio_datos, start_column=1,
                                   end_row=fila_inicio_datos, end_column=len(columnas_finales))
                else:
                    fila_fin_datos = fila_inicio_datos + len(datos) - 1
                fila_total = fila_fin_datos + 1
                aplicar_estilos_seccion(ws, fila_titulo, fila_encabezado, fila_inicio_datos,
                                        fila_fin_datos, fila_total, color, datos['TOTAL'].sum())
                ws.auto_filter.ref = f'A{fila_encabezado}:{get_column_letter(len(columnas_finales))}{fila_fin_datos}'
                return fila_total + 2

            fila_actual = escribir_seccion(conciliadas, 'FACTURAS CONCILIADAS - PRESENTES EN ODOO Y ARCA', 0, colores['conciliadas'])
            fila_actual = escribir_seccion(faltan_en_odoo, 'FALTAN EN ODOO - CARGAR EN EL SISTEMA', fila_actual, colores['odoo'])
            fila_actual = escribir_seccion(faltan_en_arca, 'FALTAN EN ARCA - REVISAR COMPROBANTES', fila_actual, colores['arca'])

            ws = writer.book[hoja]
            ws.freeze_panes = 'A3'
            for columna, nombre in enumerate(columnas_finales, 1):
                ancho = max(len(nombre) + 2, 14)
                if nombre in {'NOMBRE', 'FACTURA'}:
                    ancho = 28
                ws.column_dimensions[get_column_letter(columna)].width = ancho

            resumen = pd.DataFrame([
                ['CONCILIACION IVA - RESUMEN EJECUTIVO', ''],
                ['Estado', 'Cantidad'],
                ['Conciliadas (en ambos)', len(conciliadas)],
                ['Faltan en Odoo', len(faltan_en_odoo)],
                ['Faltan en ARCA', len(faltan_en_arca)],
                ['', ''],
                ['Concepto', 'Importe'],
                ['Total conciliadas', conciliadas['TOTAL'].sum()],
                ['Total faltan en Odoo', faltan_en_odoo['TOTAL'].sum()],
                ['Total faltan en ARCA', faltan_en_arca['TOTAL'].sum()],
                ['', ''],
                ['IVA total Odoo', total_iva_odoo],
                ['IVA total ARCA', total_iva_arca],
                ['Diferencia IVA (ARCA - Odoo)', diferencia_iva]
            ], columns=['Indicador', 'Valor'])
            resumen.to_excel(writer, sheet_name=resumen_hoja, index=False, header=False)
            ws_resumen = writer.book[resumen_hoja]
            ws_resumen.merge_cells('A1:B1')
            ws_resumen['A1'].fill = encabezado_fill
            ws_resumen['A1'].font = Font(color='FFFFFF', bold=True, size=14)
            ws_resumen['A1'].alignment = Alignment(horizontal='center')
            for fila in (2, 7):
                for celda in ws_resumen[fila]:
                    celda.fill = encabezado_fill
                    celda.font = encabezado_font
            for fila in range(3, 15):
                ws_resumen.cell(fila, 2).number_format = '$#,##0.00;[Red]-$#,##0.00'
            for fila in (3, 4, 5):
                ws_resumen.cell(fila, 1).fill = colores['conciliadas'] if fila == 3 else colores['odoo'] if fila == 4 else colores['arca']
                ws_resumen.cell(fila, 1).font = blanco_font
            ws_resumen.column_dimensions['A'].width = 38
            ws_resumen.column_dimensions['B'].width = 20
            ws_resumen.freeze_panes = 'A2'

        st.download_button(
            label="📥 Descargar Resultado_Conciliacion.xlsx",
            data=output.getvalue(),
            file_name="Resultado_Conciliacion_IVA.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

    except Exception as e:
        st.error(f"Error al procesar los archivos directos: {e}")