import streamlit as st
import pandas as pd
import io
from openpyxl.styles import PatternFill, Font

# --- CONFIGURACIÓN VISUAL ---
st.set_page_config(page_title="Generador de Ocupación", page_icon="🚍", layout="centered")

# --- BASE DE DATOS INTERNA ---
CAPACIDAD_BUSES = {
    '4060': 60, '4070': 60, '4090': 46, '7030': 59, '7040': 59, '7050': 59, '7060': 59, '7070': 59, '7080': 59, '7090': 59,
    '8000': 42, '8010': 42, '8020': 42, '8030': 42, '8040': 42, '8060': 42, '8070': 42, '8080': 42, '8090': 42,
    '9000': 42, '9010': 42, '9020': 32, '9030': 32, '9040': 32, '9060': 42, '9070': 42, '9080': 42, '9090': 42,
    '10000': 42, '10010': 42, '10020': 42, '10030': 42, '10040': 43, '10050': 43, '10060': 60, '10070': 32,
    '10090': 43, '10100': 43, '10110': 42, '10120': 42, '10130': 42, '10140': 42, '10150': 59, '10160': 59,
    '10170': 42, '10180': 59, '10190': 59, '10200': 42, '10210': 42, '10220': 42, '10230': 59, '10240': 59,
    '10250': 32, '10260': 32, '10270': 59, '10280': 59, '10290': 42, '10300': 43
}

RUTAS_ORIGEN_DESTINO = {
    '001 TAL-STGO-': {'ORIGEN': 'TALCA', 'DESTINO': 'SANTIAGO'},
    '002 STGO - TALCA': {'ORIGEN': 'SANTIAGO', 'DESTINO': 'TALCA'},
    '003 TALCA - CHILLAN - CONCEPCION': {'ORIGEN': 'TALCA', 'DESTINO': 'CONCEPCION'},
    '004 CONCEPCION - CHILLAN- TALCA': {'ORIGEN': 'CONCEPCION', 'DESTINO': 'TALCA'},
    '004 CONCEPCION - CHILLAN- TALCA 07:45': {'ORIGEN': 'CONCEPCION', 'DESTINO': 'TALCA'},
    '005 TALCA - CHILLAN': {'ORIGEN': 'TALCA', 'DESTINO': 'CHILLAN'},
    '006 CHILLAN - TALCA': {'ORIGEN': 'CHILLAN', 'DESTINO': 'TALCA'},
    '007 CAUQUENES - SANTIAGO': {'ORIGEN': 'CAUQUENES', 'DESTINO': 'SANTIAGO'},
    '007 CAUQUENES - SANTIAGO 1:15': {'ORIGEN': 'CAUQUENES', 'DESTINO': 'SANTIAGO'},
    '007 CAUQUENES - SANTIAGO 1:30': {'ORIGEN': 'CAUQUENES', 'DESTINO': 'SANTIAGO'},
    '008 SANTIAGO - CAUQUENES': {'ORIGEN': 'SANTIAGO', 'DESTINO': 'CAUQUENES'},
    '009 TALCA-CHILLAN-LOS ANGELES': {'ORIGEN': 'TALCA', 'DESTINO': 'LOS ANGELES'},
    '010 LOS ANGELES - CHILLAN - TALCA': {'ORIGEN': 'LOS ANGELES', 'DESTINO': 'TALCA'},
    '011 CURANIPE-PELLUHUE-CAUQUENES-TALCA-SANTIAGO': {'ORIGEN': 'CURANIPE', 'DESTINO': 'SANTIAGO'},
    '012 SANTIAGO-TALCA-CAUQUENES-PELLUHUE-CURANIPE': {'ORIGEN': 'SANTIAGO', 'DESTINO': 'CURANIPE'},
    '013 TALCA - CAUQUENES': {'ORIGEN': 'TALCA', 'DESTINO': 'CAUQUENES'},
    '014 CAUQUENES - TALCA': {'ORIGEN': 'CAUQUENES', 'DESTINO': 'TALCA'},
    '015 TAL-STGO EXPRESO': {'ORIGEN': 'TALCA', 'DESTINO': 'SANTIAGO'},
    '016 STGO - TALCA EXPRESO': {'ORIGEN': 'SANTIAGO', 'DESTINO': 'TALCA'},
    '017 TALCA CONCEPCION DIRECTO': {'ORIGEN': 'TALCA', 'DESTINO': 'CONCEPCION'},
    'CONCEPCION - CHILLAN': {'ORIGEN': 'CONCEPCION', 'DESTINO': 'CHILLAN'},
    'TALCA BICENTENARIO': {'ORIGEN': 'TALCA', 'DESTINO': 'BICENTENARIO'},
    'TALCA BUIN ZOO': {'ORIGEN': 'TALCA', 'DESTINO': 'BUIN ZOO'},
    'TALCA MONUMENTAL': {'ORIGEN': 'TALCA', 'DESTINO': 'MONUMENTAL'},
    'TALCA MOVISTAR': {'ORIGEN': 'TALCA', 'DESTINO': 'MOVISTAR'},
    'TALCA NACIONAL': {'ORIGEN': 'TALCA', 'DESTINO': 'NACIONAL'},
    'TALCA SANTANDER': {'ORIGEN': 'TALCA', 'DESTINO': 'SANTANDER'}
}

# Buscador inteligente de rutas
def buscar_origen_destino(ruta_limpia):
    if ruta_limpia in RUTAS_ORIGEN_DESTINO:
        return RUTAS_ORIGEN_DESTINO[ruta_limpia]
    for ruta_dict, datos in RUTAS_ORIGEN_DESTINO.items():
        if ruta_limpia in ruta_dict or ruta_dict in ruta_limpia:
            return datos
    return {'ORIGEN': 'No encontrado', 'DESTINO': 'No encontrado'}

# --- INTERFAZ WEB ---
st.title("🚍 Generador: Porcentaje de Ocupación")
st.markdown("Sube tu **Reporte de Comisiones (por Tripulación o por Bus)** y descarga el consolidado al instante.")

archivo_subido = st.file_uploader("Arrastra tu Excel aquí", type=["xlsx", "xls"])

if archivo_subido is not None:
    with st.spinner("Procesando datos y calculando porcentajes..."):
        try:
            # 1. Leer automáticamente la primera pestaña (sheet_name=0) saltando la fila de título
            df = pd.read_excel(archivo_subido, sheet_name=0, skiprows=1)

            # 2. Limpieza de datos clave (manejando celdas vacías antes de convertir a texto)
            df['Bus (Patente)'] = (
                df['Bus (Patente)']
                .fillna('Sin asignar')
                .astype(str)
                .str.replace(r'\.0$', '', regex=True)
                .str.strip()
            )
            df['Ruta_limpia'] = df['Ruta'].astype(str).str.replace(r'\s*\([^)]*\)', '', regex=True).str.strip()

            # 3. Mapeo de información base
            df['Capacidad'] = df['Bus (Patente)'].map(CAPACIDAD_BUSES)
            df['Origen'] = df['Ruta_limpia'].apply(lambda x: buscar_origen_destino(x)['ORIGEN'])
            df['Destino'] = df['Ruta_limpia'].apply(lambda x: buscar_origen_destino(x)['DESTINO'])

            # Averiguar el día de la semana
            dias_semana = {0: 'LUNES', 1: 'MARTES', 2: 'MIÉRCOLES', 3: 'JUEVES', 4: 'VIERNES', 5: 'SÁBADO', 6: 'DOMINGO'}
            df['Fecha_dt'] = pd.to_datetime(df['Fecha salida'], dayfirst=True, errors='coerce')
            df['DIA'] = df['Fecha_dt'].dt.dayofweek.map(dias_semana)

            # Calcular porcentaje de ocupación (Cantidad / Capacidad)
            df['Capacidad_numerica'] = pd.to_numeric(df['Capacidad'], errors='coerce')
            df['Cantidad_numerica'] = pd.to_numeric(df['Cantidad de pasajeros transportados'], errors='coerce')
            df['% Ocupación'] = df['Cantidad_numerica'] / df['Capacidad_numerica']

            # 4. Construir la hoja final ordenada
            df_final = pd.DataFrame({
                'Folio': df['Folio de viaje'],
                'Ruta': df['Ruta'], 
                'Origen': df['Origen'],
                'Destino': df['Destino'],
                'DIA': df['DIA'],
                'Fecha salida': df['Fecha salida'],
                'Hora salida': df['Hora salida'],
                'Bus (Patente)': df['Bus (Patente)'],
                'Cantidad': df['Cantidad de pasajeros transportados'],
                'Capacidad': df['Capacidad'].fillna("Sin asignar"),
                '% Ocupación': df['% Ocupación'],
                'Valor de planilla CLP': df['Valor de planilla CLP']
            })

            # 5. Escribir y darle estilo al Excel
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df_final.to_excel(writer, sheet_name='Porcentaje de ocupacion', index=False)
                
                worksheet = writer.sheets['Porcentaje de ocupacion']
                
                # Definir colores Zebra (Gris claro y Blanco)
                color_gris = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
                color_blanco = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
                
                # Negrita para encabezados
                for cell in worksheet[1]:
                    cell.font = Font(bold=True)
                
                # Pintar filas y darle formato al porcentaje
                for row in range(2, worksheet.max_row + 1):
                    relleno_actual = color_blanco if row % 2 == 0 else color_gris
                    for col in range(1, worksheet.max_column + 1):
                        celda = worksheet.cell(row=row, column=col)
                        celda.fill = relleno_actual
                        
                        # Si es la columna K (% Ocupación, índice 11) y tiene un número, formatea como %
                        if col == 11 and isinstance(celda.value, (int, float)):
                            celda.number_format = '0.0%'
                            
                # Ajustar ancho de columnas para que se vea ordenado en Excel
                worksheet.column_dimensions['B'].width = 45 # Ruta
                worksheet.column_dimensions['C'].width = 15 # Origen
                worksheet.column_dimensions['D'].width = 15 # Destino
                worksheet.column_dimensions['E'].width = 12 # DIA
                worksheet.column_dimensions['H'].width = 12 # Patente
                worksheet.column_dimensions['K'].width = 15 # % Ocupación

            st.success("✅ ¡Reporte generado con éxito!")
            
            st.write("👀 **Vista previa (Porcentaje de ocupacion):**")
            df_mostrar = df_final.copy()
            df_mostrar['% Ocupación'] = df_mostrar['% Ocupación'].apply(lambda x: f"{x*100:.1f}%" if pd.notnull(x) else "")
            st.dataframe(df_mostrar.head(10), use_container_width=True)
            
            st.download_button(
                label="📥 Descargar Reporte (Excel)",
                data=output.getvalue(),
                file_name="Reporte_Ocupacion_TPL.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        except Exception as e:
            st.error(f"❌ Ups, ocurrió un error. Revisa el archivo. Detalle: {e}")
