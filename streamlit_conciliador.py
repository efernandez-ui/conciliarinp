import streamlit as st
import pandas as pd
import io
import re

# Configuración de la página web
st.set_page_config(page_title="Conciliador Mercado Pago", page_icon="📊", layout="centered")

def verificar_columnas(df, columnas_requeridas, nombre_archivo):
    """Verifica que las columnas requeridas existan en el DataFrame."""
    faltantes = [col for col in columnas_requeridas if col not in df.columns]
    if faltantes:
        raise ValueError(f"Faltan las siguientes columnas en '{nombre_archivo}':\n{', '.join(faltantes)}")

def _extraer_id(valor):
    """Extrae la secuencia numérica más larga de la celda ignorando basura y notación científica."""
    v = str(valor).strip()
    if v.lower() in ['nan', 'none', '']: return ""
    if 'E+' in v.upper():
        try: v = f"{float(v):.0f}"
        except: pass
    numeros = re.findall(r'\d+', v)
    if numeros: return max(numeros, key=len)
    return ""

def procesar_conciliacion(file_det, file_may, file_mp):
    """Ejecuta toda la lógica de negocio y devuelve un archivo Excel en memoria (BytesIO)."""
    # --- PASO A: Lectura y Preparación ---
    # En Streamlit, leemos directamente el objeto de archivo cargado
    df_det = pd.read_excel(file_det, dtype=str)
    df_may = pd.read_excel(file_may, dtype=str)
    df_mp = pd.read_excel(file_mp, dtype=str) 

    verificar_columnas(df_det, ["Código de comprobante", "Número de comprobante", "Número de cheque/doc"], "Detalle Recibos")
    verificar_columnas(df_may, ["Código de Formulario", "Número de formulario", "Textos"], "Mayor Cuenta MP")
    verificar_columnas(df_mp, ["Número de Movimiento", "Operación Relacionada", "Importe", "Tipo de Operación"], "Mercado Pago")

    df_mp['Importe'] = pd.to_numeric(df_mp['Importe'], errors='coerce').fillna(0)
    
    df_det['Num_Comprobante_Temp'] = df_det['Código de comprobante'].fillna('') + " " + df_det['Número de comprobante'].fillna('')
    df_may['Num_Comprobante_Temp'] = df_may['Código de Formulario'].fillna('') + " " + df_may['Número de formulario'].fillna('')

    tipos_validos = [
        "Dinero recibido", "Retiro de dinero", "Cobro", "Ingreso de dinero",
        "Cobro por descuento a tu contraparte", "Pago", "Devolución de cobro"
    ]
    consolidado = df_mp[df_mp['Tipo de Operación'].astype(str).str.strip().isin(tipos_validos)].copy()

    # --- PASO B: Fusión de "Detalle Recibos" hacia "Mayor Cuenta MP" ---
    df_det['Cheque_Limpio'] = df_det['Número de cheque/doc'].apply(_extraer_id)
    df_det_validos = df_det[df_det['Cheque_Limpio'] != '']
    cheques_agrupados = df_det_validos.groupby('Num_Comprobante_Temp')['Cheque_Limpio'].apply(lambda x: ', '.join(x)).to_dict()

    idx_textos = df_may.columns.get_loc("Textos")
    valores_cheques = df_may['Num_Comprobante_Temp'].map(cheques_agrupados).fillna('')
    df_may.insert(idx_textos, 'Número de cheque/doc', valores_cheques)

    # --- PASO C: Búsqueda en Diccionarios ---
    dict_mayor_cheques = {}
    dict_mayor_textos = {}
    
    for _, row in df_may.iterrows():
        comp_temp = row['Num_Comprobante_Temp']
        cheques_str = str(row['Número de cheque/doc'])
        for id_num in re.findall(r'\d{6,}', cheques_str):
            dict_mayor_cheques[id_num] = comp_temp
            
        textos_str = str(row['Textos'])
        for id_num in re.findall(r'\d{6,}', textos_str):
            dict_mayor_textos[id_num] = comp_temp

    estados, detalles, origenes, comps_encontrados = [], [], [], []

    for _, row in consolidado.iterrows():
        op_rel = _extraer_id(row['Operación Relacionada'])
        num_mov = _extraer_id(row['Número de Movimiento'])
        
        match_found = None
        origen_hallazgo = ""

        if op_rel and op_rel in dict_mayor_cheques:
            match_found = dict_mayor_cheques[op_rel]
            origen_hallazgo = "mayor cuenta mp (Número de cheque/doc)"
        elif num_mov and num_mov in dict_mayor_cheques:
            match_found = dict_mayor_cheques[num_mov]
            origen_hallazgo = "mayor cuenta mp (Número de cheque/doc)"
        elif op_rel and op_rel in dict_mayor_textos:
            match_found = dict_mayor_textos[op_rel]
            origen_hallazgo = "mayor cuenta mp (Textos)"
        elif num_mov and num_mov in dict_mayor_textos:
            match_found = dict_mayor_textos[num_mov]
            origen_hallazgo = "mayor cuenta mp (Textos)"

        if match_found:
            estados.append("Coincide")
            detalles.append(f"Comprobante {match_found}")
            origenes.append(origen_hallazgo) 
            comps_encontrados.append(match_found)
        else:
            estados.append("Pendiente")
            id_buscado = op_rel if op_rel else num_mov
            detalles.append(f"ID: {id_buscado} - No hallado") 
            origenes.append("N/A") 
            comps_encontrados.append(None)

    consolidado['ESTADO'] = estados
    consolidado['DETALLE'] = detalles
    consolidado['ORIGEN COINCIDENCIA'] = origenes 
    consolidado['Comp_Temporal'] = comps_encontrados

    consolidado['Operación Relacionada'] = consolidado['Operación Relacionada'].apply(_extraer_id)
    consolidado['Número de Movimiento'] = consolidado['Número de Movimiento'].apply(_extraer_id)
    df_mp['Operación Relacionada'] = df_mp['Operación Relacionada'].apply(_extraer_id)
    df_mp['Número de Movimiento'] = df_mp['Número de Movimiento'].apply(_extraer_id)

    # --- PASO D: Sumatoria ---
    coincidencias_solo = consolidado[consolidado['ESTADO'] == 'Coincide']
    sumatoria_dict = coincidencias_solo.groupby('Comp_Temporal')['Importe'].sum().to_dict()
    df_may['Sumatoria recibo según Mercado Pago'] = df_may['Num_Comprobante_Temp'].map(sumatoria_dict).fillna(0)

    # --- PASO E: Reportes y Limpieza ---
    df_coincidencias = consolidado[consolidado['ESTADO'] == 'Coincide'].copy()
    df_pendientes = consolidado[consolidado['ESTADO'] == 'Pendiente'].copy()

    for d in [df_det, df_may, consolidado, df_coincidencias, df_pendientes]:
        d.drop(columns=['Num_Comprobante_Temp', 'Cheque_Limpio', 'Comp_Temporal'], inplace=True, errors='ignore')

    # --- PASO F: Exportación a Memoria ---
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_det.to_excel(writer, sheet_name='detalle recibos', index=False)
        df_may.to_excel(writer, sheet_name='mayor cuenta mp', index=False)
        df_mp.to_excel(writer, sheet_name='mercado pago', index=False) 
        consolidado.to_excel(writer, sheet_name='CONSOLIDADO', index=False)
        df_coincidencias.to_excel(writer, sheet_name='COINCIDENCIAS', index=False)
        df_pendientes.to_excel(writer, sheet_name='PENDIENTES', index=False)
    
    output.seek(0) # Rebobinamos el archivo virtual al inicio
    return output

# ==========================================
# INTERFAZ DE USUARIO (STREAMLIT)
# ==========================================
st.title("📊 Automatización de Conciliación")
st.markdown("Carga los tres archivos requeridos para generar el cruce consolidado.")

# Carga de archivos
col1, col2, col3 = st.columns(3)
with col1:
    st.write("**1. Detalle Recibos**")
    file_det = st.file_uploader("Subir Excel", type=["xlsx", "xls"], key="det")
with col2:
    st.write("**2. Mayor Cuenta MP**")
    file_may = st.file_uploader("Subir Excel", type=["xlsx", "xls"], key="may")
with col3:
    st.write("**3. Mercado Pago**")
    file_mp = st.file_uploader("Subir Excel", type=["xlsx", "xls"], key="mp")

st.divider()

# Botón de procesamiento
if file_det and file_may and file_mp:
    if st.button("▶ Procesar Conciliación", use_container_width=True):
        try:
            with st.spinner("Procesando datos en memoria... esto puede tomar unos segundos."):
                # Ejecutamos la función y guardamos el Excel resultante en la sesión
                excel_generado = procesar_conciliacion(file_det, file_may, file_mp)
                st.session_state['archivo_final'] = excel_generado
                st.success("¡Conciliación completada con éxito!")
        
        except ValueError as ve:
            st.error(f"**Error de Validación:** {ve}")
        except Exception as e:
            st.error(f"**Error Inesperado:** {e}")

else:
    st.info("Por favor, carga los 3 archivos para habilitar el botón de procesamiento.")

# Botón de descarga (aparece si el archivo fue procesado con éxito)
if 'archivo_final' in st.session_state:
    st.download_button(
        label="📥 Descargar Resultado_Conciliacion.xlsx",
        data=st.session_state['archivo_final'],
        file_name="Resultado_Conciliacion.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True
    )