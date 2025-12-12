import streamlit as st
import pandas as pd
import numpy as np
import io

# ==========================================
# CONFIGURACIÓN DE SEGURIDAD (CANDADO)
# ==========================================
def check_password():
    """Retorna True si el usuario ingresa la clave correcta."""
    def password_entered():
        if st.session_state["password"] == "ANI": # <--- CAMBIA TU CLAVE AQUÍ
            st.session_state["password_correct"] = True
            del st.session_state["password"]  # No guardar la clave
        else:
            st.session_state["password_correct"] = False

    if "password_correct" not in st.session_state:
        # Primera vez, mostrar input
        st.text_input(
            "🔑 Ingrese la contraseña autorizada:", type="password", on_change=password_entered, key="password"
        )
        return False
    elif not st.session_state["password_correct"]:
        # Clave incorrecta
        st.text_input(
            "🔑 Ingrese la contraseña autorizada:", type="password", on_change=password_entered, key="password"
        )
        st.error("😕 Contraseña incorrecta")
        return False
    else:
        # Clave correcta
        return True

if check_password():
    # ==========================================
    # AQUÍ COMIENZA TU APP ORIGINAL
    # ==========================================
    st.set_page_config(page_title="Gestor de Activos", layout="wide")

    st.title("🏗️ Procesador de Activos e Indexación")
    st.markdown("""
    **Instrucciones:**
    1. Carga tu archivo **Base (Info e IPC)**.
    2. Carga el **Archivo de Datos** (el formulario).
    """)

    # --- FUNCIONES AUXILIARES ---
    def limpiar_nit(texto):
        texto = str(texto).strip()
        res = ""
        for char in texto:
            if char.isdigit():
                res += char
            if char == "-":
                break
        return res[:9]

    # --- INTERFAZ ---
    col1, col2 = st.columns(2)
    with col1:
        archivo_base = st.file_uploader("📂 1. Cargar Base (Info e IPC)", type=["xlsx", "xlsm"])
    with col2:
        archivo_input = st.file_uploader("📄 2. Cargar Archivo de Datos", type=["xlsx", "xlsm"])

    if archivo_base and archivo_input:
        if st.button("🚀 Ejecutar Procesamiento"):
            try:
                with st.spinner('Procesando datos...'):
                    # LEER
                    df_info = pd.read_excel(archivo_base, sheet_name="Info")
                    df_ipc = pd.read_excel(archivo_base, sheet_name="IPC_Historico")
                    df_input = pd.read_excel(archivo_input, header=15)

                    # PREPARAR
                    df_info['NIT_Clean'] = df_info.iloc[:, 3].apply(limpiar_nit)
                    reporte = pd.DataFrame()
                    reporte['NIT_Original'] = df_input.iloc[:, 8]
                    reporte['NIT_Clean'] = reporte['NIT_Original'].apply(limpiar_nit)
                    reporte['Estado_K'] = df_input.iloc[:, 10]
                    reporte['Valor_J_Input'] = pd.to_numeric(df_input.iloc[:, 9], errors='coerce').fillna(0)
                    reporte['Factor_G'] = pd.to_numeric(df_input.iloc[:, 6], errors='coerce').fillna(0)
                    reporte['Fecha_Activo'] = pd.to_datetime(df_input.iloc[:, 7], errors='coerce')

                    # CRUCE
                    df_cruce = pd.merge(reporte, df_info, left_on='NIT_Clean', right_on='NIT_Clean', how='left')
                    reporte['Proyecto'] = df_cruce.iloc[:, 0]
                    reporte['Concesionario'] = df_cruce.iloc[:, 4]
                    reporte['Fecha_BD'] = pd.to_datetime(df_cruce.iloc[:, 5], errors='coerce')

                    # LÓGICA L
                    reporte['Columna_L'] = np.where(
                        (reporte['Fecha_Activo'].notnull()) & (reporte['Fecha_BD'].notnull()) & (reporte['Fecha_Activo'] > reporte['Fecha_BD']),
                        "SI", "NO"
                    )

                    # LOGICA M, N, O (Simplificada para reporte)
                    cond_si = reporte['Columna_L'] == 'SI'
                    cond_no = reporte['Columna_L'] == 'NO'
                    reporte['Columna_M'] = ""
                    reporte.loc[cond_no, 'Columna_M'] = "NO APLICA (NO LO CONSTRUYÓ LA CONCESIÓN)"
                    reporte['Columna_N'] = ""
                    reporte.loc[cond_si, 'Columna_N'] = "NO APLICA (LO CONSTRUYÓ LA CONCESIÓN)"
                    
                    # IPC Y CALCULOS
                    ipc_map = dict(zip(pd.to_datetime(df_ipc.iloc[:, 0]), df_ipc.iloc[:, 1]))
                    reporte['Fecha_P'] = reporte['Fecha_Activo'] 
                    reporte['Fecha_Q'] = reporte['Fecha_BD'] 

                    def obtener_ipc(fecha, condicion_l):
                        if pd.isnull(fecha) or condicion_l == "SI": return 0
                        fecha_mes = fecha.replace(day=1)
                        return ipc_map.get(fecha_mes, 0)

                    reporte['IPC_Inicial'] = reporte.apply(lambda x: obtener_ipc(x['Fecha_P'], x['Columna_L']), axis=1)
                    reporte['IPC_Final'] = reporte.apply(lambda x: obtener_ipc(x['Fecha_Q'], x['Columna_L']), axis=1)

                    def calcular_T(row):
                        val_j = row['Valor_J_Input']
                        val_r = row['IPC_Inicial']
                        val_s = row['IPC_Final']
                        if val_s == 0 or val_s is None: return val_j
                        return (val_j * val_r) / val_s

                    reporte['Valor_Base_T'] = reporte.apply(calcular_T, axis=1)
                    reporte['Valor_Total_V'] = reporte['Valor_Base_T'] * reporte['Factor_G']
                    
                    # W y X
                    reporte['W_Construccion'] = np.where(reporte['Estado_K'].str.strip().str.lower() == "en construcción", reporte['Valor_Total_V'], 0)
                    reporte['X_Operacion'] = np.where(reporte['Estado_K'].str.strip().str.lower() == "en operación", reporte['Valor_Total_V'], 0)

                    # DESCARGA
                    st.success("✅ Procesado correctamente.")
                    buffer = io.BytesIO()
                    with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
                        reporte.to_excel(writer, index=False, sheet_name='Resultado')
                        workbook = writer.book
                        worksheet = writer.sheets['Resultado']
                        money_fmt = workbook.add_format({'num_format': '$#,##0.00'})
                        worksheet.set_column('J:Z', 18, money_fmt)
                        
                    st.download_button(label="📥 Descargar Excel", data=buffer, file_name="Reporte_Final.xlsx", mime="application/vnd.ms-excel")

            except Exception as e:
                st.error(f"Error: {e}")