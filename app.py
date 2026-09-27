import streamlit as st
import json
import os
import io
from datetime import datetime
import pandas as pd

# Configuración de la página
st.set_page_config(
    page_title="Escáner LPN - Sesiones",
    page_icon="📦",
    layout="wide"
)

# Rutas de archivos
DATA_DIR = os.path.join(os.path.dirname(__file__), 'data')
JSON_FILE = os.path.join(DATA_DIR, 'registros.json')

if not os.path.exists(DATA_DIR):
    os.makedirs(DATA_DIR)

def guardar_datos(datos):
    with open(JSON_FILE, 'w', encoding='utf-8') as f:
        json.dump(datos, f, ensure_ascii=False, indent=4)

def cargar_datos():
    datos_base = {"sesion_activa": None, "sesiones": {}}
    if os.path.exists(JSON_FILE):
        try:
            with open(JSON_FILE, 'r', encoding='utf-8') as f:
                contenido = json.load(f)
                if isinstance(contenido, dict) and "sesiones" in contenido:
                    return contenido
        except Exception:
            pass
    guardar_datos(datos_base)
    return datos_base

# Cargar estado
datos = cargar_datos()

st.title("📦 Escáner LPN")

# --- SECCIÓN 1: SESIÓN DE TRABAJO ---
st.subheader("1. Sesión de Trabajo")

col_info, col_crear = st.columns([1, 1])

with col_info:
    sesion_activa = datos.get("sesion_activa")
    if sesion_activa and sesion_activa in datos.get("sesiones", {}):
        total = len(datos["sesiones"][sesion_activa]["registros"])
        st.success(f"**Sesión Activa:** {sesion_activa} ({total} registros)")
    else:
        st.warning("No hay ninguna sesión activa seleccionada. Crea o selecciona una para comenzar.")

with col_crear:
    with st.form("form_sesion", clear_on_submit=True):
        nombre_input = st.text_input("Nombre para nueva sesión (opcional)", placeholder="Ej: Turno_Manana")
        btn_sesion = st.form_submit_button("Iniciar / Cambiar Sesión")
        
        if btn_sesion:
            nombre = nombre_input.strip()
            if not nombre:
                nombre = f"Sesion_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
            
            if nombre not in datos["sesiones"]:
                datos["sesiones"][nombre] = {
                    "fecha_creacion": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                    "registros": []
                }
            
            datos["sesion_activa"] = nombre
            guardar_datos(datos)
            st.rerun()

st.divider()

# --- SECCIÓN 2: PANEL DE ESCANEO ---
st.subheader("2. Escanear Código LPN")

if not datos.get("sesion_activa"):
    st.error("⚠️ Debes iniciar o activar una sesión antes de poder escanear.")
else:
    with st.form("form_escaneo", clear_on_submit=True):
        lpn_input = st.text_input("Escanea o escribe el LPN aquí...", key="input_lpn")
        btn_escanear = st.form_submit_button("Registrar LPN")
        
        if btn_escanear:
            lpn = lpn_input.strip()
            if not lpn:
                st.error("El código LPN no puede estar vacío.")
            else:
                sesion_actual = datos["sesion_activa"]
                registro = {
                    "lpn": lpn,
                    "fecha_hora": datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                }
                datos["sesiones"][sesion_actual]["registros"].append(registro)
                guardar_datos(datos)
                
                total_actual = len(datos["sesiones"][sesion_actual]["registros"])
                st.success(f"✓ Guardado: **{lpn}** (Total en sesión: {total_actual})")

st.divider()

# --- SECCIÓN 3: HISTORIAL DE SESIONES Y DESCARGAS ---
st.subheader("3. Historial de Sesiones y Descargas")

if not datos.get("sesiones"):
    st.info("No hay sesiones registradas.")
else:
    for nombre_s, info in list(datos["sesiones"].items()):
        es_activa = (nombre_s == datos.get("sesion_activa"))
        
        col1, col2, col3, col4, col5 = st.columns([3, 2, 2, 2, 1])
        
        with col1:
            st.markdown(f"**{nombre_s}** {'🟢 *(Activa)*' if es_activa else ''}")
        with col2:
            st.text(f"Fecha: {info.get('fecha_creacion', 'N/A')}")
        with col3:
            st.text(f"Registros: {len(info.get('registros', []))}")
        with col4:
            # Generar Excel en memoria
            registros = info.get("registros", [])
            if not registros:
                df = pd.DataFrame(columns=["LPN", "Fecha y Hora"])
            else:
                df = pd.DataFrame(registros)
                df.rename(columns={"lpn": "LPN", "fecha_hora": "Fecha y Hora"}, inplace=True)
            
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=False)
            excel_data = output.getvalue()
            
            st.download_button(
                label="📥 Excel",
                data=excel_data,
                file_name=f"{nombre_s}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"dl_{nombre_s}"
            )
        with col5:
            # Botón para eliminar sesión
            if st.button("🗑️", key=f"del_{nombre_s}", help="Eliminar sesión"):
                del datos["sesiones"][nombre_s]
                # Si la sesión eliminada era la sesión activa, reseteamos la sesión activa
                if es_activa:
                    datos["sesion_activa"] = None
                guardar_datos(datos)
                st.rerun()
