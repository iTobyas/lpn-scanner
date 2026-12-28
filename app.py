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

# Estilo responsive para que la tarjeta de vencimientos se lea completa en celular
st.markdown("""
<style>
    .venc-card {
        background: #141820;
        border: 1px solid #2c3545;
        border-left: 5px solid #22c55e;
        border-radius: 12px;
        padding: 14px 16px;
        margin-top: 10px;
    }
    .venc-header {
        background: #17253b;
        border-radius: 8px;
        padding: 12px 14px;
        margin-bottom: 10px;
    }
    .venc-header-label {
        font-size: 0.72rem;
        color: #93c5fd;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        margin-bottom: 3px;
    }
    .venc-title {
        font-size: 1.35rem;
        font-weight: 800;
        color: #f9fafb;
        line-height: 1.25;
        word-break: break-word;
    }
    .venc-grid {
        display: grid;
        grid-template-columns: repeat(2, minmax(0, 1fr));
        gap: 10px;
        margin-bottom: 10px;
    }
    .venc-item {
        background: #1d2330;
        border-radius: 8px;
        padding: 10px 12px;
    }
    .venc-label {
        font-size: 0.75rem;
        color: #9ca3af;
        text-transform: uppercase;
        letter-spacing: 0.04em;
        margin-bottom: 2px;
    }
    .venc-value {
        font-size: 1.15rem;
        font-weight: 700;
        color: #f9fafb;
        word-break: break-word;
    }
    .venc-vida {
        color: #4ade80;
        font-size: 1.35rem;
    }
    .venc-meta {
        background: #181d27;
        border-radius: 8px;
        padding: 8px 12px;
        font-size: 0.88rem;
        color: #cbd5e1;
        word-break: break-word;
    }
</style>
""", unsafe_allow_html=True)

# Rutas de archivos
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')
JSON_FILE = os.path.join(DATA_DIR, 'registros.json')
EXCEL_VENCIMIENTO = os.path.join(DATA_DIR, 'data_vencimiento.xlsx')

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

def _limpiar_codigo(valor):
    if pd.isna(valor):
        return ""
    texto = str(valor).strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    return texto

@st.cache_data(show_spinner="Cargando maestro de vencimientos...")
def cargar_maestro_vencimientos(ruta, mtime):
    df_ean = pd.read_excel(ruta, sheet_name="Hoja 1", header=1, dtype=str)
    df_ean.columns = [str(c).strip() for c in df_ean.columns]
    for col in ["COD_PROD", "DES_PROD", "ESTADO", "COD_BARRAS"]:
        if col in df_ean.columns:
            df_ean[col] = df_ean[col].apply(_limpiar_codigo)

    df_sku = pd.read_excel(ruta, sheet_name="Hoja1", dtype=str)
    df_sku.columns = [str(c).strip() for c in df_sku.columns]
    for col in ["SKU", "Producto", "Área", "Tiempo de Vida"]:
        if col in df_sku.columns:
            df_sku[col] = df_sku[col].apply(_limpiar_codigo)

    mapa_ean = {}
    mapa_sku_ean = {}
    for _, fila in df_ean.iterrows():
        ean = fila.get("COD_BARRAS", "")
        sku = fila.get("COD_PROD", "")
        desc = fila.get("DES_PROD", "")
        estado = fila.get("ESTADO", "")

        if ean and ean not in mapa_ean:
            mapa_ean[ean] = {
                "COD_PROD": sku,
                "DES_PROD": desc,
                "ESTADO": estado,
                "EAN": ean,
            }

        if sku:
            if sku not in mapa_sku_ean:
                mapa_sku_ean[sku] = {
                    "DES_PROD": desc,
                    "ESTADO": estado,
                    "EANS": [ean] if ean else [],
                }
            else:
                if ean and ean not in mapa_sku_ean[sku]["EANS"]:
                    mapa_sku_ean[sku]["EANS"].append(ean)
                if not mapa_sku_ean[sku]["DES_PROD"] and desc:
                    mapa_sku_ean[sku]["DES_PROD"] = desc
                if not mapa_sku_ean[sku]["ESTADO"] and estado:
                    mapa_sku_ean[sku]["ESTADO"] = estado

    mapa_sku = {}
    for _, fila in df_sku.iterrows():
        sku = fila.get("SKU", "")
        if sku and sku not in mapa_sku:
            mapa_sku[sku] = {
                "Producto": fila.get("Producto", ""),
                "Área": fila.get("Área", ""),
                "Tiempo de Vida": fila.get("Tiempo de Vida", ""),
            }

    return mapa_ean, mapa_sku, mapa_sku_ean, len(df_ean), len(df_sku)

# Cargar estado
datos = cargar_datos()

st.title("📦 Escáner LPN")

tab_lpn, tab_venc = st.tabs(["📦 Escáner LPN", "📅 Vencimientos"])

# ==========================================
# APARTADO 1: ESCÁNER LPN (SIN CAMBIOS FUNCIONALES)
# ==========================================
with tab_lpn:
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
                if st.button("🗑️", key=f"del_{nombre_s}", help="Eliminar sesión"):
                    del datos["sesiones"][nombre_s]
                    if es_activa:
                        datos["sesion_activa"] = None
                    guardar_datos(datos)
                    st.rerun()

# ==========================================
# APARTADO 2: VENCIMIENTOS (EAN O SKU)
# ==========================================
with tab_venc:
    st.subheader("Consulta de Vencimientos")

    if not os.path.exists(EXCEL_VENCIMIENTO):
        st.error(f"No se encontró `data_vencimiento.xlsx` en `{DATA_DIR}`.")
    else:
        mtime = os.path.getmtime(EXCEL_VENCIMIENTO)
        try:
            mapa_ean, mapa_sku, mapa_sku_ean, total_ean, total_sku = cargar_maestro_vencimientos(
                EXCEL_VENCIMIENTO, mtime
            )
            st.caption(f"Hoja 1: {total_ean:,} filas | Hoja1: {total_sku:,} filas")
        except Exception as e:
            st.error(f"Error al leer `data_vencimiento.xlsx`: {e}")
            st.stop()

        with st.form("form_vencimientos", clear_on_submit=True):
            codigo_input = st.text_input("Escanea o escribe el EAN o SKU...", key="input_codigo_venc")
            btn_buscar = st.form_submit_button("Consultar")

        if btn_buscar:
            codigo = _limpiar_codigo(codigo_input)
            if not codigo:
                st.error("Ingresa o escanea un EAN o SKU.")
            else:
                sku = ""
                desc_prod = ""
                estado = ""
                eans_texto = ""
                tipo_match = ""

                if codigo in mapa_ean:
                    prod = mapa_ean[codigo]
                    sku = prod["COD_PROD"]
                    desc_prod = prod["DES_PROD"]
                    estado = prod["ESTADO"]
                    eans_texto = codigo
                    tipo_match = "EAN"
                elif codigo in mapa_sku or codigo in mapa_sku_ean:
                    sku = codigo
                    info_ean = mapa_sku_ean.get(sku, {})
                    desc_prod = info_ean.get("DES_PROD", "")
                    estado = info_ean.get("ESTADO", "")
                    lista_eans = info_ean.get("EANS", [])
                    eans_texto = ", ".join(lista_eans[:3]) + ("..." if len(lista_eans) > 3 else "") if lista_eans else "N/A"
                    tipo_match = "SKU"

                if not tipo_match:
                    st.error(f"❌ No se encontró EAN ni SKU: **{codigo}**")
                else:
                    info_sku = mapa_sku.get(sku, {})
                    if not desc_prod:
                        desc_prod = info_sku.get("Producto", "")
                    area = info_sku.get("Área") or "No registrado"
                    tiempo_vida = info_sku.get("Tiempo de Vida") or "N/A"
                    encontrado_sku = bool(info_sku)

                    st.markdown(f"""
                    <div class="venc-card">
                        <div class="venc-header">
                            <div class="venc-header-label">Producto</div>
                            <div class="venc-title">{desc_prod or "N/A"}</div>
                        </div>
                        <div class="venc-grid">
                            <div class="venc-item">
                                <div class="venc-label">SKU</div>
                                <div class="venc-value">{sku or "N/A"}</div>
                            </div>
                            <div class="venc-item">
                                <div class="venc-label">Tiempo de Vida</div>
                                <div class="venc-value venc-vida">{tiempo_vida}</div>
                            </div>
                            <div class="venc-item">
                                <div class="venc-label">Estado</div>
                                <div class="venc-value">{estado or "N/A"}</div>
                            </div>
                            <div class="venc-item">
                                <div class="venc-label">Área</div>
                                <div class="venc-value">{area}</div>
                            </div>
                        </div>
                        <div class="venc-meta">
                            <strong>EAN ({tipo_match}):</strong> {eans_texto or "N/A"}
                        </div>
                    </div>
                    """, unsafe_allow_html=True)

                    if not encontrado_sku:
                        st.warning(f"⚠️ El SKU **{sku}** no figura en `Hoja1`.")
