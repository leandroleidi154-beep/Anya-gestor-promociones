import os
import io
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
import pandas as pd
import streamlit as st

from leer_promociones import leer_promociones
from leer_stock import leer_stock
from cruzar import cruzar_promociones_stock
from formato import generar_excel

# ============================================================
# CONFIGURACIÓN DE RUTAS Y ENLACES DE GOOGLE DRIVE
# ============================================================
URL_GOOGLE_DRIVE = "https://docs.google.com/spreadsheets/d/1HkSK4jD4sfi66R07Ub3S8xtJSBNEa4d5/export?format=xlsx"

DIRECTORIO_BASE = os.path.dirname(os.path.abspath(__file__))
CARPETA_RECURSOS = os.path.join(DIRECTORIO_BASE, "recursos")

def obtener_ruta_imagen(nombre_buscado):
    if not os.path.exists(CARPETA_RECURSOS):
        return None
    for archivo in os.listdir(CARPETA_RECURSOS):
        nombre_sin_ext, _ = os.path.splitext(archivo)
        if nombre_sin_ext.lower().startswith(nombre_buscado.lower()):
            return os.path.join(CARPETA_RECURSOS, archivo)
    return None

def normalizar_codigo_barra(valor):
    if pd.isna(valor):
        return ""
    texto = str(valor).strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    return texto

def extraer_codigos_listados_anteriores(archivos_anteriores):
    codigos_previos = set()
    nombres_archivos = []

    for archivo in archivos_anteriores:
        nombres_archivos.append(archivo.name)
        try:
            xls = pd.ExcelFile(archivo)
            for hoja in xls.sheet_names:
                df_prev = pd.read_excel(xls, sheet_name=hoja)
                if df_prev.empty:
                    continue

                col_codigo = None
                for col in df_prev.columns:
                    col_limpia = str(col).strip().lower()
                    if "código" in col_limpia or "codigo" in col_limpia or "barra" in col_limpia:
                        col_codigo = col
                        break

                if col_codigo is not None:
                    codigos_limpios = (
                        df_prev[col_codigo]
                        .dropna()
                        .apply(normalizar_codigo_barra)
                    )
                    codigos_previos.update(c for c in codigos_limpios if c)
        except Exception as e:
            st.warning(f"No se pudo leer el listado anterior '{archivo.name}': {e}")

    return codigos_previos, nombres_archivos

def obtener_hoy_argentina():
    try:
        return datetime.now(ZoneInfo("America/Argentina/Buenos_Aires")).date()
    except Exception:
        return datetime.now().date()

@st.cache_data(ttl=300, show_spinner=False)
def cargar_promociones_cacheadas(fuente, _cache_buster=0):
    return leer_promociones(fuente)

def evaluar_vencimientos_promos(df_promos):
    if df_promos is None or df_promos.empty or "Fin" not in df_promos.columns:
        return pd.DataFrame()

    hoy = obtener_hoy_argentina()
    manana = hoy + timedelta(days=1)

    df = df_promos.copy()
    fechas_fin = pd.to_datetime(df["Fin"], errors="coerce", dayfirst=True).dt.date
    df["_fecha_fin"] = fechas_fin

    def clasificar(f):
        if pd.isna(f):
            return None
        if f < hoy:
            return "VENCIDA"
        if f == manana:
            return "VENCE MAÑANA"
        return None

    df["Estado Vencimiento"] = df["_fecha_fin"].apply(clasificar)
    alertas = df[df["Estado Vencimiento"].notna()].copy()

    if alertas.empty:
        return alertas

    alertas["Fecha Vencimiento"] = alertas["_fecha_fin"].apply(lambda d: d.strftime("%d/%m/%Y"))
    alertas["Días vs Hoy"] = alertas["_fecha_fin"].apply(lambda d: (d - hoy).days)

    prioridad = {"VENCE MAÑANA": 0, "VENCIDA": 1}
    alertas["_prio"] = alertas["Estado Vencimiento"].map(prioridad)
    alertas = alertas.sort_values(by=["_prio", "_fecha_fin"], ascending=[True, False])

    cols_preferidas = [
        c for c in [
            "Estado Vencimiento",
            "Fecha Vencimiento",
            "Días vs Hoy",
            "Proveedor",
            "Linea",
            "Hoja",
            "Código de Barras",
            "Descripción",
            "DTO",
        ] if c in alertas.columns
    ]
    return alertas[cols_preferidas].reset_index(drop=True)

RUTA_LOGO = obtener_ruta_imagen("gata_logo")
RUTA_PENSANDO = obtener_ruta_imagen("gata_pensando")
RUTA_EXITO = obtener_ruta_imagen("gata_exito")
RUTA_TRISTE = obtener_ruta_imagen("gata_triste")

# Configuración de página
st.set_page_config(
    page_title="Gestor de Promociones - Farmacia del Pueblo",
    page_icon=RUTA_LOGO if RUTA_LOGO else "💊",
    layout="centered"
)

# Estilos CSS avanzados para ocultar la interfaz por defecto de Streamlit
st.markdown("""
    <style>
    /* Ocultar barra superior (Header), botones de GitHub, Fork y menú de 3 puntos */
    [data-testid="stHeader"],
    header,
    .stAppHeader {
        display: none !important;
    }
    
    /* Ocultar pie de página por defecto */
    footer {
        display: none !important;
    }
    
    /* Ocultar el botón rojo/blanco inferior de Streamlit Cloud y estado */
    [data-testid="stStatusWidget"],
    [data-testid="stViewerBadge"],
    .stStatusWidget,
    #stDecoration,
    [data-testid="stDecoration"],
    div[class*="viewerBadge"] {
        display: none !important;
        visibility: hidden !important;
    }
    
    .stAppToolbar {
        display: none !important;
    }

    /* Estilos del encabezado principal */
    .main-header { font-size: 28px; font-weight: bold; color: #39476A; }
    .sub-header { font-size: 15px; color: #888888; margin-bottom: 20px; }
    div.stButton > button:first-child {
        background-color: #39476A;
        color: white;
        border-radius: 8px;
        font-weight: bold;
    }
    div.stButton > button:first-child:hover {
        background-color: #5B6598;
        color: white;
    }
    </style>
""", unsafe_allow_html=True)

# Encabezado principal
col_logo, col_titulo = st.columns([1.2, 3.8])
with col_logo:
    if RUTA_LOGO:
        st.image(RUTA_LOGO, width=120)
    else:
        st.write("💊")

with col_titulo:
    st.markdown('<div class="main-header">Farmacia del Pueblo</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">Gestor de Promociones | Cruce de listas con Stock local</div>', unsafe_allow_html=True)
    st.markdown('<div style="font-size: 13px; font-weight: 500; color: #5B6598; margin-top: -15px; margin-bottom: 20px;">Creado por: Farm. Leandro Leidi</div>', unsafe_allow_html=True)

# Pestañas
tab_sucursal, tab_marketing, tab_vencimientos = st.tabs([
    "🏬 Uso en Sucursal",
    "📢 Carga de Marketing",
    "⏰ Vencimientos"
])

# ============================================================
# PESTAÑA 1: SUCURSALES
# ============================================================
with tab_sucursal:
    st.subheader("Generar reporte para Sucursal")
    
    archivo_stock_subido = st.file_uploader(
        "1. Cargar archivo de Stock (.xlsx, .xls, .ods)",
        type=["xlsx", "xls", "ods"],
        key="uploader_stock"
    )
    
    if archivo_stock_subido is not None:
        ruta_stock_temp = "temp_stock_sucursal.xlsx"
        with open(ruta_stock_temp, "wb") as f:
            f.write(archivo_stock_subido.getbuffer())
        
        st.divider()
        st.subheader("2. Selección de Promociones")
        
        # Opción para usar promociones alternativas en la sesión local
        usar_promos_personalizadas = st.checkbox(
            "⚠️ Usar un archivo de promociones personalizado (solo para este cruce)",
            value=False
        )
        
        promociones_df = None
        
        if usar_promos_personalizadas:
            archivo_promos_subido = st.file_uploader(
                "Cargar lista de promociones propia (.xlsx, .xls, .ods)",
                type=["xlsx", "xls", "ods"],
                key="uploader_promos_custom"
            )
            if archivo_promos_subido is not None:
                ruta_promos_temp = "temp_promos_custom.xlsx"
                with open(ruta_promos_temp, "wb") as f:
                    f.write(archivo_promos_subido.getbuffer())
                try:
                    promociones_df = leer_promociones(ruta_promos_temp)
                    st.info("ℹ️ Usando la lista de promociones subida manualmente.")
                except Exception as e:
                    st.error(f"Error al leer el archivo de promociones subido: {e}")
                finally:
                    if os.path.exists(ruta_promos_temp):
                        os.remove(ruta_promos_temp)
            else:
                st.warning("Por favor, sube el archivo de promociones personalizado para continuar.")
        else:
            try:
                with st.spinner("Descargando base de promociones general desde Google Drive..."):
                    promociones_df = leer_promociones(URL_GOOGLE_DRIVE)
            except Exception as e:
                st.error(f"⚠️ No se pudo obtener la lista de promociones desde Google Drive. Detalles: {e}")

        # Si tenemos un dataframe de promociones válido (sea de Drive o personalizado)
        if promociones_df is not None and not promociones_df.empty:
            st.divider()
            st.write("**3. Filtros opcionales**")
            
            col_img_filtro, col_txt = st.columns([1, 2.5])
            with col_img_filtro:
                if RUTA_PENSANDO:
                    st.image(RUTA_PENSANDO, caption="Filtrando...", width=160)
            
            with col_txt:
                tipo_filtro = st.radio(
                    "¿Cómo querés filtrar las promociones?",
                    ["Mostrar todas", "Filtrar por Proveedor", "Filtrar por Línea", "Filtrar por Hoja"],
                    horizontal=False
                )
            
            promociones_filtradas = promociones_df.copy()
            
            if tipo_filtro == "Filtrar por Proveedor":
                opciones = sorted([str(x) for x in promociones_df["Proveedor"].dropna().unique() if str(x).strip() != ""])
                sel = st.multiselect("Seleccioná los proveedores:", opciones)
                if sel:
                    promociones_filtradas = promociones_df[promociones_df["Proveedor"].astype(str).isin(sel)]
            
            elif tipo_filtro == "Filtrar por Línea":
                opciones = sorted([str(x) for x in promociones_df["Linea"].dropna().unique() if str(x).strip() != ""])
                sel = st.multiselect("Seleccioná las líneas:", opciones)
                if sel:
                    promociones_filtradas = promociones_df[promociones_df["Linea"].astype(str).isin(sel)]
                    
            elif tipo_filtro == "Filtrar por Hoja":
                opciones = sorted([str(x) for x in promociones_df["Hoja"].dropna().unique() if str(x).strip() != ""])
                sel = st.multiselect("Seleccioná las hojas:", opciones)
                if sel:
                    promociones_filtradas = promociones_df[promociones_df["Hoja"].astype(str).isin(sel)]

            st.divider()
            st.write("**4. Función extra: Comparar con listados anteriores (opcional)**")

            filtrar_solo_novedades = st.checkbox(
                "🆕 Mostrar solo productos nuevos respecto a listados anteriores",
                value=False,
                help="Subí uno o más reportes de promociones en stock generados antes para ver solo los productos que no aparecían en ellos."
            )

            listados_previos_subidos = []
            if filtrar_solo_novedades:
                listados_previos_subidos = st.file_uploader(
                    "Seleccioná uno o más listados anteriores (.xlsx)",
                    type=["xlsx"],
                    accept_multiple_files=True,
                    key="uploader_listados_anteriores"
                )

            st.divider()

            # Opción para separar las hojas de control
            dividir_hojas_control = st.checkbox(
                "📄 Separar las hojas de Control por cada hoja del Excel de Marketing",
                value=False,
                help="Si está marcado, creará una hoja 'Control - <Nombre>' por cada sección/hoja de marketing. Si no, generará una sola hoja 'Control'."
            )

            if st.button("🚀 Procesar y Generar Reporte", use_container_width=True):
                with st.spinner("Cruzando promociones con el stock..."):
                    stock_df = leer_stock(ruta_stock_temp)
                    resultado = cruzar_promociones_stock(promociones_filtradas, stock_df)

                    if not resultado.empty and filtrar_solo_novedades and listados_previos_subidos:
                        codigos_previos, refs = extraer_codigos_listados_anteriores(listados_previos_subidos)
                        if codigos_previos and "Código de Barras" in resultado.columns:
                            total_antes = len(resultado)
                            codigos_actuales = resultado["Código de Barras"].apply(normalizar_codigo_barra)
                            resultado = resultado[~codigos_actuales.isin(codigos_previos)].copy()
                            if not resultado.empty:
                                resultado["Referencia Anterior"] = ", ".join(refs)
                            st.info(
                                f"ℹ️ Comparado contra {len(refs)} listado(s) anterior(es): "
                                f"se descartaron {total_antes - len(resultado)} ya existentes y quedaron {len(resultado)} producto(s) nuevo(s)."
                            )
                
                if resultado.empty:
                    col_triste_txt, col_triste_img = st.columns([2.5, 1])
                    with col_triste_txt:
                        if filtrar_solo_novedades and listados_previos_subidos:
                            st.warning("No se encontraron productos nuevos respecto a los listados anteriores seleccionados.")
                        else:
                            st.error("No se encontraron coincidencias para los productos de tu stock con la selección realizada.")
                    with col_triste_img:
                        if RUTA_TRISTE:
                            st.image(RUTA_TRISTE, width=160)
                else:
                    col_exito_txt, col_exito_img = st.columns([2.5, 1])
                    with col_exito_txt:
                        st.success("¡Cruce realizado con éxito!")
                        
                        col1, col2, col3, col4 = st.columns(4)
                        col1.metric("Promociones", len(resultado))
                        
                        vencidas = (resultado["Estado"] == "VENCIDA").sum() if "Estado" in resultado.columns else 0
                        vence_manana = (resultado["Estado"] == "VENCE MAÑANA").sum() if "Estado" in resultado.columns else 0
                        duplicados = (resultado["Revisar duplicado"] == "SI").sum() if "Revisar duplicado" in resultado.columns else 0
                        
                        col2.metric("Vencidas", vencidas)
                        col3.metric("Vencen Mañana", vence_manana)
                        col4.metric("Duplicadas", duplicados)
                        
                    with col_exito_img:
                        if RUTA_EXITO:
                            st.image(RUTA_EXITO, caption="¡Promos encontradas!", width=160)
                    
                    output = io.BytesIO()
                    generar_excel(resultado, output, dividir_control=dividir_hojas_control)
                    bytes_excel = output.getvalue()
                    
                    st.download_button(
                        label="📥 Descargar Reporte en Excel (.xlsx)",
                        data=bytes_excel,
                        file_name="Promociones_en_Stock.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )

                    if os.path.exists(ruta_stock_temp):
                        os.remove(ruta_stock_temp)

# ============================================================
# PESTAÑA 2: INFORMACIÓN DE MARKETING
# ============================================================
with tab_marketing:
    st.subheader("Origen de Datos Central - Diciembre 2026")
    st.info("ℹ️ La aplicación lee las promociones por defecto directamente desde la carpeta de Google Drive.")
    st.write("Cada vez que el equipo de Marketing reemplace o edite este archivo en Google Drive, todas las sucursales verán la información actualizada sin necesidad de reiniciar la web.")

# ============================================================
# PESTAÑA 3: ALERTAS DE VENCIMIENTOS
# ============================================================
with tab_vencimientos:
    st.subheader("Control de Promociones por Vencer o Vencidas")
    hoy_arg = obtener_hoy_argentina()
    st.caption(f"Fecha de referencia: **{hoy_arg.strftime('%d/%m/%Y')}** (detecta promos que vencen mañana o ya vencieron).")

    if "buster_vencimientos" not in st.session_state:
        st.session_state["buster_vencimientos"] = 0

    col_btn_ref, col_chk_custom = st.columns([1.2, 2.8])
    with col_btn_ref:
        if st.button("🔄 Actualizar ahora", key="btn_refresh_vencimientos", use_container_width=True):
            st.session_state["buster_vencimientos"] += 1

    with col_chk_custom:
        usar_promos_venc = st.checkbox(
            "⚠️ Cargar otro Excel de promociones para revisar vencimientos",
            value=False,
            key="chk_promos_venc_custom"
        )

    df_promos_venc = None

    if usar_promos_venc:
        archivo_venc_subido = st.file_uploader(
            "Subí el archivo de promociones (.xlsx, .xls, .ods)",
            type=["xlsx", "xls", "ods"],
            key="uploader_promos_venc"
        )
        if archivo_venc_subido is not None:
            ext = os.path.splitext(archivo_venc_subido.name)[1] or ".xlsx"
            ruta_temp_venc = f"temp_promos_venc{ext}"
            with open(ruta_temp_venc, "wb") as f:
                f.write(archivo_venc_subido.getbuffer())
            try:
                with st.spinner("Analizando fechas del archivo subido..."):
                    df_promos_venc = leer_promociones(ruta_temp_venc)
            except Exception as e:
                st.error(f"Error al leer el archivo de promociones: {e}")
            finally:
                if os.path.exists(ruta_temp_venc):
                    os.remove(ruta_temp_venc)
        else:
            st.info("Subí un archivo de promociones para ver sus vencimientos.")
    else:
        try:
            with st.spinner("Consultando promociones desde Google Drive..."):
                df_promos_venc = cargar_promociones_cacheadas(
                    URL_GOOGLE_DRIVE,
                    _cache_buster=st.session_state["buster_vencimientos"]
                )
        except Exception as e:
            st.error(f"⚠️ No se pudieron obtener las promociones desde Google Drive: {e}")

    if df_promos_venc is not None and not df_promos_venc.empty:
        alertas_df = evaluar_vencimientos_promos(df_promos_venc)

        if alertas_df.empty:
            st.success("🎉 No hay promociones vencidas ni que venzan mañana en este listado.")
        else:
            m1, m2, m3 = st.columns(3)
            cant_manana = int((alertas_df["Estado Vencimiento"] == "VENCE MAÑANA").sum())
            cant_vencidas = int((alertas_df["Estado Vencimiento"] == "VENCIDA").sum())
            m1.metric("Total Alertas", len(alertas_df))
            m2.metric("Vencen Mañana", cant_manana)
            m3.metric("Ya Vencidas", cant_vencidas)

            filtro_estado = st.radio(
                "Mostrar:",
                ["Todas (Vencen mañana + Vencidas)", "Solo VENCE MAÑANA", "Solo VENCIDA"],
                horizontal=True,
                key="radio_filtro_venc"
            )

            vista_df = alertas_df.copy()
            if filtro_estado == "Solo VENCE MAÑANA":
                vista_df = vista_df[vista_df["Estado Vencimiento"] == "VENCE MAÑANA"]
            elif filtro_estado == "Solo VENCIDA":
                vista_df = vista_df[vista_df["Estado Vencimiento"] == "VENCIDA"]

            st.dataframe(vista_df, use_container_width=True, hide_index=True)

            buf_venc = io.BytesIO()
            with pd.ExcelWriter(buf_venc, engine="openpyxl") as writer:
                vista_df.to_excel(writer, index=False, sheet_name="Vencimientos")
            st.download_button(
                label="📥 Descargar listado de vencimientos (.xlsx)",
                data=buf_venc.getvalue(),
                file_name=f"Vencimientos_Promos_{hoy_arg.strftime('%Y-%m-%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
```[cite: 9]

Probá subirlo y fijate cómo responde en la pestaña **⏰ Vencimientos**; si notás que alguna columna de fecha viene con otro formato o querés sumar algún filtro adicional (como por proveedor o línea dentro de las alertas), lo ajustamos enseguida.
