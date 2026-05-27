# -*- coding: utf-8 -*-
"""
Created on Wed May 27 11:19:07 2026

@author: es-edgara
"""
import subprocess
import streamlit as st
from datetime import datetime
import os
import time
import pythoncom
import win32com.client
import sys
import shutil
import pandas as pd
from pathlib import Path
from io import BytesIO
import base64
import hashlib


st.set_page_config(page_title="Procesador Facturas", layout="wide")

BASE_SCRIPTS_PATH = r"H:\003_Python\001_Projects\021_AI\001_Agent_Invoices\000_InvoiceManager"

st.title("📦 Procesador Facturas desde Outlook")

# ==========================================================
# SESSION STATE
# ==========================================================
if "validation_results" not in st.session_state:
    st.session_state.validation_results = None

if "preview_results" not in st.session_state:
    st.session_state.preview_results = None

if "report_df" not in st.session_state:
    st.session_state.report_df = None

if "selected_report_files" not in st.session_state:
    st.session_state.selected_report_files = []

if "last_fecha_key" not in st.session_state:
    st.session_state.last_fecha_key = None

if "canvas_message" not in st.session_state:
    st.session_state.canvas_message = None
    
if "show_reports_panel" not in st.session_state:
    st.session_state.show_reports_panel = False

if "report_selection_signature" not in st.session_state:
    st.session_state.report_selection_signature = ""

if "report_load_message" not in st.session_state:
    st.session_state.report_load_message = None

if "show_review_panel" not in st.session_state:
    st.session_state.show_review_panel = False

if "selected_review_folders" not in st.session_state:
    st.session_state.selected_review_folders = []

if "selected_invoice_file" not in st.session_state:
    st.session_state.selected_invoice_file = None

if "invoice_review_message" not in st.session_state:
    st.session_state.invoice_review_message = None

if "invoice_reject_mode" not in st.session_state:
    st.session_state.invoice_reject_mode = False
    
if "precheck_hash_result" not in st.session_state:
    st.session_state.precheck_hash_result = None



# ==========================================================
# SIDEBAR CONFIG
# ==========================================================
st.sidebar.header("⚙️ Configuración")

# ---- BASE FOLDER ----
base_dir = st.sidebar.text_input("📁 Carpeta base", r"C:\adjuntos_minutas")

# ---- FECHAS ----
st.sidebar.subheader("📅 Fechas")
modo_fecha = st.sidebar.radio("Modo", ["Día único", "Rango de fechas"], key="modo_fecha")
hoy = datetime.today()

if modo_fecha == "Día único":
    fecha_inicio = st.sidebar.date_input("Fecha", hoy, key="fecha_unica")
    fecha_fin = fecha_inicio
else:
    fecha_inicio = st.sidebar.date_input("Fecha inicio", hoy, key="fecha_inicio")
    fecha_fin = st.sidebar.date_input("Fecha fin", hoy, key="fecha_fin")

# ---- REFRESH AUTOMÁTICO POR CAMBIO DE FECHA ----
fecha_key_actual = f"{modo_fecha}|{fecha_inicio}|{fecha_fin}"

if st.session_state.last_fecha_key is None:
    st.session_state.last_fecha_key = fecha_key_actual

if st.session_state.last_fecha_key != fecha_key_actual:
    st.session_state.validation_results = None
    st.session_state.preview_results = None
    st.session_state.report_df = None
    st.session_state.selected_report_files = []
    st.session_state.canvas_message = "🔄 Canvas refrescado por cambio de fecha."
    st.session_state.last_fecha_key = fecha_key_actual

# ---- OUTLOOK ----
st.sidebar.subheader("📧 Outlook")
mailbox_name = st.sidebar.text_input("Mailbox", "Minutas Legal", key="mailbox_name")
carpeta_outlook = st.sidebar.text_input(
    "Carpeta (dentro de Bandeja de entrada)",
    "HECHO",
    key="carpeta_outlook"
)

limite_correos = st.sidebar.number_input("Límite correos", value=1000, min_value=1, key="limite_correos")
limite_adjuntos = st.sidebar.number_input("Límite adjuntos", value=1000, min_value=1, key="limite_adjuntos")

solo_adjuntos = st.sidebar.checkbox("Solo con adjuntos", True, key="solo_adjuntos")
guardar_correo = st.sidebar.checkbox("Guardar correo", True, key="guardar_correo")
ignorar_checkpoint = st.sidebar.checkbox("Ignorar checkpoint", True, key="ignorar_checkpoint")

# ---- OCR ----
st.sidebar.subheader("🧠 OCR")
modo_ocr = st.sidebar.radio("Modo OCR", ["Automático", "Forzar OCR"], key="modo_ocr")

# ---- MATCHING ----
st.sidebar.subheader("🏢 Proveedores")
prov_folder = st.sidebar.text_input(
    "Carpeta proveedores",
    r"F:\Strategy\es-oracle\TO_PRA\Suppliers",
    key="prov_folder"
)

umbral_cif = st.sidebar.slider("Umbral CIF", 0.0, 1.0, 0.80, key="umbral_cif")
umbral_nombre = st.sidebar.slider("Umbral Nombre", 0.0, 1.0, 0.80, key="umbral_nombre")
activar_rename = st.sidebar.checkbox("Renombrar PDFs", True, key="activar_rename")
solo_excel = st.sidebar.checkbox("Solo generar Excel (sin copiar PDFs)", False, key="solo_excel")

# ---- LIMPIEZA FINAL PIPELINE ----
st.sidebar.subheader("🧹 Limpieza pipeline")
ejecutar_limpieza = st.sidebar.checkbox("Activar limpieza al final", True, key="ejecutar_limpieza")

# ---- CONFIRMACIÓN EJECUCIÓN ----
st.sidebar.subheader("✅ Confirmación")
confirm_run = st.sidebar.checkbox("Confirmo que quiero ejecutar el pipeline", True, key="confirm_run")

# ---- PREVIEW OPT ----
st.sidebar.subheader("🔎 Preview")
contar_pdfs_exacto = st.sidebar.checkbox("Contar PDFs exacto (más lento)", False, key="contar_pdfs_exacto")


# ==========================================================
# UTILIDADES
# ==========================================================
def buscar_carpeta(parent, nombre):
    for f in parent.Folders:
        if nombre.upper() in f.Name.upper():
            return f
    return None


def validate_config():
    checks = []

    if os.path.exists(base_dir):
        checks.append("✅ Carpeta base OK")
    else:
        checks.append("⚠️ Carpeta base no existe, se creará en ejecución si el script lo permite")

    if os.path.exists(prov_folder):
        checks.append("✅ Carpeta proveedores OK")
    else:
        checks.append("⚠️ Carpeta proveedores NO encontrada, afecta matching")

    carpetas_esperadas = [
        "000_Control",
        "001_Adjuntos",
        "002_Correos",
        "003_Facturas_procesadas",
        "004_Textos_normalizados",
        "005_Renombres",
        "006_RevisadosAprobados",
        "007_Duplicados"
    ]

    for carpeta in carpetas_esperadas:
        ruta = os.path.join(base_dir, carpeta)
        if os.path.exists(ruta):
            checks.append(f"✅ Carpeta encontrada: {carpeta}")
        else:
            checks.append(f"⚠️ No existe carpeta: {carpeta}")

    return checks

# ==========================================================
# PREVIEW OUTLOOK
# ==========================================================
def preview_data(fecha_inicio, fecha_fin, mailbox_name, carpeta_nombre, limite=1000, contar_pdfs=False):
    pythoncom.CoInitialize()

    try:
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

        try:
            mailbox = outlook.Folders[mailbox_name]
        except Exception as e:
            st.error(f"No se encontró el mailbox: {mailbox_name} | {e}")
            return None

        inbox = buscar_carpeta(mailbox, "Bandeja de entrada")
        if inbox is None:
            st.error("No se encontró 'Bandeja de entrada' dentro del mailbox.")
            return None

        target_folder = buscar_carpeta(inbox, carpeta_nombre)
        if target_folder is None:
            st.error(f"No se encontró la carpeta: {carpeta_nombre}")
            return None

        messages = target_folder.Items
        messages.Sort("[ReceivedTime]", True)

        inicio_dt = datetime.combine(fecha_inicio, datetime.min.time())
        fin_dt = datetime.combine(fecha_fin, datetime.max.time())

        total = 0
        con_adjuntos = 0
        total_adjuntos = 0
        total_pdfs = 0
        scanned = 0

        status = st.status("Leyendo Outlook…", expanded=False)

        for msg in messages:
            scanned += 1

            if total >= int(limite):
                break

            try:
                received = msg.ReceivedTime
                received_dt = received.replace(tzinfo=None) if hasattr(received, "replace") else received

                if received_dt > fin_dt:
                    continue

                if received_dt < inicio_dt:
                    break

                total += 1

                att_count = msg.Attachments.Count
                if att_count > 0:
                    con_adjuntos += 1
                    total_adjuntos += att_count

                    if contar_pdfs:
                        for i in range(1, att_count + 1):
                            try:
                                att = msg.Attachments.Item(i)
                                if str(att.FileName).lower().endswith(".pdf"):
                                    total_pdfs += 1
                            except Exception:
                                continue

                if scanned % 100 == 0:
                    status.update(
                        label=f"Leyendo Outlook… revisados {scanned} correos",
                        state="running"
                    )

            except Exception:
                continue

        status.update(label="Preview completado ✅", state="complete")

        pdfs = total_pdfs if contar_pdfs else total_adjuntos

        return {
            "correos": total,
            "correos_adjuntos": con_adjuntos,
            "adjuntos": total_adjuntos,
            "pdfs": pdfs,
            "scanned": scanned
        }

    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


# ==========================================================
# EJECUCIÓN SCRIPTS
# ==========================================================
def run_script(script_name):
    script_path = os.path.join(BASE_SCRIPTS_PATH, script_name)

    if not os.path.exists(script_path):
        st.error(f"❌ No existe el script: {script_path}")
        return False

    st.code(f">>> Ejecutando {script_name}", language="bash")

    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"

# Config enviada desde Streamlit al script hijo
    env["APP_BASE_DIR"] = base_dir
    env["APP_MAILBOX_NAME"] = mailbox_name
    env["APP_CARPETA_OUTLOOK"] = carpeta_outlook

    env["APP_FECHA_INICIO"] = fecha_inicio.strftime("%d/%m/%Y")
    env["APP_FECHA_FIN"] = fecha_fin.strftime("%d/%m/%Y")

    env["APP_LIMITE_CORREOS"] = str(int(limite_correos))
    env["APP_LIMITE_ARCHIVOS"] = str(int(limite_adjuntos))

    env["APP_SOLO_CON_ADJUNTOS"] = "1" if solo_adjuntos else "0"
    env["APP_GUARDAR_CORREO"] = "1" if guardar_correo else "0"
    env["APP_IGNORAR_CHECKPOINT"] = "1" if ignorar_checkpoint else "0"

# Importante: usar la carpeta seleccionada, por ejemplo HECHO
    env["APP_USAR_INBOX_POR_DEFECTO"] = "0"

    cmd = [sys.executable, "-u", script_path]

    placeholder = st.empty()
    output_lines = []

    try:
        process = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            cwd=BASE_SCRIPTS_PATH,
            env=env
        )
    except Exception as e:
        st.error(f"❌ No se pudo lanzar el proceso: {e}")
        return False

    for line in process.stdout:
        output_lines.append(line)
        placeholder.code("".join(output_lines[-35:]), language="bash")

    process.wait()

    if process.returncode != 0:
        st.error(f"❌ Error en {script_name} code={process.returncode}")
        return False

    st.success(f"✅ {script_name} completado")
    return True


def run_pipeline():
    st.subheader("🧹 Paso 0: Limpieza automática inicial")
    ejecutar_limpieza_automatica_pipeline()

    st.subheader("🛡️ Paso 0.5: Control HASH previo sobre archivos existentes")
    resultado_hash = analizar_adjuntos_y_mover_duplicados()
    st.session_state.precheck_hash_result = resultado_hash
    mostrar_resumen_control_hash(resultado_hash)

    if not resultado_hash["ok"]:
        st.error("❌ Se detiene el pipeline porque hubo errores en el control HASH previo.")
        return False

    st.subheader("📧 Paso 1: Descargar correos y adjuntos")
    if not run_script("001_Email_access_extract.py"):
        return False

    st.subheader("📄 Paso 2: Extraer texto PDFs OCR")
    if not run_script("002_ExtractTextFacs.py"):
        return False

    st.subheader("🧠 Paso 3: Normalizar + Matching + Renombrado")
    if not run_script("003_Normalizar_Texto.py"):
        return False

    return True


def run_clean():
    st.subheader("🧹 Limpieza 004_LimpiarFolder.py")
    return run_script("004_LimpiarFolder.py")


# ==========================================================
# LIMPIEZA MANUAL DE CARPETAS
# ==========================================================
def limpiar_contenido_carpeta(folder_path):
    """
    Limpia archivos y subcarpetas dentro de una carpeta,
    pero no elimina la carpeta raíz.
    """
    if not os.path.exists(folder_path):
        return False, f"No existe: {folder_path}"

    errores = []

    for item in os.listdir(folder_path):
        item_path = os.path.join(folder_path, item)

        try:
            if os.path.isfile(item_path) or os.path.islink(item_path):
                os.remove(item_path)
            elif os.path.isdir(item_path):
                shutil.rmtree(item_path)
        except Exception as e:
            errores.append(f"{item_path} | {e}")

    if errores:
        return False, "\n".join(errores)

    return True, f"Limpieza completada: {folder_path}"


def ejecutar_limpieza_manual(carpetas):
    resultados = []

    for carpeta in carpetas:
        ruta = os.path.join(base_dir, carpeta)
        ok, msg = limpiar_contenido_carpeta(ruta)

        if ok:
            resultados.append(f"✅ {msg}")
        else:
            resultados.append(f"⚠️ {msg}")

    return resultados

def ejecutar_limpieza_automatica_pipeline():
    """
    Limpieza automática al iniciar pipeline.
    Limpia solo carpetas temporales/controladas del flujo.
    No limpia histórico, duplicados, aprobados ni renombres.
    """
    carpetas_auto = [
        "001_Adjuntos",
        "002_Correos",
        "003_Facturas_procesadas"
    ]

    st.subheader("🧹 Limpieza automática inicial")

    with st.spinner("Limpiando carpetas temporales antes del pipeline…"):
        resultados = ejecutar_limpieza_manual(carpetas_auto)

    for r in resultados:
        st.write(r)

    return True


# ==========================================================
# REPORTES
# ==========================================================
def obtener_ultimos_excels(report_folder, limite=10):
    if not os.path.exists(report_folder):
        return []

    extensiones = ["*.xlsx", "*.xls"]
    archivos = []

    for ext in extensiones:
        archivos.extend(Path(report_folder).glob(ext))

    archivos = sorted(
        archivos,
        key=lambda x: x.stat().st_mtime,
        reverse=True
    )

    return archivos[:limite]


def leer_y_unir_excels(files):
    dfs = []

    for file in files:
        try:
            if str(file).lower().endswith(".xlsx"):
                df = pd.read_excel(file, engine="openpyxl")
            else:
                df = pd.read_excel(file, engine="xlrd")

            df.insert(0, "Archivo_origen", os.path.basename(file))
            dfs.append(df)

        except Exception as e:
            st.warning(f"⚠️ No se pudo leer {os.path.basename(file)} | {e}")

    if not dfs:
        return None

    return pd.concat(dfs, ignore_index=True)


def generar_excel_bytes(df):
    """
    Genera un archivo Excel en memoria para descargarlo desde Streamlit.
    Compatible con Streamlit normal y compilado.
    """
    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Informe")

    output.seek(0)
    return output.getvalue()


def nombre_reporte_export():
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"informe_unificado_{timestamp}.xlsx"



def filtrar_historico_outlook_df(df, modo_filtro, fecha_inicio_hist=None, fecha_fin_hist=None):
    """
    Filtra el dataframe del HistoricoDeArchivosOutlook.

    modo_filtro:
    - "Último día procesado": muestra solo registros del último día disponible.
    - "Rango de fechas": filtra entre fecha_inicio_hist y fecha_fin_hist.
    - "Todo": no aplica filtro.
    """

    if df is None or df.empty:
        return df

    # Preferimos FechaRegistro porque en Fase 1 FechaCorreo puede venir vacía.
    columna_fecha = None

    if "FechaRegistro" in df.columns:
        columna_fecha = "FechaRegistro"
    elif "FechaCorreo" in df.columns:
        columna_fecha = "FechaCorreo"
    else:
        return df

    df = df.copy()
    df["_FechaFiltroDT"] = pd.to_datetime(df[columna_fecha], errors="coerce")

    fechas_validas = df["_FechaFiltroDT"].dropna()

    if fechas_validas.empty:
        return df.drop(columns=["_FechaFiltroDT"], errors="ignore")

    if modo_filtro == "Último día procesado":
        ultima_fecha = fechas_validas.max().date()
        df = df[df["_FechaFiltroDT"].dt.date == ultima_fecha]

    elif modo_filtro == "Rango de fechas":
        if fecha_inicio_hist is not None and fecha_fin_hist is not None:
            ini = pd.to_datetime(fecha_inicio_hist)
            fin = pd.to_datetime(fecha_fin_hist) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)

            df = df[
                (df["_FechaFiltroDT"] >= ini) &
                (df["_FechaFiltroDT"] <= fin)
            ]

    elif modo_filtro == "Todo":
        pass

    return df.drop(columns=["_FechaFiltroDT"], errors="ignore")





# ==========================================================
# CONTROL HASH / HISTÓRICO OUTLOOK / DUPLICADOS
# ==========================================================
def obtener_ruta_historico_outlook():
    control_folder = os.path.join(base_dir, "000_Control")
    os.makedirs(control_folder, exist_ok=True)
    return os.path.join(control_folder, "HistoricoDeArchivosOutlook.xlsx")


def obtener_ruta_duplicados_dia():
    fecha_dia = datetime.now().strftime("%Y%m%d")
    dup_folder = os.path.join(base_dir, "007_Duplicados", fecha_dia)
    os.makedirs(dup_folder, exist_ok=True)
    return dup_folder


def calcular_hash_sha256(file_path, chunk_size=1024 * 1024):
    sha256 = hashlib.sha256()

    with open(file_path, "rb") as f:
        while True:
            chunk = f.read(chunk_size)
            if not chunk:
                break
            sha256.update(chunk)

    return sha256.hexdigest()


def columnas_historico_outlook():
    return [
        "FechaRegistro",
        "FechaCorreo",
        "AsuntoCorreo",
        "Mailbox",
        "CarpetaOutlook",
        "NombreArchivoOriginal",
        "NombreArchivoGuardado",
        "HashSHA256",
        "TamanoBytes",
        "RutaOriginal",
        "RutaDestino",
        "EstadoArchivo",
        "EsDuplicado",
        "FechaPrimerRegistro",
        "ArchivoPrimerRegistro",
        "HashDuplicadoDe",
        "Observacion"
    ]


def cargar_historico_outlook():
    historico_path = obtener_ruta_historico_outlook()
    cols = columnas_historico_outlook()

    if not os.path.exists(historico_path):
        return pd.DataFrame(columns=cols)

    try:
        df = pd.read_excel(historico_path, engine="openpyxl")

        for col in cols:
            if col not in df.columns:
                df[col] = ""

        return df[cols]

    except Exception as e:
        st.warning(f"⚠️ No se pudo leer histórico Outlook. Se creará uno nuevo. Detalle: {e}")
        return pd.DataFrame(columns=cols)


def guardar_historico_outlook_append(df_nuevos):
    historico_path = obtener_ruta_historico_outlook()
    cols = columnas_historico_outlook()

    try:
        df_hist = cargar_historico_outlook()

        for col in cols:
            if col not in df_nuevos.columns:
                df_nuevos[col] = ""

        df_final = pd.concat([df_hist, df_nuevos[cols]], ignore_index=True)
        df_final.to_excel(historico_path, index=False, engine="openpyxl")

        return True, historico_path

    except Exception as e:
        return False, str(e)


def generar_ruta_unica(dest_folder, file_name):
    destino = os.path.join(dest_folder, file_name)

    if not os.path.exists(destino):
        return destino

    stem = Path(file_name).stem
    suffix = Path(file_name).suffix
    stamp = datetime.now().strftime("%H%M%S")

    return os.path.join(dest_folder, f"{stem}_{stamp}{suffix}")


def obtener_archivos_adjuntos_actuales():
    adjuntos_folder = os.path.join(base_dir, "001_Adjuntos")

    if not os.path.exists(adjuntos_folder):
        os.makedirs(adjuntos_folder, exist_ok=True)
        return []

    archivos = []

    for path in Path(adjuntos_folder).rglob("*"):
        if path.is_file():
            # Evita temporales de Excel o archivos basura
            if path.name.startswith("~$"):
                continue
            archivos.append(path)

    return archivos


def analizar_adjuntos_y_mover_duplicados():
    """
    Fase 1:
    - Revisa archivos actuales en 001_Adjuntos.
    - Calcula hash.
    - Compara contra histórico.
    - Detecta duplicados internos de la misma tanda.
    - Mueve duplicados a 007_Duplicados/YYYYMMDD.
    - Registra todo en HistoricoDeArchivosOutlook.xlsx.
    """
    fecha_registro = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    archivos = obtener_archivos_adjuntos_actuales()
    historico = cargar_historico_outlook()

    registros = []
    errores = []
    hashes_vistos_en_tanda = {}

    total_archivos = len(archivos)
    total_nuevos = 0
    total_duplicados = 0
    total_movidos = 0

    if total_archivos == 0:
        return {
            "ok": True,
            "total_archivos": 0,
            "total_nuevos": 0,
            "total_duplicados": 0,
            "total_movidos": 0,
            "errores": [],
            "df": pd.DataFrame(columns=columnas_historico_outlook()),
            "historico_path": obtener_ruta_historico_outlook()
        }

    historico_hashes = set()

    if not historico.empty and "HashSHA256" in historico.columns:
        historico_hashes = set(
            historico["HashSHA256"]
            .dropna()
            .astype(str)
            .str.strip()
            .tolist()
        )

    dup_folder = obtener_ruta_duplicados_dia()

    for file_path in archivos:
        file_path = Path(file_path)

        try:
            hash_file = calcular_hash_sha256(file_path)
            size_file = file_path.stat().st_size

            estado = "Nuevo"
            es_duplicado = "No"
            fecha_primer_registro = ""
            archivo_primer_registro = ""
            hash_duplicado_de = ""
            observacion = "Archivo nuevo detectado en 001_Adjuntos por Fase 1 Streamlit."
            ruta_destino = str(file_path)

            # 1) Duplicado histórico
            if hash_file in historico_hashes:
                estado = "Duplicado"
                es_duplicado = "Sí"
                hash_duplicado_de = hash_file
                observacion = "Duplicado histórico detectado por hash. Movido a 007_Duplicados."

                primer_match = historico[
                    historico["HashSHA256"].astype(str).str.strip() == hash_file
                ]

                if not primer_match.empty:
                    primer = primer_match.iloc[0]
                    fecha_primer_registro = str(primer.get("FechaRegistro", ""))
                    archivo_primer_registro = str(
                        primer.get("NombreArchivoGuardado", "")
                        or primer.get("NombreArchivoOriginal", "")
                    )

                destino = generar_ruta_unica(dup_folder, file_path.name)

                try:
                    shutil.move(str(file_path), destino)
                    ruta_destino = destino
                    total_movidos += 1
                except Exception as e:
                    estado = "ErrorMoviendoDuplicado"
                    observacion = f"Duplicado detectado, pero no se pudo mover: {e}"
                    errores.append(f"{file_path} | {e}")

                total_duplicados += 1

            # 2) Duplicado dentro de la misma tanda
            elif hash_file in hashes_vistos_en_tanda:
                estado = "Duplicado"
                es_duplicado = "Sí"
                hash_duplicado_de = hash_file
                observacion = "Duplicado interno detectado en la misma tanda. Movido a 007_Duplicados."

                primer_tanda = hashes_vistos_en_tanda[hash_file]
                fecha_primer_registro = primer_tanda.get("FechaRegistro", "")
                archivo_primer_registro = primer_tanda.get("NombreArchivoGuardado", "")

                destino = generar_ruta_unica(dup_folder, file_path.name)

                try:
                    shutil.move(str(file_path), destino)
                    ruta_destino = destino
                    total_movidos += 1
                except Exception as e:
                    estado = "ErrorMoviendoDuplicado"
                    observacion = f"Duplicado interno detectado, pero no se pudo mover: {e}"
                    errores.append(f"{file_path} | {e}")

                total_duplicados += 1

            # 3) Nuevo
            else:
                total_nuevos += 1
                hashes_vistos_en_tanda[hash_file] = {
                    "FechaRegistro": fecha_registro,
                    "NombreArchivoGuardado": file_path.name
                }

            registros.append({
                "FechaRegistro": fecha_registro,
                "FechaCorreo": "",
                "AsuntoCorreo": "No disponible en Fase 1 Streamlit",
                "Mailbox": mailbox_name,
                "CarpetaOutlook": carpeta_outlook,
                "NombreArchivoOriginal": file_path.name,
                "NombreArchivoGuardado": file_path.name,
                "HashSHA256": hash_file,
                "TamanoBytes": size_file,
                "RutaOriginal": str(file_path),
                "RutaDestino": ruta_destino,
                "EstadoArchivo": estado,
                "EsDuplicado": es_duplicado,
                "FechaPrimerRegistro": fecha_primer_registro,
                "ArchivoPrimerRegistro": archivo_primer_registro,
                "HashDuplicadoDe": hash_duplicado_de,
                "Observacion": observacion
            })

        except Exception as e:
            errores.append(f"{file_path} | Error calculando hash: {e}")

            registros.append({
                "FechaRegistro": fecha_registro,
                "FechaCorreo": "",
                "AsuntoCorreo": "No disponible en Fase 1 Streamlit",
                "Mailbox": mailbox_name,
                "CarpetaOutlook": carpeta_outlook,
                "NombreArchivoOriginal": file_path.name,
                "NombreArchivoGuardado": file_path.name,
                "HashSHA256": "",
                "TamanoBytes": "",
                "RutaOriginal": str(file_path),
                "RutaDestino": str(file_path),
                "EstadoArchivo": "ErrorHash",
                "EsDuplicado": "",
                "FechaPrimerRegistro": "",
                "ArchivoPrimerRegistro": "",
                "HashDuplicadoDe": "",
                "Observacion": f"Error calculando hash: {e}"
            })

    df_registros = pd.DataFrame(registros, columns=columnas_historico_outlook())

    ok_hist, msg_hist = guardar_historico_outlook_append(df_registros)

    if not ok_hist:
        errores.append(f"Error guardando histórico: {msg_hist}")

    return {
        "ok": len(errores) == 0,
        "total_archivos": total_archivos,
        "total_nuevos": total_nuevos,
        "total_duplicados": total_duplicados,
        "total_movidos": total_movidos,
        "errores": errores,
        "df": df_registros,
        "historico_path": obtener_ruta_historico_outlook()
    }


def mostrar_resumen_control_hash(resultado):
    st.markdown("### 🛡️ Control HASH adjuntos Outlook")

    if resultado is None:
        return

    st.info(f"Histórico: {resultado.get('historico_path', '')}")

    if resultado["total_archivos"] == 0:
        st.success("✅ 001_Adjuntos está vacía después de la descarga. No hay archivos para validar.")
        return

    if resultado["total_duplicados"] > 0:
        st.warning(
            f"⚠️ Duplicados detectados: {resultado['total_duplicados']} | "
            f"Movidos a 007_Duplicados: {resultado['total_movidos']}"
        )
    else:
        st.success("✅ No se detectaron duplicados por hash.")

    st.write(f"Archivos revisados: {resultado['total_archivos']}")
    st.write(f"Archivos nuevos: {resultado['total_nuevos']}")
    st.write(f"Duplicados: {resultado['total_duplicados']}")

    if resultado["errores"]:
        st.error("❌ Hubo errores en el control HASH. Se detiene el pipeline para evitar reprocesos.")
        for err in resultado["errores"]:
            st.write(err)

    df = resultado.get("df")

    if df is not None and not df.empty:
        df_dup = df[df["EsDuplicado"] == "Sí"]

        if not df_dup.empty:
            st.markdown("#### Duplicados detectados")
            st.dataframe(
                df_dup[
                    [
                        "FechaRegistro",
                        "NombreArchivoOriginal",
                        "EstadoArchivo",
                        "HashSHA256",
                        "FechaPrimerRegistro",
                        "ArchivoPrimerRegistro",
                        "RutaDestino"
                    ]
                ],
                use_container_width=True,
                height=260
            )


def filtrar_historico_outlook_df(df, modo_filtro, fecha_inicio_hist=None, fecha_fin_hist=None):
    if df is None or df.empty:
        return df

    if "FechaRegistro" not in df.columns:
        return df

    df = df.copy()
    df["_FechaRegistroDT"] = pd.to_datetime(df["FechaRegistro"], errors="coerce")

    fechas_validas = df["_FechaRegistroDT"].dropna()

    if fechas_validas.empty:
        return df.drop(columns=["_FechaRegistroDT"], errors="ignore")

    if modo_filtro == "Último día procesado":
        ultima_fecha = fechas_validas.max().date()
        df = df[df["_FechaRegistroDT"].dt.date == ultima_fecha]

    elif modo_filtro == "Rango de fechas":
        if fecha_inicio_hist is not None and fecha_fin_hist is not None:
            ini = pd.to_datetime(fecha_inicio_hist)
            fin = pd.to_datetime(fecha_fin_hist) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)
            df = df[
                (df["_FechaRegistroDT"] >= ini) &
                (df["_FechaRegistroDT"] <= fin)
            ]

    return df.drop(columns=["_FechaRegistroDT"], errors="ignore")



# ==========================================================
# REVISIÓN DE FACTURAS
# ==========================================================
def obtener_ultimas_carpetas(base_folder, limite=10):
    """
    Obtiene las últimas carpetas modificadas dentro de una ruta.
    """
    if not os.path.exists(base_folder):
        return []

    carpetas = [
        Path(base_folder) / x
        for x in os.listdir(base_folder)
        if os.path.isdir(os.path.join(base_folder, x))
    ]

    carpetas = sorted(
        carpetas,
        key=lambda x: x.stat().st_mtime,
        reverse=True
    )

    return carpetas[:limite]


def obtener_facturas_de_carpetas(carpetas):
    """
    Obtiene archivos de factura desde las carpetas seleccionadas.
    Por defecto toma PDF, imágenes y Excel por seguridad.
    """
    extensiones_validas = [
        ".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff",
        ".xlsx", ".xls"
    ]

    archivos = []

    for carpeta in carpetas:
        if not os.path.exists(carpeta):
            continue

        for item in os.listdir(carpeta):
            ruta = Path(carpeta) / item

            if ruta.is_file() and ruta.suffix.lower() in extensiones_validas:
                archivos.append(ruta)

    archivos = sorted(
        archivos,
        key=lambda x: x.stat().st_mtime,
        reverse=True
    )

    return archivos


def visualizar_archivo(file_path):
    """
    Visualiza PDFs e imágenes dentro de Streamlit.
    Para Excel u otros archivos muestra opción de descarga.
    """
    if file_path is None:
        return

    file_path = Path(file_path)

    if not file_path.exists():
        st.error(f"❌ El archivo no existe: {file_path}")
        return

    ext = file_path.suffix.lower()

    st.markdown(f"### Visor factura")
    st.caption(str(file_path))

    if ext == ".pdf":
        try:
            with open(file_path, "rb") as f:
                base64_pdf = base64.b64encode(f.read()).decode("utf-8")

            pdf_display = f"""
                <iframe
                    src="data:application/pdf;base64,{base64_pdf}"
                    width="100%"
                    height="750"
                    type="application/pdf">
                </iframe>
            """

            st.markdown(pdf_display, unsafe_allow_html=True)

        except Exception as e:
            st.error(f"❌ No se pudo visualizar el PDF: {e}")

    elif ext in [".png", ".jpg", ".jpeg", ".tif", ".tiff"]:
        try:
            st.image(str(file_path), use_container_width=True)
        except Exception as e:
            st.error(f"❌ No se pudo visualizar la imagen: {e}")

    elif ext in [".xlsx", ".xls"]:
        try:
            if ext == ".xlsx":
                df_excel = pd.read_excel(file_path, engine="openpyxl")
            else:
                df_excel = pd.read_excel(file_path, engine="xlrd")

            st.dataframe(df_excel, use_container_width=True, height=500)

        except Exception as e:
            st.warning(f"⚠️ No se pudo previsualizar Excel: {e}")

        with open(file_path, "rb") as f:
            st.download_button(
                label="⬇️ Descargar archivo",
                data=f.read(),
                file_name=file_path.name,
                mime="application/octet-stream",
                key=f"download_invoice_{file_path.name}"
            )

    else:
        st.info("Este tipo de archivo no tiene visor integrado. Puedes descargarlo.")
        with open(file_path, "rb") as f:
            st.download_button(
                label="⬇️ Descargar archivo",
                data=f.read(),
                file_name=file_path.name,
                mime="application/octet-stream",
                key=f"download_invoice_{file_path.name}"
            )


def obtener_ruta_aprobados():
    """
    Crea y devuelve la carpeta de aprobados del día.
    """
    fecha_aprobacion = datetime.now().strftime("%Y%m%d")
    approved_base = os.path.join(base_dir, "006_RevisadosAprobados")
    approved_day_folder = os.path.join(approved_base, fecha_aprobacion)

    os.makedirs(approved_day_folder, exist_ok=True)

    return approved_day_folder


def obtener_ruta_log_revision():
    """
    El log se guarda dentro de 006_RevisadosAprobados.
    Esto permite que luego salga en Reportes > FacturasAprobadas.
    """
    approved_base = os.path.join(base_dir, "006_RevisadosAprobados")
    os.makedirs(approved_base, exist_ok=True)

    return os.path.join(approved_base, "reporte_revision_facturas.xlsx")


def registrar_revision_factura(file_path, estado, motivo="", destino=""):
    """
    Registra la revisión en un Excel acumulado.
    Si el Excel ya existe, agrega una línea nueva.
    """
    log_path = obtener_ruta_log_revision()

    file_path = Path(file_path)

    nuevo_registro = pd.DataFrame([{
        "FechaRevision": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Archivo": file_path.name,
        "Estado": estado,
        "MotivoNoAprobacion": motivo,
        "RutaOriginal": str(file_path),
        "RutaDestino": destino
    }])

    try:
        if os.path.exists(log_path):
            df_log = pd.read_excel(log_path, engine="openpyxl")
            df_log = pd.concat([df_log, nuevo_registro], ignore_index=True)
        else:
            df_log = nuevo_registro

        df_log.to_excel(log_path, index=False, engine="openpyxl")
        return True, log_path

    except Exception as e:
        return False, str(e)


def aprobar_factura(file_path):
    """
    Copia la factura aprobada a 006_RevisadosAprobados/YYYYMMDD
    y registra estado aprobado.
    """
    if file_path is None:
        return False, "No hay archivo seleccionado."

    file_path = Path(file_path)

    if not file_path.exists():
        return False, f"No existe el archivo: {file_path}"

    try:
        approved_day_folder = obtener_ruta_aprobados()
        destino = os.path.join(approved_day_folder, file_path.name)

        # Si ya existe, agrega timestamp para evitar sobreescribir
        if os.path.exists(destino):
            stamp = datetime.now().strftime("%H%M%S")
            destino = os.path.join(
                approved_day_folder,
                f"{file_path.stem}_{stamp}{file_path.suffix}"
            )

        shutil.copy2(file_path, destino)

        ok_log, msg_log = registrar_revision_factura(
            file_path=file_path,
            estado="Aprobada",
            motivo="",
            destino=destino
        )

        if not ok_log:
            return False, f"Factura copiada, pero falló el log: {msg_log}"

        return True, f"✅ Factura aprobada y copiada a: {destino}"

    except Exception as e:
        return False, f"❌ Error aprobando factura: {e}"


def no_aprobar_factura(file_path, motivo):
    """
    Registra factura como no aprobada.
    No mueve el archivo.
    """
    if file_path is None:
        return False, "No hay archivo seleccionado."

    if not motivo or not motivo.strip():
        return False, "Debes indicar el motivo de no aprobación."

    file_path = Path(file_path)

    if not file_path.exists():
        return False, f"No existe el archivo: {file_path}"

    ok_log, msg_log = registrar_revision_factura(
        file_path=file_path,
        estado="No Aprobada",
        motivo=motivo.strip(),
        destino=""
    )

    if not ok_log:
        return False, f"❌ Error guardando log: {msg_log}"

    return True, f"✅ Factura marcada como No Aprobada. Motivo registrado."


# ==========================================================
# UI PRINCIPAL
# ==========================================================
if st.session_state.canvas_message:
    st.info(st.session_state.canvas_message)
    st.session_state.canvas_message = None

top_col1, top_col2, top_col3, top_col4, top_col5, top_col6 = st.columns([1, 1, 1.2, 1, 1.1, 1])

with top_col1:
    if st.button("✅ Files ", key="btn_validar", use_container_width=True):
        st.session_state.validation_results = validate_config()

with top_col2:
    if st.button("🔍 OutlookMails", key="btn_preview", use_container_width=True):
        with st.spinner("Calculando preview en Outlook…"):
            prev = preview_data(
                fecha_inicio=fecha_inicio,
                fecha_fin=fecha_fin,
                mailbox_name=mailbox_name,
                carpeta_nombre=carpeta_outlook,
                limite=int(limite_correos),
                contar_pdfs=contar_pdfs_exacto
            )

        if prev is None:
            st.session_state.preview_results = None
            st.error("❌ Error obteniendo datos de Outlook")
        else:
            st.session_state.preview_results = prev

with top_col3:
    ejecutar = st.button("🚀 Ejecutar pipeline", key="btn_run", use_container_width=True)

with top_col4:
    if st.button("📊 Reportes", key="btn_reportes", use_container_width=True):
        st.session_state.show_reports_panel = True

with top_col5:
    if st.button("🧾 RevisarFactura", key="btn_revisar_factura", use_container_width=True):
        st.session_state.show_review_panel = True

with top_col6:
    if st.button("🔄 Refresh Screen", key="btn_refresh_canvas", use_container_width=True):
        st.session_state.validation_results = None
        st.session_state.preview_results = None
        st.session_state.report_df = None
        st.session_state.selected_report_files = []
        st.session_state.show_reports_panel = False
        st.session_state.report_selection_signature = ""
        st.session_state.report_load_message = None

        st.session_state.show_review_panel = False
        st.session_state.selected_review_folders = []
        st.session_state.selected_invoice_file = None
        st.session_state.invoice_review_message = None
        st.session_state.invoice_reject_mode = False

        st.success("Canvas refrescado manualmente.")

# ==========================================================
# CANVAS VALIDACIÓN Y PREVIEW PERSISTENTE
# ==========================================================
if st.session_state.validation_results:
    st.subheader("✅ Validación")
    for r in st.session_state.validation_results:
        st.write(r)

if st.session_state.preview_results:
    prev = st.session_state.preview_results

    st.subheader("📊 Preview real")
    st.code(
        f"""
Correos encontrados rango: {prev['correos']}
Correos con adjuntos:     {prev['correos_adjuntos']}
Adjuntos estimados:       {prev['adjuntos']}
PDFs:                     {prev['pdfs']}
Correos revisados total:  {prev['scanned']}
""",
        language="bash"
    )


# ==========================================================
# PANEL LIMPIAR CARPETAS
# ==========================================================



# ==========================================================
# PANEL REVISAR FACTURA
# ==========================================================
if st.session_state.show_review_panel:
    st.markdown("---")
    st.subheader("🧾 RevisarFactura")

    review_base_folder = os.path.join(base_dir, "005_Renombres")
    carpetas_revision = obtener_ultimas_carpetas(review_base_folder, limite=10)

    if not carpetas_revision:
        st.warning(f"⚠️ No se encontraron carpetas en: {review_base_folder}")

    else:
        opciones_carpetas = {
            f"{carpeta.name} | {datetime.fromtimestamp(carpeta.stat().st_mtime).strftime('%Y-%m-%d %H:%M:%S')}": carpeta
            for carpeta in carpetas_revision
        }

        opciones_labels = list(opciones_carpetas.keys())

        default_carpetas = [
            x for x in st.session_state.selected_review_folders
            if x in opciones_labels
        ]

        # Por defecto selecciona la carpeta más reciente
        if not default_carpetas and opciones_labels:
            default_carpetas = [opciones_labels[0]]

        seleccion_carpetas = st.multiselect(
            "Selecciona carpeta(s) de facturas",
            options=opciones_labels,
            default=default_carpetas,
            key="multi_review_folders"
        )

        st.session_state.selected_review_folders = seleccion_carpetas

        selected_folders_paths = [opciones_carpetas[x] for x in seleccion_carpetas]

        archivos_facturas = obtener_facturas_de_carpetas(selected_folders_paths)

        if not archivos_facturas:
            st.warning("⚠️ No se encontraron facturas en las carpetas seleccionadas.")

        else:
            opciones_archivos = {
                f"{archivo.name} | {archivo.parent.name}": archivo
                for archivo in archivos_facturas
            }

            archivo_default = None

            if st.session_state.selected_invoice_file:
                for label, path in opciones_archivos.items():
                    if str(path) == str(st.session_state.selected_invoice_file):
                        archivo_default = label
                        break

            if archivo_default is None:
                archivo_default = list(opciones_archivos.keys())[0]

            selected_file_label = st.selectbox(
                "Selecciona factura para visualizar",
                options=list(opciones_archivos.keys()),
                index=list(opciones_archivos.keys()).index(archivo_default),
                key="select_invoice_file"
            )

            selected_file_path = opciones_archivos[selected_file_label]
            st.session_state.selected_invoice_file = str(selected_file_path)

            st.info(f"Facturas encontradas: {len(archivos_facturas)}")

            visualizar_archivo(selected_file_path)

            review_col1, review_col2, review_col3 = st.columns([1, 1, 1])

            with review_col1:
                if st.button("✅ Aprobada", key="btn_invoice_approved", use_container_width=True):
                    ok, msg = aprobar_factura(selected_file_path)

                    st.session_state.invoice_review_message = msg
                    st.session_state.invoice_reject_mode = False

                    if ok:
                        st.success(msg)
                    else:
                        st.error(msg)

            with review_col2:
                if st.button("❌ No Aprobada", key="btn_invoice_not_approved", use_container_width=True):
                    st.session_state.invoice_reject_mode = True
                    st.session_state.invoice_review_message = None

            with review_col3:
                if st.button("🚪 Cerrar revisión", key="btn_close_invoice_review", use_container_width=True):
                    st.session_state.show_review_panel = False
                    st.session_state.selected_review_folders = []
                    st.session_state.selected_invoice_file = None
                    st.session_state.invoice_review_message = None
                    st.session_state.invoice_reject_mode = False
                    st.rerun()

            if st.session_state.invoice_reject_mode:
                motivo_no_aprobacion = st.text_area(
                    "Motivo de no aprobación",
                    key="txt_motivo_no_aprobacion",
                    placeholder="Indica el motivo por el que la factura no fue aprobada..."
                )

                if st.button("💾 Guardar No Aprobada", key="btn_save_not_approved", use_container_width=True):
                    ok, msg = no_aprobar_factura(
                        selected_file_path,
                        motivo_no_aprobacion
                    )

                    st.session_state.invoice_review_message = msg

                    if ok:
                        st.session_state.invoice_reject_mode = False
                        st.success(msg)
                    else:
                        st.warning(msg)

            if st.session_state.invoice_review_message:
                if st.session_state.invoice_review_message.startswith("✅"):
                    st.success(st.session_state.invoice_review_message)
                elif st.session_state.invoice_review_message.startswith("❌"):
                    st.error(st.session_state.invoice_review_message)
                else:
                    st.info(st.session_state.invoice_review_message)



# ==========================================================
# PANEL REPORTES
# ==========================================================
if st.session_state.show_reports_panel or st.session_state.report_df is not None:
    st.markdown("---")
    st.subheader("📊 Reportes")

    tipo_reporte = st.selectbox(
        "Tipo de reporte",
        ["TextosNormalizados", "FacturasAprobadas", "HistoricoDeArchivosOutlook"],
        key="tipo_reporte"
    )

    # Si cambia el tipo de reporte, limpiamos la tabla anterior para evitar mostrar datos viejos
    if st.session_state.get("last_tipo_reporte") != tipo_reporte:
        st.session_state.report_df = None
        st.session_state.selected_report_files = []
        st.session_state.report_selection_signature = ""
        st.session_state.report_load_message = None
        st.session_state.last_tipo_reporte = tipo_reporte

    # ------------------------------------------------------
    # Resolver carpeta/archivo según tipo de reporte
    # ------------------------------------------------------
    modo_filtro_historico = None
    fecha_inicio_hist = None
    fecha_fin_hist = None

    if tipo_reporte == "TextosNormalizados":
        report_folder = os.path.join(base_dir, "004_Textos_normalizados")
        archivos_reportes = obtener_ultimos_excels(report_folder, limite=10)

    elif tipo_reporte == "FacturasAprobadas":
        report_folder = os.path.join(base_dir, "006_RevisadosAprobados")
        archivos_reportes = obtener_ultimos_excels(report_folder, limite=10)

    else:
        historico_path = obtener_ruta_historico_outlook()
        report_folder = os.path.dirname(historico_path)

        if os.path.exists(historico_path):
            archivos_reportes = [Path(historico_path)]
        else:
            archivos_reportes = []

        modo_filtro_historico = st.radio(
            "Filtro histórico",
            ["Último día procesado", "Rango de fechas", "Todo"],
            horizontal=True,
            key="modo_filtro_historico"
        )

        if modo_filtro_historico == "Rango de fechas":
            col_hist_1, col_hist_2 = st.columns(2)

            with col_hist_1:
                fecha_inicio_hist = st.date_input(
                    "Fecha inicio histórico",
                    datetime.today(),
                    key="fecha_inicio_historico"
                )

            with col_hist_2:
                fecha_fin_hist = st.date_input(
                    "Fecha fin histórico",
                    datetime.today(),
                    key="fecha_fin_historico"
                )

    # ------------------------------------------------------
    # Sin archivos disponibles
    # ------------------------------------------------------
    if not archivos_reportes:
        st.warning(f"⚠️ No se encontraron archivos Excel en: {report_folder}")

        rep_col1, rep_col2 = st.columns([1, 1])

        with rep_col1:
            st.button(
                "📥 Actualizar informe",
                key="btn_cargar_informe_sin_archivos",
                disabled=True,
                use_container_width=True
            )

        with rep_col2:
            if st.button("❌ Cerrar reportes", key="btn_cerrar_reportes_sin_archivos", use_container_width=True):
                st.session_state.show_reports_panel = False
                st.session_state.report_df = None
                st.session_state.selected_report_files = []
                st.session_state.report_selection_signature = ""
                st.session_state.report_load_message = None
                st.rerun()

    # ------------------------------------------------------
    # Con archivos disponibles
    # ------------------------------------------------------
    else:
        opciones = {
            f"{archivo.name} | {datetime.fromtimestamp(archivo.stat().st_mtime).strftime('%Y-%m-%d %H:%M:%S')}": archivo
            for archivo in archivos_reportes
        }

        opciones_labels = list(opciones.keys())

        # Evita error si algún archivo seleccionado antes ya no está en la carpeta actual
        default_validos = [
            x for x in st.session_state.selected_report_files
            if x in opciones_labels
        ]

        # Si solo hay un archivo, lo preseleccionamos
        if not default_validos and len(opciones_labels) == 1:
            default_validos = [opciones_labels[0]]

        seleccion = st.multiselect(
            "Selecciona uno o varios archivos para unir",
            options=opciones_labels,
            default=default_validos,
            key="multi_report_files"
        )

        st.session_state.selected_report_files = seleccion

        # --------------------------------------------------
        # Firma de selección, incluye tipo de reporte y filtros
        # --------------------------------------------------
        if tipo_reporte == "HistoricoDeArchivosOutlook":
            filtro_signature = st.session_state.get(
                "modo_filtro_historico",
                "Último día procesado"
            )

            if filtro_signature == "Rango de fechas":
                filtro_signature += (
                    f"|{st.session_state.get('fecha_inicio_historico', '')}"
                    f"|{st.session_state.get('fecha_fin_historico', '')}"
                )
        else:
            filtro_signature = ""

        selection_signature = f"{tipo_reporte}|{filtro_signature}|" + "|".join(seleccion)

        # --------------------------------------------------
        # Carga automática cuando cambia selección o filtro
        # --------------------------------------------------
        if seleccion and selection_signature != st.session_state.report_selection_signature:
            selected_paths = [opciones[x] for x in seleccion]

            with st.spinner("Leyendo y uniendo archivos Excel…"):
                df_report = leer_y_unir_excels(selected_paths)

            if tipo_reporte == "HistoricoDeArchivosOutlook" and df_report is not None:
                modo_hist = st.session_state.get(
                    "modo_filtro_historico",
                    "Último día procesado"
                )

                if modo_hist == "Rango de fechas":
                    df_report = filtrar_historico_outlook_df(
                        df_report,
                        modo_hist,
                        st.session_state.get("fecha_inicio_historico"),
                        st.session_state.get("fecha_fin_historico")
                    )
                else:
                    df_report = filtrar_historico_outlook_df(
                        df_report,
                        modo_hist
                    )

            if df_report is None or df_report.empty:
                st.session_state.report_df = None
                st.session_state.report_load_message = "⚠️ No se pudieron cargar datos."
            else:
                st.session_state.report_df = df_report
                st.session_state.report_load_message = (
                    f"✅ Informe cargado: {len(df_report)} registros, "
                    f"{len(df_report.columns)} columnas."
                )

            st.session_state.report_selection_signature = selection_signature

        rep_col1, rep_col2, rep_col3 = st.columns([1, 1, 1])

        # --------------------------------------------------
        # Botón actualizar informe
        # --------------------------------------------------
        with rep_col1:
            if st.button("📥 Actualizar informe", key="btn_cargar_informe", use_container_width=True):
                selected_paths = [opciones[x] for x in seleccion]

                if not selected_paths:
                    st.warning("⚠️ Selecciona al menos un archivo.")
                else:
                    with st.spinner("Leyendo y uniendo archivos Excel…"):
                        df_report = leer_y_unir_excels(selected_paths)

                    if tipo_reporte == "HistoricoDeArchivosOutlook" and df_report is not None:
                        modo_hist = st.session_state.get(
                            "modo_filtro_historico",
                            "Último día procesado"
                        )

                        if modo_hist == "Rango de fechas":
                            df_report = filtrar_historico_outlook_df(
                                df_report,
                                modo_hist,
                                st.session_state.get("fecha_inicio_historico"),
                                st.session_state.get("fecha_fin_historico")
                            )
                        else:
                            df_report = filtrar_historico_outlook_df(
                                df_report,
                                modo_hist
                            )

                    if df_report is None or df_report.empty:
                        st.session_state.report_df = None
                        st.session_state.report_load_message = "⚠️ No se pudieron cargar datos."
                        st.warning(st.session_state.report_load_message)
                    else:
                        st.session_state.report_df = df_report
                        st.session_state.report_selection_signature = selection_signature
                        st.session_state.report_load_message = (
                            f"✅ Informe actualizado: {len(df_report)} registros, "
                            f"{len(df_report.columns)} columnas."
                        )
                        st.success(st.session_state.report_load_message)

        # --------------------------------------------------
        # Botón exportar
        # --------------------------------------------------
        with rep_col2:
            if st.session_state.report_df is not None and not st.session_state.report_df.empty:
                excel_bytes = generar_excel_bytes(st.session_state.report_df)

                st.download_button(
                    label="💾 Exportar informe XLSX",
                    data=excel_bytes,
                    file_name=nombre_reporte_export(),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="btn_export_report",
                    use_container_width=True
                )
            else:
                st.button(
                    "💾 Exportar informe XLSX",
                    key="btn_export_report_disabled",
                    disabled=True,
                    use_container_width=True
                )

        # --------------------------------------------------
        # Botón cerrar
        # --------------------------------------------------
        with rep_col3:
            if st.button("❌ Cerrar reportes", key="btn_cerrar_reportes", use_container_width=True):
                st.session_state.show_reports_panel = False
                st.session_state.report_df = None
                st.session_state.selected_report_files = []
                st.session_state.report_selection_signature = ""
                st.session_state.report_load_message = None
                st.rerun()

        if st.session_state.report_load_message:
            if st.session_state.report_load_message.startswith("✅"):
                st.success(st.session_state.report_load_message)
            else:
                st.warning(st.session_state.report_load_message)

    # ------------------------------------------------------
    # Vista previa dataframe
    # ------------------------------------------------------
    if st.session_state.report_df is not None:
        df = st.session_state.report_df

        st.markdown("### Vista previa del informe")
        st.caption("La tabla permite scroll vertical y horizontal.")

        st.dataframe(
            df,
            use_container_width=True,
            height=420
        )

        st.info(
            f"Registros totales: {len(df)} | "
            f"Columnas: {len(df.columns)}"
        )


# ==========================================================
# EJECUCIÓN PIPELINE
# ==========================================================
if ejecutar:
    if not confirm_run:
        st.warning("⚠️ Marca primero en la barra lateral: 'Confirmo que quiero ejecutar el pipeline'")
    else:
        st.toast("🚀 Iniciando ejecución…", icon="🚀")
        start = time.time()

        ok = run_pipeline()

        duration = round(time.time() - start, 2)

        if ok:
            st.success("✅ PIPELINE COMPLETADO")
            st.code(f"Duración: {duration} seg", language="bash")

            if ejecutar_limpieza:
                st.markdown("## 🧹 Limpieza")
                st.error("⚠️ Esto borrará archivos permanentemente")

                confirm1 = st.checkbox("Confirmo borrado", key="chk_confirm_clean")
                confirm2 = st.text_input("Escribe BORRAR para confirmar", key="txt_confirm_clean")

                if confirm1 and confirm2 == "BORRAR":
                    run_clean()
                else:
                    st.warning("Limpieza no confirmada")
        else:
            st.error("❌ El pipeline falló en algún paso. Revisa los logs arriba.")