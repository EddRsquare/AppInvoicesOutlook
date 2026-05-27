# -*- coding: utf-8 -*-
"""
Created on Tue May 26 12:36:28 2026

@author: es-edgara
"""

import win32com.client
import os
import pandas as pd
from datetime import datetime
import json
import sys
import hashlib
import shutil
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


def env_bool(name, default=False):
    value = os.getenv(name)

    if value is None:
        return default

    return str(value).strip().lower() in ["1", "true", "yes", "y", "si", "sí"]


def env_int(name, default):
    value = os.getenv(name)

    try:
        return int(value)
    except Exception:
        return default


# =========================
# CONFIG
# =========================
BASE_DIR = os.getenv("APP_BASE_DIR", r"C:\adjuntos_minutas")

LOGS_DIR = os.path.join(BASE_DIR, "100_logs")
os.makedirs(LOGS_DIR, exist_ok=True)

LOG_TXT_FILE = os.path.join(
    LOGS_DIR,
    f"log_{datetime.now().strftime('%Y-%m-%d')}.txt"
)

ADJUNTOS_DIR = os.path.join(BASE_DIR, "001_Adjuntos")
CORREOS_DIR = os.path.join(BASE_DIR, "002_Correos")

PROCESADOS_DIR = os.path.join(BASE_DIR, "003_Facturas_procesadas")
os.makedirs(PROCESADOS_DIR, exist_ok=True)

CONTROL_DIR = os.path.join(BASE_DIR, "000_Control")
os.makedirs(CONTROL_DIR, exist_ok=True)

DUPLICADOS_BASE_DIR = os.path.join(BASE_DIR, "007_Duplicados")
os.makedirs(DUPLICADOS_BASE_DIR, exist_ok=True)

HISTORICO_OUTLOOK_FILE = os.path.join(
    CONTROL_DIR,
    "HistoricoDeArchivosOutlook.xlsx"
)

FECHA_EJECUCION = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
EXCEL_FILE = os.path.join(PROCESADOS_DIR, f"procesados_{FECHA_EJECUCION}.xlsx")

LOG_FILE = os.path.join(BASE_DIR, "bitacora.csv")
CHECKPOINT_FILE = os.path.join(BASE_DIR, "checkpoint.json")


MAILBOX_NAME = os.getenv("APP_MAILBOX_NAME", "Minutas Legal")
CARPETA = os.getenv("APP_CARPETA_OUTLOOK", "HECHO")

USAR_INBOX_POR_DEFECTO = env_bool("APP_USAR_INBOX_POR_DEFECTO", False)


FECHA_INICIO = os.getenv("APP_FECHA_INICIO", "20/05/2026")
FECHA_FIN = os.getenv("APP_FECHA_FIN", "20/05/2026")


SOLO_CON_ADJUNTOS = env_bool("APP_SOLO_CON_ADJUNTOS", True)
GUARDAR_CORREO = env_bool("APP_GUARDAR_CORREO", True)



LIMITE_CORREOS = env_int("APP_LIMITE_CORREOS", 1000)
LIMITE_ARCHIVOS = env_int("APP_LIMITE_ARCHIVOS", 1000)


FILTRO_ASUNTOS = [""]
FILTRO_REMITENTES = []

DEBUG = True
IGNORAR_CHECKPOINT = env_bool("APP_IGNORAR_CHECKPOINT", False)

os.makedirs(ADJUNTOS_DIR, exist_ok=True)
os.makedirs(CORREOS_DIR, exist_ok=True)


# =========================
# LOG
# =========================
def log(msg):
    if DEBUG:
        print(msg)
    try:
        with open(LOG_TXT_FILE, "a", encoding="utf-8") as f:
            f.write(msg + "\n")
    except Exception as e:
        print(f"Error escribiendo log: {e}")


# =========================
# FUNCIONES OUTLOOK
# =========================
def folder_info(f):
    try:
        name = f.Name
    except Exception:
        name = "<?>"
    try:
        path = f.FolderPath
    except Exception:
        path = "<sin FolderPath>"
    return f"{name} | {path}"


def listar_subcarpetas(parent, nivel=0, max_nivel=2):
    if nivel > max_nivel:
        return
    try:
        for f in parent.Folders:
            log("  " * nivel + "- " + folder_info(f))
            listar_subcarpetas(f, nivel + 1, max_nivel=max_nivel)
    except Exception as e:
        log(f"⚠️ No se pudo listar carpetas: {e}")


def buscar_carpeta_recursive(parent, nombre):
    try:
        for f in parent.Folders:
            if nombre.lower() in f.Name.lower():
                return f
            sub = buscar_carpeta_recursive(f, nombre)
            if sub:
                return sub
    except Exception:
        pass
    return None


def cumple_filtro_asunto(subject):
    if not FILTRO_ASUNTOS:
        return True
    return any(p.lower() in subject.lower() for p in FILTRO_ASUNTOS)


def cumple_filtro_remitente(rem):
    if not FILTRO_REMITENTES:
        return True
    return any(f.lower() in rem.lower() for f in FILTRO_REMITENTES)


def obtener_dominio(email):
    return email.split("@")[-1] if "@" in email else ""


def obtener_inbox_mailbox(outlook_ns, mailbox_folder, mailbox_name):
    try:
        st = mailbox_folder.Store
        ib = st.GetDefaultFolder(6)
        if ib is not None:
            return ib
    except Exception as e:
        log(f"⚠️ Store.GetDefaultFolder(6) falló: {e}")

    try:
        return mailbox_folder.Folders["Bandeja de entrada"]
    except Exception:
        pass

    try:
        return mailbox_folder.Folders["Inbox"]
    except Exception:
        pass

    try:
        recip = outlook_ns.CreateRecipient(mailbox_name)
        recip.Resolve()
        if recip.Resolved:
            ib = outlook_ns.GetSharedDefaultFolder(recip, 6)
            if ib is not None:
                return ib
    except Exception as e:
        log(f"⚠️ GetSharedDefaultFolder falló: {e}")

    return None


# =========================
# FUNCIONES HISTÓRICO / HASH
# =========================
def columnas_historico_outlook():
    return [
        "FechaRegistro",
        "FechaCorreo",
        "AsuntoCorreo",
        "Remitente",
        "Mailbox",
        "CarpetaOutlook",
        "EntryID",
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
    cols = columnas_historico_outlook()

    if not os.path.exists(HISTORICO_OUTLOOK_FILE):
        return pd.DataFrame(columns=cols)

    try:
        df = pd.read_excel(HISTORICO_OUTLOOK_FILE, engine="openpyxl")

        for col in cols:
            if col not in df.columns:
                df[col] = ""

        return df[cols]

    except Exception as e:
        log(f"⚠️ No se pudo leer histórico Outlook. Se creará uno nuevo. Detalle: {e}")
        return pd.DataFrame(columns=cols)


def guardar_historico_outlook_append(registros):
    if not registros:
        return True, HISTORICO_OUTLOOK_FILE

    cols = columnas_historico_outlook()

    try:
        df_hist = cargar_historico_outlook()
        df_new = pd.DataFrame(registros)

        for col in cols:
            if col not in df_new.columns:
                df_new[col] = ""

        df_final = pd.concat([df_hist, df_new[cols]], ignore_index=True)
        df_final.to_excel(HISTORICO_OUTLOOK_FILE, index=False, engine="openpyxl")

        return True, HISTORICO_OUTLOOK_FILE

    except Exception as e:
        return False, str(e)


def calcular_hash_sha256(file_path, chunk_size=1024 * 1024):
    sha256 = hashlib.sha256()

    with open(file_path, "rb") as f:
        while True:
            chunk = f.read(chunk_size)
            if not chunk:
                break
            sha256.update(chunk)

    return sha256.hexdigest()


def obtener_ruta_duplicados_dia():
    fecha_dia = datetime.now().strftime("%Y%m%d")
    dup_folder = os.path.join(DUPLICADOS_BASE_DIR, fecha_dia)
    os.makedirs(dup_folder, exist_ok=True)
    return dup_folder


def generar_ruta_unica(dest_folder, file_name):
    destino = os.path.join(dest_folder, file_name)

    if not os.path.exists(destino):
        return destino

    stem = Path(file_name).stem
    suffix = Path(file_name).suffix
    stamp = datetime.now().strftime("%H%M%S_%f")

    return os.path.join(dest_folder, f"{stem}_{stamp}{suffix}")


def construir_indices_historico(df_hist):
    """
    Devuelve:
    - set de hashes históricos
    - diccionario hash -> primer registro
    """
    hashes = set()
    primeros = {}

    if df_hist is None or df_hist.empty or "HashSHA256" not in df_hist.columns:
        return hashes, primeros

    df_valid = df_hist.copy()
    df_valid["HashSHA256"] = df_valid["HashSHA256"].astype(str).str.strip()
    df_valid = df_valid[df_valid["HashSHA256"] != ""]

    for _, row in df_valid.iterrows():
        h = str(row.get("HashSHA256", "")).strip()
        if not h:
            continue

        hashes.add(h)

        if h not in primeros:
            primeros[h] = {
                "FechaPrimerRegistro": str(row.get("FechaRegistro", "")),
                "ArchivoPrimerRegistro": str(
                    row.get("NombreArchivoGuardado", "")
                    or row.get("NombreArchivoOriginal", "")
                )
            }

    return hashes, primeros


def limpiar_nombre_archivo(nombre):
    """
    Limpia caracteres problemáticos para Windows.
    """
    invalidos = '<>:"/\\|?*'
    limpio = "".join("_" if c in invalidos else c for c in nombre)
    limpio = limpio.strip()

    if not limpio:
        limpio = f"adjunto_{datetime.now().strftime('%H%M%S_%f')}"

    return limpio[:180]


def registrar_adjunto_historico(
    registros_historico,
    fecha_correo,
    asunto,
    remitente,
    msg_id,
    nombre_original,
    nombre_guardado,
    hash_file,
    size_file,
    ruta_original,
    ruta_destino,
    estado_archivo,
    es_duplicado,
    fecha_primer_registro="",
    archivo_primer_registro="",
    hash_duplicado_de="",
    observacion=""
):
    registros_historico.append({
        "FechaRegistro": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "FechaCorreo": fecha_correo.strftime("%Y-%m-%d %H:%M:%S") if hasattr(fecha_correo, "strftime") else str(fecha_correo),
        "AsuntoCorreo": asunto,
        "Remitente": remitente,
        "Mailbox": MAILBOX_NAME,
        "CarpetaOutlook": CARPETA if CARPETA else "Inbox",
        "EntryID": msg_id,
        "NombreArchivoOriginal": nombre_original,
        "NombreArchivoGuardado": nombre_guardado,
        "HashSHA256": hash_file,
        "TamanoBytes": size_file,
        "RutaOriginal": ruta_original,
        "RutaDestino": ruta_destino,
        "EstadoArchivo": estado_archivo,
        "EsDuplicado": es_duplicado,
        "FechaPrimerRegistro": fecha_primer_registro,
        "ArchivoPrimerRegistro": archivo_primer_registro,
        "HashDuplicadoDe": hash_duplicado_de,
        "Observacion": observacion
    })


def procesar_adjunto_con_hash(
    att,
    asunto,
    remitente,
    fecha_msg,
    msg_id,
    historico_hashes,
    primeros_por_hash,
    hashes_tanda,
    registros_historico
):
    """
    Guarda temporalmente el adjunto en 001_Adjuntos, calcula hash y decide:
    - Nuevo: se queda en 001_Adjuntos.
    - Duplicado histórico o de tanda: se mueve a 007_Duplicados/YYYYMMDD.
    """
    nombre_original = str(att.FileName)
    nombre_limpio = limpiar_nombre_archivo(nombre_original)

    ruta_inicial = generar_ruta_unica(ADJUNTOS_DIR, nombre_limpio)

    try:
        att.SaveAsFile(ruta_inicial)
    except Exception as e:
        log(f"⚠️ No se pudo guardar adjunto {nombre_original}: {e}")
        registrar_adjunto_historico(
            registros_historico=registros_historico,
            fecha_correo=fecha_msg,
            asunto=asunto,
            remitente=remitente,
            msg_id=msg_id,
            nombre_original=nombre_original,
            nombre_guardado=nombre_limpio,
            hash_file="",
            size_file="",
            ruta_original="",
            ruta_destino="",
            estado_archivo="ErrorGuardandoAdjunto",
            es_duplicado="",
            observacion=f"No se pudo guardar adjunto: {e}"
        )
        return {
            "ok": False,
            "estado": "ERROR",
            "nombre": nombre_original,
            "extension": os.path.splitext(nombre_original)[1],
            "size": 0,
            "ruta": "",
            "hash": ""
        }

    try:
        hash_file = calcular_hash_sha256(ruta_inicial)
        size_file = os.path.getsize(ruta_inicial)
    except Exception as e:
        log(f"⚠️ No se pudo calcular hash de {nombre_original}: {e}")

        registrar_adjunto_historico(
            registros_historico=registros_historico,
            fecha_correo=fecha_msg,
            asunto=asunto,
            remitente=remitente,
            msg_id=msg_id,
            nombre_original=nombre_original,
            nombre_guardado=os.path.basename(ruta_inicial),
            hash_file="",
            size_file="",
            ruta_original=ruta_inicial,
            ruta_destino=ruta_inicial,
            estado_archivo="ErrorHash",
            es_duplicado="",
            observacion=f"No se pudo calcular hash: {e}"
        )

        return {
            "ok": False,
            "estado": "ERROR_HASH",
            "nombre": nombre_original,
            "extension": os.path.splitext(nombre_original)[1],
            "size": 0,
            "ruta": ruta_inicial,
            "hash": ""
        }

    estado_archivo = "Nuevo"
    es_duplicado = "No"
    fecha_primer_registro = ""
    archivo_primer_registro = ""
    hash_duplicado_de = ""
    observacion = "Adjunto nuevo guardado en 001_Adjuntos."
    ruta_destino = ruta_inicial

    # Duplicado histórico
    if hash_file in historico_hashes:
        estado_archivo = "Duplicado"
        es_duplicado = "Sí"
        hash_duplicado_de = hash_file
        observacion = "Duplicado histórico detectado por hash. Movido a 007_Duplicados."

        primer = primeros_por_hash.get(hash_file, {})
        fecha_primer_registro = primer.get("FechaPrimerRegistro", "")
        archivo_primer_registro = primer.get("ArchivoPrimerRegistro", "")

        dup_folder = obtener_ruta_duplicados_dia()
        ruta_destino = generar_ruta_unica(dup_folder, os.path.basename(ruta_inicial))

        try:
            shutil.move(ruta_inicial, ruta_destino)
            log(f"⚠️ Duplicado histórico movido: {nombre_original} -> {ruta_destino}")
        except Exception as e:
            estado_archivo = "ErrorMoviendoDuplicado"
            observacion = f"Duplicado histórico detectado, pero no se pudo mover: {e}"
            ruta_destino = ruta_inicial
            log(f"❌ Error moviendo duplicado histórico {nombre_original}: {e}")

    # Duplicado dentro de la misma ejecución
    elif hash_file in hashes_tanda:
        estado_archivo = "Duplicado"
        es_duplicado = "Sí"
        hash_duplicado_de = hash_file
        observacion = "Duplicado interno detectado en la misma ejecución. Movido a 007_Duplicados."

        primer = hashes_tanda.get(hash_file, {})
        fecha_primer_registro = primer.get("FechaPrimerRegistro", "")
        archivo_primer_registro = primer.get("ArchivoPrimerRegistro", "")

        dup_folder = obtener_ruta_duplicados_dia()
        ruta_destino = generar_ruta_unica(dup_folder, os.path.basename(ruta_inicial))

        try:
            shutil.move(ruta_inicial, ruta_destino)
            log(f"⚠️ Duplicado interno movido: {nombre_original} -> {ruta_destino}")
        except Exception as e:
            estado_archivo = "ErrorMoviendoDuplicado"
            observacion = f"Duplicado interno detectado, pero no se pudo mover: {e}"
            ruta_destino = ruta_inicial
            log(f"❌ Error moviendo duplicado interno {nombre_original}: {e}")

    # Nuevo
    else:
        hashes_tanda[hash_file] = {
            "FechaPrimerRegistro": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "ArchivoPrimerRegistro": os.path.basename(ruta_inicial)
        }

        # Lo agregamos también al set de históricos de esta ejecución
        historico_hashes.add(hash_file)
        primeros_por_hash[hash_file] = {
            "FechaPrimerRegistro": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "ArchivoPrimerRegistro": os.path.basename(ruta_inicial)
        }

        log(f"✅ Adjunto nuevo: {nombre_original} | hash={hash_file}")

    registrar_adjunto_historico(
        registros_historico=registros_historico,
        fecha_correo=fecha_msg,
        asunto=asunto,
        remitente=remitente,
        msg_id=msg_id,
        nombre_original=nombre_original,
        nombre_guardado=os.path.basename(ruta_inicial),
        hash_file=hash_file,
        size_file=size_file,
        ruta_original=ruta_inicial,
        ruta_destino=ruta_destino,
        estado_archivo=estado_archivo,
        es_duplicado=es_duplicado,
        fecha_primer_registro=fecha_primer_registro,
        archivo_primer_registro=archivo_primer_registro,
        hash_duplicado_de=hash_duplicado_de,
        observacion=observacion
    )

    return {
        "ok": True,
        "estado": estado_archivo,
        "nombre": nombre_original,
        "extension": os.path.splitext(nombre_original)[1],
        "size": size_file,
        "ruta": ruta_destino,
        "hash": hash_file
    }


# =========================
# FECHAS
# =========================
fecha_inicio = datetime.strptime(FECHA_INICIO, "%d/%m/%Y")
fecha_fin = datetime.strptime(FECHA_FIN, "%d/%m/%Y").replace(hour=23, minute=59, second=59)

# =========================
# CHECKPOINT
# =========================
procesados_ids = set()

if os.path.exists(CHECKPOINT_FILE) and not IGNORAR_CHECKPOINT:
    try:
        with open(CHECKPOINT_FILE, "r", encoding="utf-8") as f:
            procesados_ids = set(json.load(f))
    except Exception:
        log("⚠️ checkpoint corrupto o ilegible, se ignora")

# =========================
# HISTÓRICO HASH INIT
# =========================
historico_df = cargar_historico_outlook()
historico_hashes, primeros_por_hash = construir_indices_historico(historico_df)
hashes_tanda = {}
registros_historico = []

log(f"🧾 Histórico Outlook: {HISTORICO_OUTLOOK_FILE}")
log(f"🔐 Hashes históricos cargados: {len(historico_hashes)}")

# =========================
# OUTLOOK
# =========================
log("🔌 Conectando con Outlook...")
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

try:
    log("📦 Mailboxes detectados (nivel raíz):")
    for i in range(1, outlook.Folders.Count + 1):
        log(f" - {outlook.Folders.Item(i).Name}")
except Exception as e:
    log(f"⚠️ No se pudo listar mailboxes: {e}")

try:
    mailbox = outlook.Folders[MAILBOX_NAME]
    log(f"✅ Mailbox OK: {mailbox.Name}")
except Exception as e:
    log(f"❌ No se encontró mailbox exacto '{MAILBOX_NAME}': {e}")
    raise

inbox = obtener_inbox_mailbox(outlook, mailbox, MAILBOX_NAME)
if inbox is None:
    log("❌ No se pudo acceder al Inbox del buzón. Estructura parcial:")
    listar_subcarpetas(mailbox, max_nivel=2)
    raise Exception("❌ No se pudo acceder al Inbox del buzón")

log(f"✅ Inbox detectado: {folder_info(inbox)}")

log("📂 Subcarpetas dentro del Inbox nivel 1:")
try:
    for f in inbox.Folders:
        log(" - " + folder_info(f))
except Exception as e:
    log(f"⚠️ No se pudo listar subcarpetas del Inbox: {e}")

folder = inbox

if (not USAR_INBOX_POR_DEFECTO) and CARPETA:
    log(f"🔎 Buscando subcarpeta '{CARPETA}' dentro del Inbox...")
    encontrado = buscar_carpeta_recursive(inbox, CARPETA)

    if encontrado is None:
        log("❌ No se encontró la subcarpeta dentro del Inbox.")
        listar_subcarpetas(inbox, max_nivel=2)
        raise Exception(f"No existe la carpeta: {CARPETA}")
    else:
        folder = encontrado
        log(f"✅ Carpeta encontrada: {folder_info(folder)}")
else:
    log("✅ Usando Inbox como carpeta a procesar por defecto.")

# =========================
# ITEMS
# =========================
messages = folder.Items
messages.Sort("[ReceivedTime]", True)

try:
    log(f"📧 Total correos en carpeta seleccionada: {messages.Count}")
except Exception:
    log("📧 No se pudo leer Count, seguimos igual...")

# =========================
# VARIABLES
# =========================
data = []
bitacora = []

correos_procesados = 0
archivos_descargados = 0
archivos_nuevos = 0
archivos_duplicados = 0
archivos_error = 0

# =========================
# LOOP
# =========================
for message in messages:

    if correos_procesados >= LIMITE_CORREOS:
        log("⛔ LIMITE CORREOS → STOP")
        break

    try:
        asunto = message.Subject or ""
        remitente = str(message.SenderEmailAddress or "")
        fecha_msg = message.ReceivedTime.replace(tzinfo=None)
        msg_id = str(message.EntryID)

        log("\n" + "=" * 50)
        log(f"📨 {asunto}")
        log(f"📧 {remitente}")
        log(f"📅 {fecha_msg}")

        if fecha_msg < fecha_inicio:
            log("⛔ antiguo → STOP")
            break

        if fecha_msg > fecha_fin:
            estado = "FUERA_FECHA"
            continue

        estado = "NO_PROCESADO"
        nombres_adjuntos = []
        tipos_archivo = []
        tamaño_total = 0

        if msg_id in procesados_ids:
            estado = "CHECKPOINT"

        elif not cumple_filtro_asunto(asunto):
            estado = "FILTRO_ASUNTO"

        elif not cumple_filtro_remitente(remitente):
            estado = "FILTRO_REMITENTE"

        elif SOLO_CON_ADJUNTOS and message.Attachments.Count == 0:
            estado = "SIN_ADJUNTOS"

        else:
            estado = "PROCESADO"
            log("✅ PROCESANDO")

            if GUARDAR_CORREO:
                safe = "".join(c for c in asunto if c.isalnum() or c in " _-")[:50]
                path_mail = os.path.join(CORREOS_DIR, f"{safe}_{msg_id}.msg")
                if not os.path.exists(path_mail):
                    try:
                        message.SaveAs(path_mail)
                    except Exception as e:
                        log(f"⚠️ No se pudo guardar .msg: {e}")

            for att in message.Attachments:

                if archivos_descargados >= LIMITE_ARCHIVOS:
                    break

                resultado_att = procesar_adjunto_con_hash(
                    att=att,
                    asunto=asunto,
                    remitente=remitente,
                    fecha_msg=fecha_msg,
                    msg_id=msg_id,
                    historico_hashes=historico_hashes,
                    primeros_por_hash=primeros_por_hash,
                    hashes_tanda=hashes_tanda,
                    registros_historico=registros_historico
                )

                nombres_adjuntos.append(resultado_att.get("nombre", ""))
                tipos_archivo.append(resultado_att.get("extension", ""))

                try:
                    tamaño_total += int(resultado_att.get("size", 0) or 0)
                except Exception:
                    pass

                if resultado_att.get("estado") == "Nuevo":
                    archivos_nuevos += 1
                    archivos_descargados += 1

                elif resultado_att.get("estado") == "Duplicado":
                    archivos_duplicados += 1

                else:
                    archivos_error += 1

            correos_procesados += 1
            procesados_ids.add(msg_id)

        try:
            cuerpo = message.Body[:1000]
        except Exception:
            cuerpo = ""

        num_adjuntos = len(nombres_adjuntos)
        tamaño_mb = round(tamaño_total / (1024 * 1024), 2)

        metadatos = {
            "EntryID": msg_id,
            "Adjuntos_Outlook": message.Attachments.Count,
            "Procesado": estado == "PROCESADO"
        }

        fila = {
            "Fecha": fecha_msg.strftime("%d/%m/%Y %H:%M:%S"),
            "Remitente": remitente,
            "Dominio": obtener_dominio(remitente),
            "Asunto": asunto,
            "Adjuntos": ", ".join(nombres_adjuntos),
            "Num_Adjuntos": num_adjuntos,
            "Tipos_Archivo": ", ".join(set([x for x in tipos_archivo if x])),
            "Tamaño_Total_MB": tamaño_mb,
            "Estado": estado,
            "Texto": cuerpo,
            "Metadatos": json.dumps(metadatos, ensure_ascii=False)
        }

        bitacora.append(fila)

        if estado == "PROCESADO":
            data.append(fila)

    except Exception as e:
        log(f"❌ ERROR: {e}")

# =========================
# GUARDAR HISTÓRICO
# =========================
ok_hist, msg_hist = guardar_historico_outlook_append(registros_historico)

if ok_hist:
    log(f"✅ Histórico actualizado: {msg_hist}")
else:
    log(f"❌ Error actualizando histórico: {msg_hist}")

# =========================
# GUARDAR CHECKPOINT / BITÁCORA
# =========================
with open(CHECKPOINT_FILE, "w", encoding="utf-8") as f:
    json.dump(list(procesados_ids), f, ensure_ascii=False)

pd.DataFrame(bitacora).to_csv(LOG_FILE, index=False, encoding="utf-8-sig")
pd.DataFrame(data).to_excel(EXCEL_FILE, index=False, engine="openpyxl")

log("✅ FIN")
log(f"📧 Correos procesados: {correos_procesados}")
log(f"📁 Adjuntos nuevos para pipeline: {archivos_nuevos}")
log(f"⚠️ Adjuntos duplicados movidos: {archivos_duplicados}")
log(f"❌ Adjuntos con error: {archivos_error}")

# =========================
# CLEAN IMÁGENES
# =========================
extensiones = [".png", ".gif", ".tiff", ".jpg", ".jpeg"]

for archivo in os.listdir(ADJUNTOS_DIR):
    ruta_completa = os.path.join(ADJUNTOS_DIR, archivo)

    if os.path.isfile(ruta_completa) and any(archivo.lower().endswith(ext) for ext in extensiones):
        try:
            os.remove(ruta_completa)
            print(f"Eliminado: {archivo}")
        except Exception as e:
            print(f"Error al eliminar {archivo}: {e}")

print("Proceso clean completado.")