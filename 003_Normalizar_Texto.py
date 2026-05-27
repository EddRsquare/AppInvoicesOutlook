# -*- coding: utf-8 -*-
"""
Created on Tue May 19 12:27:02 2026

@author: es-edgara
"""

#pip install llama-cpp-python==0.2.76 --prefer-binary

import os
import re
import glob
import unicodedata
import pandas as pd
from datetime import datetime
from difflib import SequenceMatcher

# =========================================================
# CONFIG
# =========================================================
INPUT_FOLDER = r"C:\adjuntos_minutas\003_Facturas_procesadas"
OUTPUT_FOLDER = r"C:\adjuntos_minutas\004_Textos_normalizados"
SUPPLIERS_FOLDER = r"F:\Strategy\es-oracle\TO_PRA\Suppliers"

UMBRAL_CIF = 0.80
UMBRAL_NOMBRE = 0.80

os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# =========================================================
# UTILIDADES TEXTO (lo que ya funcionaba)
# =========================================================
def limpiar_base(texto: str) -> str:
    if pd.isna(texto):
        return ""
    texto = str(texto).replace("\n", " ").replace("\r", " ")
    texto = re.sub(r"\s+", " ", texto)
    return texto.strip()

def normalizar_ascii_min(texto: str) -> str:
    texto = limpiar_base(texto).lower()
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("utf-8", "ignore")
    texto = re.sub(r"\s+", " ", texto).strip()
    return texto

def normalizar_texto(texto: str) -> str:
    if pd.isna(texto):
        return ""
    texto = limpiar_base(texto)
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("utf-8", "ignore")
    texto = re.sub(r"[^\w\s.,;:()\-/%€]", "", texto)
    texto = re.sub(r"\s+", " ", texto).strip()
    return texto

# =========================================================
# FECHAS (misma lógica robusta)
# =========================================================
MESES = {
    "ene": "01", "enero": "01",
    "feb": "02", "febrero": "02",
    "mar": "03", "marzo": "03",
    "abr": "04", "abril": "04",
    "may": "05", "mayo": "05",
    "jun": "06", "junio": "06",
    "jul": "07", "julio": "07",
    "ago": "08", "agosto": "08",
    "sep": "09", "sept": "09", "septiembre": "09",
    "oct": "10", "octubre": "10",
    "nov": "11", "noviembre": "11",
    "dic": "12", "diciembre": "12",
}

pat_iso = re.compile(r"\b(\d{4})-(\d{2})-(\d{2})\b")
pat_num = re.compile(r"\b(\d{1,2})\s*[\/\-.]\s*(\d{1,2})\s*[\/\-.]\s*(\d{2,4})\b")

pat_text = re.compile(
    r"(?P<pre>^|[\s,;:()\[\]\-]+)"
    r"(?P<day>\d{1,2})\s*(?:de\s+)?"
    r"(?P<month>[a-záéíóúñ\.]{3,12})\s*(?:de\s+)?"
    r"(?P<year>\d{4})(?=\D|$)",
    re.IGNORECASE
)

pat_firma = re.compile(
    r"(?:\ben\s+)?(?P<loc>[a-záéíóúñ\s\.]{2,40})\s*,\s*a\s+"
    r"(?P<day>\d{1,2})\s+de\s+"
    r"(?P<month>[a-záéíóúñ\.]{3,12})\s+de\s+"
    r"(?P<year>\d{4})(?=\D|$)",
    re.IGNORECASE
)

def _valid_date(d, m, y):
    try:
        d = int(d); m = int(m); y = int(y)
    except:
        return False
    return (1 <= d <= 31) and (1 <= m <= 12) and (1900 <= y <= 2099)

def _norm_month(mes):
    mes = mes.replace(".", "")
    mes = unicodedata.normalize("NFKD", mes).encode("ascii", "ignore").decode("utf-8").lower()
    return mes

def _normalize_yy(yy):
    yy = int(yy)
    return 2000 + yy if yy <= 49 else 1900 + yy

def extraer_fecha_o_proceso(texto, fecha_proceso):
    if pd.isna(texto) or not str(texto).strip():
        return fecha_proceso, "fecha_proceso"

    s = str(texto).lower()

    firmas = []
    for m in pat_firma.finditer(s):
        d = m.group("day"); mes = m.group("month"); y = m.group("year")
        mes_n = _norm_month(mes)
        if mes_n in MESES:
            mo = MESES[mes_n]
            if _valid_date(d, mo, y):
                firmas.append((m.start(), f"{y}-{mo}-{str(int(d)).zfill(2)}"))

    if firmas:
        firmas.sort(key=lambda x: x[0])
        return firmas[-1][1], "fecha_documento"

    candidates = []

    for m in pat_num.finditer(s):
        d, mo, y = m.groups()
        if len(y) == 2:
            y = str(_normalize_yy(y))
        if _valid_date(d, mo, y):
            candidates.append((m.start(), f"{y}-{mo.zfill(2)}-{d.zfill(2)}"))

    for m in pat_iso.finditer(s):
        y, mo, d = m.groups()
        if _valid_date(d, mo, y):
            candidates.append((m.start(), f"{y}-{mo}-{d}"))

    for m in pat_text.finditer(s):
        d = m.group("day"); mes = m.group("month"); y = m.group("year")
        mes_n = _norm_month(mes)
        if mes_n in MESES:
            mo = MESES[mes_n]
            if _valid_date(d, mo, y):
                candidates.append((m.start(), f"{y}-{mo}-{str(int(d)).zfill(2)}"))

    if candidates:
        candidates.sort(key=lambda x: x[0])
        return candidates[0][1], "fecha_documento"

    return fecha_proceso, "fecha_proceso"

# =========================================================
# TAX ID: NO corregimos valores; solo limpieza + claves equivalentes
# =========================================================
def limpiar_tax_id(valor: str) -> str:
    if pd.isna(valor):
        return ""
    t = str(valor).upper().strip()
    t = re.sub(r"(N\.?I\.?F\.?|C\.?I\.?F\.?|VAT|TAX|NIF|CIF)", "", t, flags=re.IGNORECASE)
    t = re.sub(r"^\s*ES\s*", "", t)
    t = re.sub(r"\bES\b", "", t)
    t = re.sub(r"[^A-Z0-9]", "", t)
    if t.startswith("ES") and len(t) > 2:
        t = t[2:]
    return t.strip()

def es_tax_plausible(t: str) -> bool:
    if not t:
        return False
    digits = sum(ch.isdigit() for ch in t)
    letters = sum(ch.isalpha() for ch in t)
    if digits < 6:
        return False
    if not (8 <= len(t) <= 15):
        return False
    if letters == 0:
        return False
    return True

def variantes_tax(clean: str):
    outs = set()
    if not clean:
        return []
    outs.add(clean)
    if len(clean) > 9:
        outs.add(clean[:9])
        outs.add(clean[-9:])
        tmp = clean
        while len(tmp) > 9 and tmp[-1].isalpha():
            tmp = tmp[:-1]
            outs.add(tmp)
            if len(tmp) == 9:
                break
    return list(outs)

def tax_match_keys(clean: str):
    keys = set()
    if not clean:
        return keys
    keys.add(clean)

    # solo para comparar: si es números + letra, añade variante sin ceros a la izquierda
    m = re.fullmatch(r"(\d+)([A-Z])", clean)
    if m:
        num, letra = m.group(1), m.group(2)
        num2 = num.lstrip("0")
        if num2:
            keys.add(num2 + letra)
    return keys

# 🔥 PATRONES TAX (FIX AQUÍ: permitir guion entre letra y dígito en CIF)
PAT_TAX = [
    re.compile(r"\b(?:N\.?I\.?F\.?|C\.?I\.?F\.?|NIF|CIF|VAT)\s*[:\-]?\s*([A-Z0-9\.\-\s/]{7,30})", re.I),
    re.compile(r"\bES\s*([A-Z0-9][A-Z0-9\.\-]{7,20})\b", re.I),

    # DNI/NIF con separadores: 9.153.280 -Q / 29069595X
    re.compile(r"\b(\d[\d\.\-\s]{6,14}[A-Z])\b", re.I),

    # ✅ CIF: letra + (guion/punto/espacios opcionales) + dígitos con separadores
    #    Esto captura B-65.785.586 correctamente.
    re.compile(r"\b([A-Z]\s*[\-\.]?\s*\d[\d\.\-\s]{6,14}[A-Z0-9]?)\b", re.I),
]

def extraer_tax_ids_desde_texto(texto_normalizado: str):
    if pd.isna(texto_normalizado):
        return []
    s = str(texto_normalizado)
    encontrados = set()

    for pat in PAT_TAX:
        for m in pat.finditer(s):
            raw = m.group(1)
            clean = limpiar_tax_id(raw)
            for v in variantes_tax(clean):
                if es_tax_plausible(v):
                    encontrados.add(v)

    for m in re.finditer(r"\bES?[A-Z0-9]{8,15}\b", s, flags=re.I):
        clean = limpiar_tax_id(m.group(0))
        for v in variantes_tax(clean):
            if es_tax_plausible(v):
                encontrados.add(v)

    return list(encontrados)

# =========================================================
# 1) LEER ÚLTIMO XLSX
# =========================================================
xlsx_files = glob.glob(os.path.join(INPUT_FOLDER, "*.xlsx"))
if not xlsx_files:
    raise FileNotFoundError(f"No hay XLSX en: {INPUT_FOLDER}")

latest_xlsx = max(xlsx_files, key=os.path.getmtime)
print(f"📄 XLSX seleccionado: {latest_xlsx}")

df = pd.read_excel(latest_xlsx, engine="openpyxl")

if "Texto_Extraido" not in df.columns:
    raise KeyError("No existe la columna 'Texto_Extraido' en el XLSX de entrada.")

df["Texto_Extraido"] = df["Texto_Extraido"].apply(limpiar_base)
df["texto_extraido_normalizado"] = df["Texto_Extraido"].apply(normalizar_texto)
df["_texto_lower"] = df["texto_extraido_normalizado"].apply(normalizar_ascii_min)

fecha_proceso = datetime.now().strftime("%Y-%m-%d")
df[["fecha_detectada", "status_fecha"]] = df["Texto_Extraido"].apply(
    lambda x: pd.Series(extraer_fecha_o_proceso(x, fecha_proceso))
)
df["fecha_detectada_yyyymmdd"] = pd.to_datetime(df["fecha_detectada"], errors="coerce").dt.strftime("%Y%m%d")

# =========================================================
# 2) LEER ÚLTIMO TXT PROVEEDORES
# =========================================================
txt_files = glob.glob(os.path.join(SUPPLIERS_FOLDER, "*.txt"))
if not txt_files:
    raise FileNotFoundError(f"No hay TXT en: {SUPPLIERS_FOLDER}")

latest_txt = max(txt_files, key=os.path.getmtime)
print(f"📂 TXT proveedores seleccionado: {latest_txt}")

df_prov = pd.read_csv(latest_txt, sep="|", dtype=str, encoding="latin1", engine="python")
df_prov.columns = df_prov.columns.astype(str).str.strip().str.replace("\ufeff", "", regex=False)

cols_esperadas = [
    "SUPPLIER_NAME", "SUPPLIER_NUMBER", "SITE", "TAX_REGISTRATION_NUMBER",
    "BUSINESS_UNIT", "BANK_ACCOUNT_NUMBER", "BANK_BRANCH_NAME", "IBAN", "REMITTANCE_EMAIL"
]
if "SUPPLIER_NAME" not in df_prov.columns or "TAX_REGISTRATION_NUMBER" not in df_prov.columns:
    df_prov = pd.read_csv(
        latest_txt, sep="|", dtype=str, encoding="latin1", engine="python",
        header=None, names=cols_esperadas
    )
    if str(df_prov.loc[0, "SUPPLIER_NAME"]).strip().upper() == "SUPPLIER_NAME":
        df_prov = df_prov.iloc[1:].reset_index(drop=True)

print("✅ Proveedores cargados:", df_prov.shape)

# =========================================================
# 3) PREPARAR ÍNDICES PROVEEDORES
# =========================================================
df_prov["TAX_LIMPIO"] = df_prov["TAX_REGISTRATION_NUMBER"].apply(limpiar_tax_id)

STOP_TOKENS = set([
    "sl","sll","slu","slp","scp","cb","sa","sau","sociedad","civil","asociados","asociats",
    "abogados","advocats","procurador","procuradores","tribunales","ilustre","colegio",
    "de","la","el","y","e","en","del","las","los","unipersonal","servicios","juridicos","juridico",
    "legal","project","group","pra","iberia","bufete","despacho"
])

def supplier_tokens(nombre):
    s = normalizar_ascii_min(nombre)
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    toks = [t for t in s.split() if len(t) >= 3 and t not in STOP_TOKENS]
    seen = set(); out = []
    for t in toks:
        if t not in seen:
            seen.add(t); out.append(t)
    return out

df_prov["TOKENS_NOMBRE"] = df_prov["SUPPLIER_NAME"].apply(supplier_tokens)

tax_index = {}
prefix_index = {}

for i, tax in df_prov["TAX_LIMPIO"].items():
    if not es_tax_plausible(tax):
        continue
    for k in tax_match_keys(tax):
        tax_index.setdefault(k, []).append(i)
        prefix_index.setdefault(k[:4], []).append(i)

def sim(a, b):
    return SequenceMatcher(None, a, b).ratio()

def score_nombre(tokens, texto_lower):
    if not tokens:
        return 0.0
    hits = sum(1 for t in tokens if t in texto_lower)
    return hits / len(tokens)

# =========================================================
# 4) MATCHING
# =========================================================
df["TAX_CANDIDATOS"] = df["texto_extraido_normalizado"].apply(extraer_tax_ids_desde_texto)

matched_dicts = []
score_cif_list = []
score_nom_list = []
status_list = []
tax_texto_usado_list = []

print("🔎 Matching proveedores (prioridad TAX -> validación nombre)...")

for _, row in df.iterrows():
    texto_lower = row["_texto_lower"]
    tax_candidates = row["TAX_CANDIDATOS"] or []
    tax_candidates = list(set(tax_candidates))

    tax_keys_texto = set()
    for t in tax_candidates:
        for v in variantes_tax(t):
            if es_tax_plausible(v):
                tax_keys_texto.update(tax_match_keys(v))

    cand_supplier_idxs = set()
    tax_usado = ""

    for tk in tax_keys_texto:
        if tk in tax_index:
            cand_supplier_idxs.update(tax_index[tk])
            tax_usado = tk

    if not cand_supplier_idxs:
        for tk in tax_keys_texto:
            pref = tk[:4]
            for si in prefix_index.get(pref, []):
                stax = df_prov.at[si, "TAX_LIMPIO"]
                if sim(stax, tk) >= UMBRAL_CIF:
                    cand_supplier_idxs.add(si)
                    tax_usado = tk

    if not cand_supplier_idxs:
        matched_dicts.append({})
        score_cif_list.append(0.0)
        score_nom_list.append(0.0)
        status_list.append("NO_MATCH")
        tax_texto_usado_list.append("")
        continue

    best_idx = None
    best_sc_cif = 0.0
    best_sc_nom = 0.0

    for si in cand_supplier_idxs:
        stax = df_prov.at[si, "TAX_LIMPIO"]
        sc_cif = max(sim(stax, tk) for tk in tax_keys_texto) if tax_keys_texto else 0.0
        if sc_cif < UMBRAL_CIF:
            continue

        tokens = df_prov.at[si, "TOKENS_NOMBRE"]
        sc_nom = score_nombre(tokens, texto_lower)
        if sc_nom < UMBRAL_NOMBRE:
            continue

        if (sc_cif > best_sc_cif) or (sc_cif == best_sc_cif and sc_nom > best_sc_nom):
            best_idx = si
            best_sc_cif = sc_cif
            best_sc_nom = sc_nom

    if best_idx is None:
        matched_dicts.append({})
        score_cif_list.append(0.0)
        score_nom_list.append(0.0)
        status_list.append("NO_MATCH")
        tax_texto_usado_list.append(tax_usado)
    else:
        matched_dicts.append(df_prov.loc[best_idx].to_dict())
        score_cif_list.append(best_sc_cif)
        score_nom_list.append(best_sc_nom)
        status_list.append("MATCH_OK")
        tax_texto_usado_list.append(tax_usado)
        
        
# =========================================================
# NUMERO FACTURA / MINUTA / REFERENCIA (NORMALIZADO _)
# =========================================================

# 🔥 FACTURA COMPLEJA tipo: FACTURA E 32 35-26
PAT_FACTURA_COMPLEJA = re.compile(
    r"\bfactura\s+([A-Z])\s*(\d{1,3})\s+(\d{1,4}\s*[\-/]\s*\d{2,4})",
    re.IGNORECASE
)

# 🔥 FACTURA / FAC / F
PAT_FACTURA_LABEL = re.compile(
    r"\b(factura|fac\.?|f[\-:\.])\s*(n[ºo°]?\.?\s*)?[:\-]?\s*"
    r"(?P<num>[A-Z]?\s*\d{1,6}[\-/]\d{1,6}|[A-Z]?\s*\d{1,6})",
    re.IGNORECASE
)

# 🔥 MINUTA (mucho ruido OCR)
PAT_MINUTA = re.compile(
    r"\b(minuta|no\s*minuta|nominuta)\s*[:\-]?\s*[^0-9A-Z]*"
    r"(?P<num>\d{1,6}[\-/]\d{1,6})",
    re.IGNORECASE
)

# 🔥 REFERENCIAS tipo SF
PAT_SF = re.compile(
    r"\bSF\s*[:\-]?\s*(\d{6,8})\b",
    re.IGNORECASE
)

# 🔥 fallback (inicio doc)
PAT_GENERIC = re.compile(
    r"\b([A-Z]?\s*\d{1,6}[\-/]\d{2,4})\b"
)


def normalizar_num(n):
    if not n:
        return ""

    n = str(n).upper()

    # quitar espacios
    n = re.sub(r"\s+", "", n)

    # normalizar separadores
    n = re.sub(r"[\/\-]", "_", n)

    # limpiar basura
    n = re.sub(r"[^\w_]", "", n)

    return n.strip()


def solo_numeros_validos(n):
    if not n:
        return False

    # ✅ evita cosas judiciales típicas
    if re.match(r"\d{3,5}_\d{4}$", n):
        return False

    return True


def extraer_num_factura(texto):
    if pd.isna(texto):
        return "RequiereRevisionManual"

    s = str(texto)

    # -----------------------------------------------------
    # 0. FACTURA COMPLEJA (E 32 35-26) ✅ NUEVO
    # -----------------------------------------------------
    m = PAT_FACTURA_COMPLEJA.search(s)
    if m:
        letra = m.group(1).upper()
        bloque = m.group(2)
        num = normalizar_num(m.group(3))
        return f"{letra}{bloque}{num}"

    # -----------------------------------------------------
    # 1. MINUTA
    # -----------------------------------------------------
    m = PAT_MINUTA.search(s)
    if m:
        num = normalizar_num(m.group("num"))
        return num if solo_numeros_validos(num) else "RequiereRevisionManual"

    # -----------------------------------------------------
    # 2. FACTURA NORMAL
    # -----------------------------------------------------
    m = PAT_FACTURA_LABEL.search(s)
    if m:
        num = normalizar_num(m.group("num"))
        return num if solo_numeros_validos(num) else "RequiereRevisionManual"

    # -----------------------------------------------------
    # 3. SF
    # -----------------------------------------------------
    m = PAT_SF.search(s)
    if m:
        return f"SF_{m.group(1)}"

    # -----------------------------------------------------
    # 4. FALLBACK
    # -----------------------------------------------------
    inicio = s[:200]
    m = PAT_GENERIC.search(inicio)
    if m:
        num = normalizar_num(m.group(1))
        return num if solo_numeros_validos(num) else "RequiereRevisionManual"

    # -----------------------------------------------------
    # 5. NADA
    # -----------------------------------------------------
    return "RequiereRevisionManual"


df["numero_factura"] = df["texto_extraido_normalizado"].apply(extraer_num_factura)



# =========================================================
# 5) OUTPUT FINAL
# =========================================================
df_match = pd.DataFrame(matched_dicts).reset_index(drop=True).add_prefix("PROV_")
df_out = df.drop(columns=["_texto_lower"]).reset_index(drop=True)
df_final = pd.concat([df_out, df_match], axis=1)

df_final["proveedor_encontrado"] = [s == "MATCH_OK" for s in status_list]
df_final["match_status"] = status_list
df_final["match_score_cif"] = score_cif_list
df_final["match_score_nombre"] = score_nom_list
df_final["tax_texto_usado"] = tax_texto_usado_list


# =========================================================
# ✅ CREAR RenameFile ANTES DEL EXPORT
# =========================================================

import unicodedata

def limpiar_nombre_archivo(nombre):
    if not nombre:
        return ""

    nombre = str(nombre)

    # ✅ separar extensión
    base, ext = os.path.splitext(nombre)

    # -------------------------------------------------
    # NORMALIZAR TEXTO
    # -------------------------------------------------

    # quitar acentos
    base = unicodedata.normalize("NFKD", base).encode("ascii", "ignore").decode("utf-8")

    # eliminar puntos (importante para S.L.P.)
    base = base.replace(".", "")

    # eliminar comas y símbolos
    base = re.sub(r"[^\w\s\-]", "", base)

    # espacios → _
    base = re.sub(r"\s+", "_", base)

    # limpiar múltiples _
    base = re.sub(r"_+", "_", base)

    # quitar _ al inicio o final
    base = base.strip("_")

    # -------------------------------------------------
    # EXTENSION limpia
    # -------------------------------------------------
    ext = ".pdf"

    return f"{base}{ext}"



def construir_rename(row):
    if row["match_status"] != "MATCH_OK":
        return ""

    try:
        tax = str(row.get("PROV_TAX_LIMPIO", "")).strip()
        nombre = str(row.get("PROV_SUPPLIER_NAME", "")).strip()
        num = str(row.get("numero_factura", "")).strip()
        fecha = str(row.get("fecha_detectada_yyyymmdd", "")).strip()

        base = f"ES{tax}_{nombre}_{num}_{fecha}.pdf"

        return limpiar_nombre_archivo(base)

    except:
        return ""


df_final["RenameFile"] = df_final.apply(construir_rename, axis=1)


# =========================================================
# RenameFile
# =========================================================

fecha_out = datetime.now().strftime("%Y%m%d_%H%M%S")
output_file = os.path.join(OUTPUT_FOLDER, f"textos_normalizados_con_proveedores_{fecha_out}.xlsx")
df_final.to_excel(output_file, index=False)

print("\n✅ OUTPUT FINAL GENERADO:")
print(output_file)


# =========================================================
# 6) RENOMBRADO DE ARCHIVOS (SOLO MATCH_OK)
# =========================================================

print("\n📦 Iniciando renombrado de archivos...")

import shutil

BASE_FOLDER_DESTINO = r"C:\adjuntos_minutas\005_Renombres"

# ✅ crear carpeta con fecha
fecha_renombre = datetime.now().strftime("%Y%m%d")
ruta_destino = os.path.join(BASE_FOLDER_DESTINO, fecha_renombre)
os.makedirs(ruta_destino, exist_ok=True)

print(f"📁 Carpeta destino: {ruta_destino}")


# ✅ limpiar nombre archivo
def limpiar_nombre_archivo(nombre):
    if not nombre:
        return ""

    nombre = str(nombre)

    # espacios → _
    nombre = re.sub(r"\s+", "_", nombre)

    # evitar dobles _
    nombre = re.sub(r"_+", "_", nombre)

    # quitar caracteres inválidos windows
    nombre = re.sub(r'[<>:"/\\|?*]', "", nombre)

    return nombre.strip()


# ✅ crear columna RenameFile si no existe o limpiarla
def construir_rename(row):
    if row["match_status"] != "MATCH_OK":
        return ""

    try:
        tax = str(row.get("PROV_TAX_LIMPIO", "")).strip()
        nombre = str(row.get("PROV_SUPPLIER_NAME", "")).strip()
        num = str(row.get("numero_factura", "")).strip()
        fecha = str(row.get("fecha_detectada_yyyymmdd", "")).strip()

        base = f"ES{tax}_{nombre}_{num}_{fecha}.pdf"

        return limpiar_nombre_archivo(base)

    except:
        return ""


df_final["RenameFile"] = df_final.apply(construir_rename, axis=1)


# ✅ proceso de copia + rename
log = []

for idx, row in df_final.iterrows():

    if row["match_status"] != "MATCH_OK":
        continue

    ruta_origen = str(row.get("Ruta_Archivo", "")).strip()
    nuevo_nombre = str(row.get("RenameFile", "")).strip()

    if not ruta_origen or not nuevo_nombre:
        log.append(f"SKIP vacío fila {idx}")
        continue

    if not os.path.exists(ruta_origen):
        log.append(f"NO EXISTE: {ruta_origen}")
        continue

    ruta_final = os.path.join(ruta_destino, nuevo_nombre)

    # ✅ evitar sobreescritura
    base, ext = os.path.splitext(ruta_final)
    contador = 1
    while os.path.exists(ruta_final):
        ruta_final = f"{base}_dup{contador}{ext}"
        contador += 1

    try:
        shutil.copy2(ruta_origen, ruta_final)
        log.append(f"OK: {ruta_final}")
    except Exception as e:
        log.append(f"ERROR: {ruta_origen} -> {e}")


# ✅ guardar log
log_file = os.path.join(ruta_destino, "log_renombrado.txt")

with open(log_file, "w", encoding="utf-8") as f:
    for linea in log:
        f.write(linea + "\n")


print("✅ Renombrado completado")
print(f"📝 Log generado: {log_file}")
print(f"📦 Archivos en: {ruta_destino}")



