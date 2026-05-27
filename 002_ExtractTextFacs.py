# -*- coding: utf-8 -*-
"""
Created on Wed May 13 17:39:59 2026

@author: es-edgara
"""
import os
import re
import pandas as pd
from datetime import datetime
from PyPDF2 import PdfReader
import pytesseract
from pdf2image import convert_from_path

# --------------------------------------------------------
# CONFIGURACIÓN TESSERACT / POPPLER
# --------------------------------------------------------
os.environ["TESSDATA_PREFIX"] = r"C:\Program Files\Tesseract-OCR\tessdata"
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
POPPLER_PATH = r"C:\poppler\Library\bin"

# --------------------------------------------------------
# RUTAS
# --------------------------------------------------------
INPUT_FOLDER = r"C:\adjuntos_minutas\001_Adjuntos"
OUTPUT_FOLDER = r"C:\adjuntos_minutas\003_Facturas_procesadas"

os.makedirs(OUTPUT_FOLDER, exist_ok=True)

fecha_hoy = datetime.now().strftime("%d%m%Y")
output_file = os.path.join(OUTPUT_FOLDER, f"FacDataExtrac_{fecha_hoy}.xlsx")

# --------------------------------------------------------
# LIMPIEZA TEXTO
# --------------------------------------------------------
ILLEGAL_CHARACTERS_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')

def clean_text(text):
    if isinstance(text, str):
        return ILLEGAL_CHARACTERS_RE.sub("", text)
    return text

# --------------------------------------------------------
# VALIDAR PDF REAL
# --------------------------------------------------------
def es_pdf_real(path):
    try:
        with open(path, "rb") as f:
            return f.read(4) == b"%PDF"
    except:
        return False

# --------------------------------------------------------
# EXTRAER TEXTO NORMAL
# --------------------------------------------------------
def extraer_texto_pdf(pdf_path):
    texto = ""
    num_paginas = 0

    try:
        reader = PdfReader(pdf_path)
        num_paginas = len(reader.pages)

        for page in reader.pages:
            contenido = page.extract_text()
            if contenido:
                texto += contenido + "\n"

    except Exception as e:
        return f"[ERROR PDF] {e}", num_paginas

    return clean_text(texto.strip()), num_paginas

# --------------------------------------------------------
# OCR
# --------------------------------------------------------
def extraer_texto_ocr(pdf_path):
    texto = ""

    try:
        images = convert_from_path(
            pdf_path,
            dpi=300,
            poppler_path=POPPLER_PATH,
            grayscale=True
        )

        for img in images:
            texto += pytesseract.image_to_string(img, lang="spa") + "\n"

    except Exception as e:
        return f"[ERROR OCR] {e}"

    return clean_text(texto.strip())

# --------------------------------------------------------
# PROCESAMIENTO
# --------------------------------------------------------
resultados = []

print(f"🔍 Procesando PDFs en: {INPUT_FOLDER}\n")

for root, dirs, files in os.walk(INPUT_FOLDER):
    for file in files:

        if not file.lower().endswith(".pdf"):
            continue

        pdf_path = os.path.join(root, file)
        print(f"📄 Procesando: {pdf_path}")

        fecha_proceso = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        if not es_pdf_real(pdf_path):
            resultados.append({
                "Fecha": fecha_proceso,
                "Nombre_Archivo": file,
                "Ruta_Archivo": pdf_path,
                "Numero_Paginas": 0,
                "Texto_Extraido": "[NO ES PDF REAL]"
            })
            continue

        texto, num_paginas = extraer_texto_pdf(pdf_path)

        if not texto or len(texto) < 50:
            texto = "[OCR]\n" + extraer_texto_ocr(pdf_path)

        resultados.append({
            "Fecha": fecha_proceso,
            "Nombre_Archivo": file,
            "Ruta_Archivo": pdf_path,
            "Numero_Paginas": num_paginas,
            "Texto_Extraido": texto
        })

# --------------------------------------------------------
# GUARDAR EXCEL
# --------------------------------------------------------
df_resultado = pd.DataFrame(resultados)

for col in df_resultado.columns:
    df_resultado[col] = df_resultado[col].apply(clean_text)

df_resultado.to_excel(output_file, index=False)

print(f"\n✅ Archivo generado correctamente:")
print(output_file)