# -*- coding: utf-8 -*-
"""
Created on Wed May 20 14:39:17 2026

@author: es-edgara
"""

import os
from datetime import datetime

# Carpetas a limpiar
carpetas = [
    r"C:\adjuntos_minutas\001_Adjuntos",
    r"C:\adjuntos_minutas\002_Correos"
]

# Carpeta donde se guardará el log
log_dir = r"C:\adjuntos_minutas\100_logs"

# Crear carpeta de logs si no existe
os.makedirs(log_dir, exist_ok=True)

# Fecha en formato 20260520
fecha = datetime.now().strftime("%Y%m%d")

# Nombre del archivo de log
log_path = os.path.join(log_dir, f"logarchivosborrados_{fecha}.txt")

# Abrir log
with open(log_path, "w", encoding="utf-8") as log_file:

    for carpeta in carpetas:
        print(f"\nProcesando carpeta: {carpeta}")
        log_file.write(f"\nProcesando carpeta: {carpeta}\n")

        if not os.path.exists(carpeta):
            mensaje = "La carpeta no existe.\n"
            print(mensaje)
            log_file.write(mensaje)
            continue

        for archivo in os.listdir(carpeta):
            ruta_archivo = os.path.join(carpeta, archivo)

            try:
                if os.path.isfile(ruta_archivo):
                    os.remove(ruta_archivo)
                    mensaje = f"Archivo borrado: {ruta_archivo}"
                    print(mensaje)
                    log_file.write(mensaje + "\n")
                else:
                    mensaje = f"Omitido (no es archivo): {ruta_archivo}"
                    print(mensaje)
                    log_file.write(mensaje + "\n")

            except Exception as e:
                error_msg = f"Error al borrar {ruta_archivo}: {e}"
                print(error_msg)
                log_file.write(error_msg + "\n")

print(f"\nProceso completado. Log guardado en: {log_path}")