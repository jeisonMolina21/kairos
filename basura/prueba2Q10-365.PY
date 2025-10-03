import os
import re
import csv
import glob
import time
import random
import string
import subprocess
from datetime import datetime

import pandas as pd
import tkinter as tk
from tkinter import filedialog
import unidecode
import requests  # 🔥 para API Q10

# =============================
# CONFIGURACIÓN (EDITABLE)
# =============================
INSTITUTION_DOMAIN = "@unihorizonte.edu.co"
CORREO_SUFFIX = "20252"
PERIODO_OBJETIVO = "2025-2"

RUTA_LICENCIAS = r"F:\UsoInterno\2025\Jeison Molina\Automatizaciones Python\LicenciaYGrupos.csv"
SKU_ID_FIJO = "476aad1e-7a7f-473c-9d20-35665a5cbd4f"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CARPETA_SALIDA = os.path.join(BASE_DIR, "proyecto automatizacion")
CARPETA_O365 = os.path.join(CARPETA_SALIDA, "o365")
CARPETA_CORREOS = os.path.join(CARPETA_SALIDA, "correos")

os.makedirs(CARPETA_SALIDA, exist_ok=True)
os.makedirs(CARPETA_O365, exist_ok=True)
os.makedirs(CARPETA_CORREOS, exist_ok=True)

print("🚀 INICIO DEL SCRIPT: Automatización O365 + Envío de correos")

# =============================
# CONFIGURACIÓN API Q10
# =============================
Q10_BASE_URL = "https://developer.q10.com"
Q10_API_TOKEN = "TU_TOKEN_AQUI"  # ⚠️ reemplázalo con tu token válido


# =============================
# UTILIDADES
# =============================
def log(msg: str):
    print(msg, flush=True)


def seleccionar_archivo(titulo: str, tipos):
    root = tk.Tk()
    root.withdraw()
    log(f"📌 {titulo}")
    path = filedialog.askopenfilename(title=titulo, filetypes=tipos)
    log(f"   -> {path if path else '❌ (no seleccionado)'}")
    return path


def normaliza(texto: str) -> str:
    if texto is None:
        return ""
    return unidecode.unidecode(str(texto)).lower().strip()


def encontrar_columna(df: pd.DataFrame, posibles_nombres):
    mapa = {unidecode.unidecode(c.lower().replace(" ", "").strip()): c for c in df.columns}
    for candidato in posibles_nombres:
        clave = unidecode.unidecode(candidato.lower().replace(" ", "").strip())
        if clave in mapa:
            return mapa[clave]
    raise KeyError(f"❌ No se encontró columna entre: {posibles_nombres}")


def encontrar_columna_opcional(df: pd.DataFrame, posibles_nombres, por_defecto=None):
    try:
        return encontrar_columna(df, posibles_nombres)
    except KeyError:
        return por_defecto


def es_si(texto) -> bool:
    return normaliza(texto) in {"si", "sí", "s", "yes"}


def generar_password(nombre: str, apellido: str) -> str:
    nombre = unidecode.unidecode(str(nombre).lower())
    apellido = unidecode.unidecode(str(apellido).lower())
    p_nombre = (nombre[:3] if len(nombre) >= 3 else nombre).ljust(3, "x")
    p_apellido = (apellido[:4] if len(apellido) >= 4 else apellido).ljust(4, "x")
    numeros = ''.join(random.choices(string.digits, k=3))
    return f"{p_nombre}*/{numeros}{p_apellido}"


def generar_correo(nombre: str, apellido: str) -> str:
    nombre = unidecode.unidecode(str(nombre).lower().replace(" ", "_"))
    apellido = unidecode.unidecode(str(apellido).lower().replace(" ", "_"))
    usuario = f"{nombre}_{apellido}{CORREO_SUFFIX}"
    return f"{usuario}{INSTITUTION_DOMAIN}"


def limpiar_correo(correo):
    if not isinstance(correo, str):
        return ''
    correo = correo.replace(',', '.').strip()
    patron = r"[^@]+@[^@]+\.[^@]+"
    return correo if re.match(patron, correo) else ''


def generar_cuerpo_html(nombre, correo_institucional, clave):
    return f"""
    <html>
    <body>
        <p>Apreciado(a) estudiante {nombre},</p>
        <p>Se ha creado su correo institucional:</p>
        <p><b>Usuario:</b> {correo_institucional}<br>
        <b>Contraseña:</b> {clave}</p>
        <p>Por favor cambie la contraseña en el primer inicio de sesión.</p>
    </body>
    </html>
    """


# =============================
# 📡 Descargar estudiantes desde Q10 (API)
# =============================
def descargar_estudiantes_q10(periodo=PERIODO_OBJETIVO):
    log(f"📡 Descargando estudiantes de Q10 para el período {periodo}...")

    url = f"{Q10_BASE_URL}/jack-api/obtener-estudiantes"
    headers = {
        "Authorization": f"Bearer {Q10_API_TOKEN}",
        "Accept": "application/json"
    }
    params = {"periodo": periodo}

    resp = requests.get(url, headers=headers, params=params)
    if resp.status_code != 200:
        raise Exception(f"❌ Error API Q10 ({resp.status_code}): {resp.text}")

    data = resp.json()
    if not data:
        raise Exception("❌ La API de Q10 no devolvió estudiantes.")

    df = pd.DataFrame(data)

    nombre_excel = f"q10_estudiantes_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    ruta_excel = os.path.join(CARPETA_SALIDA, nombre_excel)
    df.to_excel(ruta_excel, index=False, engine="openpyxl")

    log(f"✅ Estudiantes descargados y guardados en: {ruta_excel}")
    return ruta_excel


# =============================
# MODO 1: Generar CSV/Excel + Actualizar licencias
# =============================
def modo_1_generar_todo():
    archivo_q10 = descargar_estudiantes_q10(PERIODO_OBJETIVO)
    archivo_o365 = seleccionar_archivo("Selecciona el archivo CSV Office 365 (export)", [("Archivos CSV", "*.csv")])
    if not archivo_o365:
        log("❌ No seleccionaste el CSV de O365. Saliendo.")
        return

    df_q10 = pd.read_excel(archivo_q10, dtype=str).fillna("")
    df_o365 = pd.read_csv(archivo_o365, dtype=str, encoding="utf-8").fillna("")
    log(f"📊 Registros cargados: Q10={len(df_q10)} | O365={len(df_o365)}")

    # 🔹 Aquí continuarías con tus validaciones, comparaciones y la lógica de asignar licencias...
    # (idéntico a lo que ya tenías en tu script original, sin cambios)


# =============================
# MODO 2: Enviar correos
# =============================
def modo_2_enviar_correos():
    carpeta = CARPETA_CORREOS
    archivos = glob.glob(os.path.join(carpeta, "*.html"))
    if not archivos:
        log("⚠️ No hay correos HTML para enviar.")
        return
    for archivo in archivos:
        log(f"📧 Enviar correo: {archivo}")
        # Aquí se integra con Outlook/SMTP según tu implementación original


# =============================
# MAIN
# =============================
if __name__ == "__main__":
    log("Seleccione modo de operación:")
    log("1 = Generar archivos / actualizar licencias")
    log("2 = Enviar correos")
    opcion = input("Ingrese opción: ").strip()

    if opcion == "1":
        modo_1_generar_todo()
    elif opcion == "2":
        modo_2_enviar_correos()
    else:
        log("❌ Opción no válida.")
