import pandas as pd
from datetime import timedelta, datetime

def hhmmss_a_segundos(hhmmss: str) -> int:
    """Convierte una cadena HH:MM:SS a segundos."""
    try:
        if pd.isna(hhmmss) or hhmmss == "":
            return 0
        parts = str(hhmmss).split(":")
        if len(parts) == 3:
            h, m, s = map(int, parts)
            return h * 3600 + m * 60 + s
        elif len(parts) == 2:
            h, m = map(int, parts)
            s = 0
            return h * 3600 + m * 60 + s
        return 0
    except:
        return 0

def segundos_a_hhmmss(segundos: int) -> str:
    """Convierte segundos a una cadena HH:MM:SS."""
    if segundos <= 0:
        return "00:00:00"
    try:
        h = int(segundos) // 3600
        m = (int(segundos) % 3600) // 60
        s = int(segundos) % 60
        return f"{h:02d}:{m:02d}:{s:02d}"
    except:
        return "00:00:00"

def convertir_fecha(fecha):
    """Convierte una entrada a un objeto datetime, manejando varios formatos."""
    if isinstance(fecha, datetime):
        return fecha
    try:
        for fmt in ('%Y-%m-%d %H:%M:%S', '%d/%m/%Y %H:%M:%S', '%Y-%m-%d %H:%M', '%d/%m/%Y %H:%M', '%Y-%m-%d', '%d/%m/%Y'):
            try:
                return datetime.strptime(str(fecha), fmt)
            except ValueError:
                pass
        return pd.to_datetime(fecha, errors="coerce")
    except Exception as e:
        print(f"Error al convertir fecha '{fecha}': {e}")
        return pd.NaT

def calcular_semana_mes(fecha):
    """Calcula la semana del mes para una fecha dada."""
    if pd.isna(fecha):
        return 0
    primer_dia = fecha.replace(day=1)
    dia_semana = primer_dia.weekday()  # Lunes=0 ... Domingo=6
    dias_hasta_sabado = (5 - dia_semana) % 7  # Sábado=5
    primer_sabado = primer_dia + timedelta(days=dias_hasta_sabado)
    if fecha <= primer_sabado:
        return 1
    else:
        dias_despues_sabado = (fecha - primer_sabado).days
        return 2 + (dias_despues_sabado // 7)