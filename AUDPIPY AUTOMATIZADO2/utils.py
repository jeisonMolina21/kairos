import pandas as pd
import re
from datetime import datetime, timedelta
from typing import Union, Optional, Tuple
from config import VALIDATION_CONFIG

class TimeConverter:
    """Clase para conversiones de tiempo robustas"""
    
    @staticmethod
    def hhmmss_a_segundos(hhmmss: str) -> int:
        """Convierte HH:MM:SS a segundos de manera robusta"""
        if pd.isna(hhmmss) or not hhmmss or hhmmss == "00:00:00":
            return 0
        
        try:
            # Limpiar y estandarizar formato
            tiempo_str = str(hhmmss).strip()
            if not tiempo_str or tiempo_str == "NaT":
                return 0
            
            # Manejar diferentes formatos
            if ":" in tiempo_str:
                partes = tiempo_str.split(":")
                if len(partes) == 3:
                    h, m, s = map(int, partes)
                elif len(partes) == 2:
                    h, m = map(int, partes)
                    s = 0
                else:
                    return 0
                
                return h * 3600 + m * 60 + s
            else:
                # Intentar convertir directamente a segundos
                try:
                    return int(float(tiempo_str))
                except:
                    return 0
        except Exception:
            return 0

    @staticmethod
    def segundos_a_hhmmss(segundos: Union[int, float]) -> str:
        """Convierte segundos a formato HH:MM:SS"""
        try:
            segundos = int(segundos)
            if segundos <= 0:
                return "00:00:00"
            
            h = segundos // 3600
            m = (segundos % 3600) // 60
            s = segundos % 60
            return f"{h:02d}:{m:02d}:{s:02d}"
        except Exception:
            return "00:00:00"

    @staticmethod
    def tiempo_a_decimal(hhmmss: str) -> float:
        """Convierte HH:MM:SS a horas decimales"""
        segundos = TimeConverter.hhmmss_a_segundos(hhmmss)
        return round(segundos / 3600, 2)

class DateProcessor:
    """Procesador robusto de fechas"""
    
    FORMATOS_FECHA = [
        '%Y-%m-%d %H:%M:%S', '%d/%m/%Y %H:%M:%S', 
        '%Y-%m-%d %H:%M', '%d/%m/%Y %H:%M',
        '%Y-%m-%d', '%d/%m/%Y', '%m/%d/%Y',
        '%Y/%m/%d', '%d-%m-%Y', '%m-%d-%Y'
    ]
    
    @classmethod
    def convertir_fecha(cls, fecha: Union[str, datetime]) -> Optional[datetime]:
        """Convierte múltiples formatos de fecha a datetime"""
        if isinstance(fecha, datetime):
            return fecha
        if pd.isna(fecha) or not fecha:
            return None
        
        try:
            fecha_str = str(fecha).strip()
            if not fecha_str or fecha_str.lower() in ['nat', 'null', 'none']:
                return None
            
            # Intentar con formatos específicos
            for fmt in cls.FORMATOS_FECHA:
                try:
                    return datetime.strptime(fecha_str, fmt)
                except ValueError:
                    continue
            
            # Intentar con parser genérico
            return pd.to_datetime(fecha_str, errors='coerce')
        except Exception as e:
            print(f"⚠️ Error convirtiendo fecha '{fecha}': {e}")
            return None

    @staticmethod
    def calcular_semana_mes(fecha: datetime) -> int:
        """Calcula la semana del mes de manera robusta"""
        if pd.isna(fecha) or not fecha:
            return 0
        
        try:
            primer_dia = fecha.replace(day=1)
            dia_semana = primer_dia.weekday()  # Lunes=0 ... Domingo=6
            dias_hasta_sabado = (5 - dia_semana) % 7
            primer_sabado = primer_dia + timedelta(days=dias_hasta_sabado)
            
            if fecha <= primer_sabado:
                return 1
            else:
                dias_despues_sabado = (fecha - primer_sabado).days
                return 2 + (dias_despues_sabado // 7)
        except Exception:
            return 0

    @staticmethod
    def obtener_rango_semana(año: int, mes: int, semana: int) -> str:
        """Obtiene el rango de fechas para una semana específica"""
        try:
            primer_dia = datetime(año, mes, 1)
            dia_semana_primer_dia = primer_dia.weekday()
            dias_hasta_primer_sabado = (5 - dia_semana_primer_dia) % 7
            primer_sabado = primer_dia + timedelta(days=dias_hasta_primer_sabado)
            
            if semana == 1:
                inicio_semana = primer_dia
                fin_semana = primer_sabado
            else:
                inicio_semana = primer_sabado + timedelta(days=(semana-2)*7 + 1)
                fin_semana = primer_sabado + timedelta(days=(semana-1)*7)
            
            # Ajustar fin de mes
            if mes == 12:
                ultimo_dia_mes = datetime(año, 12, 31)
            else:
                ultimo_dia_mes = datetime(año, mes+1, 1) - timedelta(days=1)
            
            if fin_semana > ultimo_dia_mes:
                fin_semana = ultimo_dia_mes
            
            meses_abreviados = {
                1: "ene", 2: "feb", 3: "mar", 4: "abr", 5: "may", 6: "jun",
                7: "jul", 8: "ago", 9: "sep", 10: "oct", 11: "nov", 12: "dic"
            }
            
            mes_abreviado = meses_abreviados.get(mes, "")
            return f"{inicio_semana.strftime('%d/%m')} {mes_abreviado} - {fin_semana.strftime('%d/%m')} {mes_abreviado}"
        except Exception:
            return "Rango no disponible"

class DataCleaner:
    """Limpieza y normalización de datos"""
    
    @staticmethod
    def normalizar_nombre_columna(col_name: str) -> str:
        """Normaliza nombres de columnas"""
        if not col_name or pd.isna(col_name):
            return "unknown"
        
        nombre = str(col_name).strip().lower()
        reemplazos = {
            " ": "_", "-": "_", "+": "_", ".": "_", 
            "á": "a", "é": "e", "í": "i", "ó": "o", "ú": "u"
        }
        
        for viejo, nuevo in reemplazos.items():
            nombre = nombre.replace(viejo, nuevo)
        
        return nombre

    @staticmethod
    def limpiar_id(id_val: Union[str, int, float]) -> str:
        """Limpia y normaliza IDs"""
        if pd.isna(id_val) or not id_val:
            return ""
        
        try:
            id_str = str(id_val).strip()
            # Eliminar .0 final y espacios
            id_str = re.sub(r'\.0$', '', id_str)
            id_str = re.sub(r'\s+', '', id_str)
            return id_str
        except Exception:
            return ""

    @staticmethod
    def validar_horas_trabajadas(segundos: int) -> bool:
        """Valida que las horas trabajadas estén en rango válido"""
        horas = segundos / 3600
        return (VALIDATION_CONFIG.MIN_HOURS_VALID <= horas <= 
                VALIDATION_CONFIG.MAX_HOURS_VALID)