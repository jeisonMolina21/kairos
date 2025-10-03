import pandas as pd
import numpy as np
from datetime import datetime, timedelta
from typing import Tuple, List, Dict, Any, Optional
from collections import defaultdict

from config import VALIDATION_CONFIG
from utils import TimeConverter, DateProcessor, DataCleaner
from api_handler import api_manager

class EventClassifier:
    """Clasificador robusto de eventos"""
    
    ENTRADA_KEYWORDS = ['entrada', 'ent', 'ingreso', 'inicio', 'start', 'check-in']
    SALIDA_KEYWORDS = ['salida', 'sal', 'egreso', 'fin', 'end', 'check-out']
    
    @classmethod
    def clasificar_evento(cls, punto: Any) -> str:
        """Clasifica evento como Entrada, Salida u Otro"""
        if pd.isna(punto) or not punto:
            return "Otro"
        
        try:
            punto_str = str(punto).strip().upper()
            if not punto_str:
                return "Otro"
            
            # Detección robusta de entrada
            entrada_matches = any(keyword in punto_str for keyword in 
                                [k.upper() for k in cls.ENTRADA_KEYWORDS])
            salida_matches = any(keyword in punto_str for keyword in 
                               [k.upper() for k in cls.SALIDA_KEYWORDS])
            
            if entrada_matches and not salida_matches:
                return "Entrada"
            elif salida_matches:
                return "Salida"
            else:
                # Análisis heurístico adicional
                if 'ENT' in punto_str and 'SAL' not in punto_str:
                    return "Entrada"
                elif 'SAL' in punto_str:
                    return "Salida"
                
            return "Otro"
        except Exception:
            return "Otro"

class DataFilter:
    """Filtrado robusto de datos"""
    
    @staticmethod
    def eliminar_eventos_cercanos(df: pd.DataFrame, segundos: int = 5) -> pd.DataFrame:
        """Elimina eventos duplicados o muy cercanos en el tiempo"""
        if df.empty or "id" not in df.columns or "tiempo_dt" not in df.columns:
            return df
        
        try:
            df_sorted = df.sort_values(["id", "tiempo_dt"]).copy()
            indices_a_eliminar = []
            
            for uid, grupo in df_sorted.groupby("id", sort=False):
                tiempos = grupo["tiempo_dt"].tolist()
                idxs = grupo.index.tolist()
                
                for i in range(1, len(tiempos)):
                    delta = (tiempos[i] - tiempos[i - 1]).total_seconds()
                    if delta <= segundos:
                        indices_a_eliminar.append(idxs[i])
            
            return df_sorted.drop(indices_a_eliminar)
        except Exception as e:
            print(f"⚠️ Error eliminando eventos cercanos: {e}")
            return df

    @staticmethod
    def filtrar_por_ids(df: pd.DataFrame, valid_ids: Optional[List] = None) -> pd.DataFrame:
        """Filtra DataFrame por IDs válidos"""
        if not valid_ids:
            return df
        
        try:
            # Buscar columna de ID
            id_columns = ['id', 'cedula', 'documento', 'employee_id', 'user_id', 'identificacion']
            id_col = None
            
            for col in id_columns:
                if col.lower() in [c.lower() for c in df.columns]:
                    id_col = col
                    break
            
            if not id_col:
                print("⚠️ No se encontró columna de ID para filtrar")
                return df
            
            # Normalizar IDs
            df[id_col] = df[id_col].apply(DataCleaner.limpiar_id)
            valid_ids_str = [DataCleaner.limpiar_id(i) for i in valid_ids]
            
            # Filtrar y excluir ID específico
            df_filtrado = df[df[id_col].isin(valid_ids_str)].copy()
            df_filtrado = df_filtrado[df_filtrado[id_col] != '1111111112']
            
            print(f"✅ Filtrado por ID: {len(df_filtrado)}/{len(df)} registros")
            return df_filtrado
            
        except Exception as e:
            print(f"❌ Error filtrando por IDs: {e}")
            return df

class AttendanceCalculator:
    """Calculadora robusta de asistencia"""
    
    def __init__(self):
        self.time_converter = TimeConverter()
        self.date_processor = DateProcessor()
    
    def procesar_dataframe(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame, List[Dict]]:
        """Procesa DataFrame principal y calcula asistencia"""
        try:
            # Normalizar columnas
            df = self._normalizar_dataframe(df)
            
            # Validar datos esenciales
            if not self._validar_dataframe(df):
                raise ValueError("DataFrame no válido para procesamiento")
            
            # Procesar fechas y eventos
            df = self._procesar_fechas_eventos(df)
            
            # Eliminar eventos cercanos
            df = DataFilter.eliminar_eventos_cercanos(df)
            
            # Calcular resumen diario
            df_resumen, json_registros = self._calcular_resumen_diario(df)
            
            return df, df_resumen, json_registros
            
        except Exception as e:
            print(f"❌ Error procesando DataFrame: {e}")
            raise
    
    def _normalizar_dataframe(self, df: pd.DataFrame) -> pd.DataFrame:
        """Normaliza nombres de columnas y datos"""
        df = df.copy()
        
        # Normalizar nombres de columnas
        df.columns = [DataCleaner.normalizar_nombre_columna(col) for col in df.columns]
        
        # Mapear columnas esenciales
        column_mappings = self._identificar_columnas(df)
        
        # Renombrar columnas según mapeo
        for standard_name, detected_name in column_mappings.items():
            if detected_name and detected_name in df.columns:
                if standard_name != detected_name:
                    df = df.rename(columns={detected_name: standard_name})
        
        return df
    
    def _identificar_columnas(self, df: pd.DataFrame) -> Dict[str, str]:
        """Identifica automáticamente las columnas relevantes"""
        mappings = {}
        
        # Columnas de fecha/hora
        time_patterns = ['tiempo', 'fecha', 'hora', 'timestamp', 'fechahora']
        mappings['tiempo_dt'] = self._buscar_columna(df, time_patterns)
        
        # Columnas de evento
        event_patterns = ['punto_del_evento', 'evento', 'punto', 'tipo', 'event_type']
        mappings['punto_evento'] = self._buscar_columna(df, event_patterns)
        
        # Columnas de ID
        id_patterns = ['id', 'cedula', 'documento', 'employee_id', 'user_id']
        mappings['id'] = self._buscar_columna(df, id_patterns)
        
        # Columnas de nombre
        name_patterns = ['nombre', 'name', 'first_name']
        mappings['nombre'] = self._buscar_columna(df, name_patterns)
        
        # Columnas de apellido
        lastname_patterns = ['apellido', 'last_name', 'surname']
        mappings['apellido'] = self._buscar_columna(df, lastname_patterns)
        
        return mappings
    
    def _buscar_columna(self, df: pd.DataFrame, patterns: List[str]) -> Optional[str]:
        """Busca columna que coincida con patrones"""
        for pattern in patterns:
            for col in df.columns:
                if pattern.lower() in col.lower():
                    return col
        return None
    
    def _validar_dataframe(self, df: pd.DataFrame) -> bool:
        """Valida que el DataFrame tenga los datos necesarios"""
        if df.empty:
            raise ValueError("DataFrame vacío")
        
        if 'tiempo_dt' not in df.columns:
            raise ValueError("No se encontró columna de tiempo válida")
        
        if 'id' not in df.columns:
            raise ValueError("No se encontró columna de ID")
        
        return True
    
    def _procesar_fechas_eventos(self, df: pd.DataFrame) -> pd.DataFrame:
        """Procesa fechas y clasifica eventos"""
        # Convertir fechas
        df["tiempo_dt"] = df["tiempo_dt"].apply(self.date_processor.convertir_fecha)
        df = df.dropna(subset=["tiempo_dt"])
        
        if df.empty:
            raise ValueError("No hay registros con fecha/hora válida")
        
        # Clasificar eventos
        if 'punto_evento' in df.columns:
            df["eventotipo"] = df["punto_evento"].apply(EventClassifier.clasificar_evento)
        else:
            df["eventotipo"] = "Entrada"  # Valor por defecto
        
        # Crear columnas derivadas
        df["fecha"] = df["tiempo_dt"].dt.date
        df["semana_del_mes"] = df["tiempo_dt"].apply(self.date_processor.calcular_semana_mes)
        
        # Normalizar ID
        df['id'] = df['id'].apply(DataCleaner.limpiar_id)
        
        return df
    
    def _calcular_resumen_diario(self, df: pd.DataFrame) -> Tuple[pd.DataFrame, List[Dict]]:
        """Calcula resumen diario y prepara datos para API"""
        registros = []
        json_registros = []
        
        # Agrupar por ID, nombre, apellido y fecha
        group_cols = ["id", "nombre", "apellido", "fecha"]
        
        for (uid, nombre, apellido, fecha), grupo in df.groupby(group_cols, sort=False):
            grupo = grupo.sort_values("tiempo_dt")
            
            # Separar entradas y salidas
            entradas = grupo[grupo["eventotipo"] == "Entrada"]["tiempo_dt"]
            salidas = grupo[grupo["eventotipo"] == "Salida"]["tiempo_dt"]
            
            entrada_principal = entradas.iloc[0] if not entradas.empty else None
            salida_principal = salidas.iloc[-1] if not salidas.empty else None
            
            # Calcular horas trabajadas
            worked_sec, out_sec = self._calcular_horas_trabajadas(
                entrada_principal, salida_principal, fecha, grupo
            )
            
            # Validar y ajustar horas
            worked_sec = self._validar_horas_trabajadas(worked_sec)
            net_sec = worked_sec
            
            # Obtener datos de API
            assigned_arrival, assigned_exit = api_manager.obtener_horario_usuario(uid, fecha)
            permisos_dia = api_manager.obtener_permisos_usuario_fecha(uid, fecha)
            
            # Crear registro para Excel
            registro_excel = {
                "ID": uid,
                "Nombre": nombre or "",
                "Apellido": apellido or "",
                "Fecha": fecha,
                "Entrada": entrada_principal.strftime("%H:%M:%S") if entrada_principal else "",
                "Salida": salida_principal.strftime("%H:%M:%S") if salida_principal else "",
                "HorasTrabajadas": self.time_converter.segundos_a_hhmmss(worked_sec),
                "HorasDescanso": self.time_converter.segundos_a_hhmmss(out_sec),
                "HorasNetas": self.time_converter.segundos_a_hhmmss(net_sec)
            }
            registros.append(registro_excel)
            
            # Crear registro para API (solo si es válido)
            if (entrada_principal and salida_principal and 
                DataCleaner.validar_horas_trabajadas(worked_sec)):
                
                json_record = {
                    "user_id": int(uid) if uid.isdigit() else 0,
                    "attendance_date": str(fecha),
                    "arrival_time": entrada_principal.strftime("%H:%M:%S"),
                    "assigned_arrival_time": assigned_arrival,
                    "exit_time": salida_principal.strftime("%H:%M:%S"),
                    "assigned_exit_time": assigned_exit,
                    "total_worked_hours": self.time_converter.segundos_a_hhmmss(worked_sec),
                    "out_of_institution_hours": self.time_converter.segundos_a_hhmmss(out_sec),
                    "permissions": permisos_dia
                }
                json_registros.append(json_record)
        
        # Crear DataFrame de resumen
        df_resumen = pd.DataFrame(registros)
        if not df_resumen.empty:
            df_resumen["Fecha"] = pd.to_datetime(df_resumen["Fecha"])
            df_resumen = df_resumen.sort_values(["Apellido", "ID", "Fecha"])
        
        print(f"📊 Resumen generado: {len(df_resumen)} registros, {len(json_registros)} para API")
        return df_resumen, json_registros
    
    def _calcular_horas_trabajadas(self, entrada, salida, fecha, grupo) -> Tuple[int, int]:
        """Calcula horas trabajadas y descansos de manera robusta"""
        total_segundos_bruto = 0
        out_sec = 0
        
        if entrada and salida:
            # Verificar mismo día
            if entrada.date() == salida.date() == fecha:
                if salida > entrada:
                    total_segundos_bruto = (salida - entrada).total_seconds()
            else:
                # Manejar casos entre días
                total_segundos_bruto = self._manejar_horas_entre_dias(entrada, salida, fecha)
        
        # Calcular descansos
        out_sec = self._calcular_descansos(grupo, fecha)
        
        # Ajustar horas trabajadas
        worked_sec = max(0, total_segundos_bruto - out_sec)
        return worked_sec, out_sec
    
    def _manejar_horas_entre_dias(self, entrada, salida, fecha) -> int:
        """Maneja cálculo de horas cuando entrada y salida están en días diferentes"""
        try:
            if entrada.date() == fecha:
                # Entrada en este día, calcular hasta medianoche
                medianoche = datetime.combine(fecha, datetime.max.time()).replace(
                    hour=23, minute=59, second=59
                )
                return (medianoche - entrada).total_seconds()
            elif salida.date() == fecha:
                # Salida en este día, calcular desde medianoche
                medianoche = datetime.combine(fecha, datetime.min.time())
                return (salida - medianoche).total_seconds()
            else:
                # Día completo de trabajo
                return 24 * 3600
        except Exception:
            return 0
    
    def _calcular_descansos(self, grupo, fecha) -> int:
        """Calcula tiempo de descansos entre eventos"""
        try:
            out_sec = 0
            eventos_filtrados = []
            
            # Filtrar eventos válidos del día
            for _, row in grupo.iterrows():
                if (row["eventotipo"] in ["Entrada", "Salida"] and 
                    row["tiempo_dt"].date() == fecha):
                    eventos_filtrados.append((row["tiempo_dt"], row["eventotipo"]))
            
            # Ordenar eventos
            eventos_filtrados.sort(key=lambda x: x[0])
            
            # Calcular descansos entre salida y entrada consecutivas
            for i in range(len(eventos_filtrados) - 1):
                tiempo_actual, tipo_actual = eventos_filtrados[i]
                tiempo_siguiente, tipo_siguiente = eventos_filtrados[i + 1]
                
                if tipo_actual == "Salida" and tipo_siguiente == "Entrada":
                    delta = (tiempo_siguiente - tiempo_actual).total_seconds()
                    if 300 <= delta <= 4 * 3600:  # 5 min a 4 horas
                        out_sec += delta
            
            return out_sec
        except Exception:
            return 0
    
    def _validar_horas_trabajadas(self, segundos: int) -> int:
        """Valida y ajusta horas trabajadas"""
        horas = segundos / 3600
        
        # Límite máximo de 12 horas
        if horas > VALIDATION_CONFIG.MAX_HOURS_VALID:
            print(f"🚨 Ajustando horas excesivas: {horas:.2f}h -> 8h")
            return 8 * 3600
        
        # Asegurar límite máximo
        return min(segundos, VALIDATION_CONFIG.MAX_HOURS_PER_DAY)

# Instancia global
attendance_calculator = AttendanceCalculator()