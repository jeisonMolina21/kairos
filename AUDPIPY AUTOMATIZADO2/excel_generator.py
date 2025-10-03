import pandas as pd
import openpyxl
import os
from datetime import datetime
from typing import Dict, List, Any, Optional
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from config import FILE_CONFIG, VALIDATION_CONFIG
from utils import TimeConverter, DateProcessor, DataCleaner
from api_handler import api_manager

class ModernStyles:
    """Estilos modernos para Excel"""
    
    # Paleta de colores
    AZUL_PRINCIPAL = "0054A6"
    AZUL_SECUNDARIO = "0078D4"
    VERDE_EXITO = "107C10"
    NARANJA_ALERTA = "D83B01"
    ROJO_CRITICO = "E81123"
    GRIS_CLARO = "F3F2F1"
    GRIS_MEDIO = "E1DFDD"
    BLANCO = "FFFFFF"
    NEGRO = "323130"
    
    # Colores para puntualidad
    VERDE_SUTIL = "C6E0B4"
    AMARILLO_SUTIL = "FFE699"
    ROJO_SUTIL = "F8CBAD"
    
    @staticmethod
    def fuente_titulo():
        return Font(bold=True, size=16, color=ModernStyles.BLANCO, name='Arial')
    
    @staticmethod
    def fuente_subtitulo():
        return Font(bold=True, size=12, color=ModernStyles.BLANCO, name='Arial')
    
    @staticmethod
    def fuente_encabezado():
        return Font(bold=True, size=11, color=ModernStyles.BLANCO, name='Arial')
    
    @staticmethod
    def fuente_normal():
        return Font(size=10, name='Arial')
    
    @staticmethod
    def alineacion_centro():
        return Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    @staticmethod
    def borde_sutil():
        return Border(
            left=Side(style='thin', color=ModernStyles.GRIS_MEDIO),
            right=Side(style='thin', color=ModernStyles.GRIS_MEDIO),
            top=Side(style='thin', color=ModernStyles.GRIS_MEDIO),
            bottom=Side(style='thin', color=ModernStyles.GRIS_MEDIO)
        )
    
    @staticmethod
    def fill_encabezado_principal():
        return PatternFill(start_color=ModernStyles.AZUL_PRINCIPAL, fill_type="solid")
    
    @staticmethod
    def fill_fila_par():
        return PatternFill(start_color=ModernStyles.GRIS_CLARO, fill_type="solid")

class ExcelGenerator:
    """Generador robusto de archivos Excel"""
    
    def __init__(self):
        self.styles = ModernStyles()
        self.time_converter = TimeConverter()
        self.date_processor = DateProcessor()
    
    def generar_excel_completo(self, df_raw: pd.DataFrame, df_resumen: pd.DataFrame, 
                             json_rows: List[Dict], input_path: str, 
                             valid_ids: List) -> Optional[str]:
        """Genera archivo Excel completo con todas las hojas"""
        try:
            # Preparar datos
            df_resumen_procesado = self._preparar_datos_resumen(df_resumen, valid_ids)
            
            # Crear workbook
            wb = openpyxl.Workbook()
            del wb[wb.sheetnames[0]]  # Eliminar hoja por defecto
            
            # Crear hojas en orden específico
            self._crear_hoja_semanas(wb, df_resumen_procesado)
            self._crear_hoja_horarios(wb, df_resumen_procesado)
            self._crear_hoja_resumen_diario(wb, df_resumen_procesado)
            self._crear_hoja_registros_brutos(wb, df_raw)
            
            # Aplicar formato consistente
            self._aplicar_formato_global(wb)
            
            # Guardar archivo
            return self._guardar_archivo(wb, input_path, json_rows)
            
        except Exception as e:
            print(f"❌ Error generando Excel: {e}")
            return None
    
    def _preparar_datos_resumen(self, df_resumen: pd.DataFrame, valid_ids: List) -> pd.DataFrame:
        """Prepara y enriquece datos del resumen"""
        df = df_resumen.copy()
        
        # Filtrar por IDs válidos
        df['ID'] = df['ID'].apply(DataCleaner.limpiar_id)
        valid_ids_str = [DataCleaner.limpiar_id(i) for i in valid_ids]
        df = df[df['ID'].isin(valid_ids_str)]
        
        # Convertir tipos
        df['ID'] = df['ID'].apply(lambda x: int(x) if x.isdigit() else 0)
        df['Nombre'] = df['Nombre'].astype(str)
        df['Apellido'] = df['Apellido'].astype(str)
        df['Fecha'] = pd.to_datetime(df['Fecha'])
        
        # Crear columnas derivadas
        df['año'] = df['Fecha'].dt.year
        df['mes'] = df['Fecha'].dt.month_name(locale='es_ES')
        df['mes_num'] = df['Fecha'].dt.month
        df['semana_mes'] = df['Fecha'].apply(self.date_processor.calcular_semana_mes)
        df['dia_semana'] = df['Fecha'].dt.day_name(locale='es_ES').str.lower()
        df['nombre_completo'] = df['Nombre'] + " " + df['Apellido']
        df['horas_netas_segundos'] = df['HorasNetas'].apply(self.time_converter.hhmmss_a_segundos)
        
        return df
    
    def _crear_hoja_semanas(self, wb, df_resumen):
        """Crea hoja de resumen semanal"""
        ws = wb.create_sheet("Resumen Semanal", 0)
        
        # Título principal
        titulo = "INFORME DE ASISTENCIA SEMANAL"
        if not df_resumen.empty:
            meses = sorted(df_resumen['mes'].unique())
            fecha_min = df_resumen['Fecha'].min().strftime('%d/%m/%Y')
            fecha_max = df_resumen['Fecha'].max().strftime('%d/%m/%Y')
            titulo += f" - Meses: {', '.join(meses)} - Período: {fecha_min} a {fecha_max}"
        
        ws.merge_cells('A1:Z1')
        celda_titulo = ws.cell(row=1, column=1, value=titulo)
        celda_titulo.font = self.styles.fuente_titulo()
        celda_titulo.fill = self.styles.fill_encabezado_principal()
        celda_titulo.alignment = self.styles.alineacion_centro()
        
        # ... (continuar con implementación completa)
        
    def _crear_hoja_horarios(self, wb, df_resumen):
        """Crea hoja de análisis de horarios y puntualidad"""
        ws = wb.create_sheet("Horarios", 1)
        
        # Obtener datos de puntualidad
        datos_puntualidad = self._analizar_puntualidad(df_resumen)
        
        if not datos_puntualidad:
            ws.cell(row=1, column=1, value="No hay datos de puntualidad disponibles")
            return
        
        # ... (implementar análisis de puntualidad completo)
    
    def _analizar_puntualidad(self, df_resumen) -> List[Dict]:
        """Analiza puntualidad comparando con horarios programados"""
        datos_puntualidad = []
        
        for _, registro in df_resumen.iterrows():
            user_id = str(registro['ID'])
            fecha = registro['Fecha']
            
            # Obtener horario programado
            hora_entrada_programada, hora_salida_programada = api_manager.obtener_horario_usuario(
                user_id, fecha
            )
            
            # Analizar puntualidad
            resultado = self._evaluar_puntualidad(
                registro['Entrada'], registro['Salida'],
                hora_entrada_programada, hora_salida_programada
            )
            
            datos_puntualidad.append({
                'user_id': user_id,
                'nombre': registro['Nombre'],
                'apellido': registro['Apellido'],
                'fecha': fecha,
                **resultado
            })
        
        return datos_puntualidad
    
    def _evaluar_puntualidad(self, entrada_real, salida_real, entrada_programada, salida_programada) -> Dict:
        """Evalúa puntualidad de entrada y salida"""
        resultado = {
            'hora_entrada_programada': entrada_programada,
            'hora_entrada_real': entrada_real,
            'diferencia_entrada_minutos': 0,
            'color_entrada': 'amarillo',
            'hora_salida_programada': salida_programada,
            'hora_salida_real': salida_real,
            'diferencia_salida_minutos': 0,
            'color_salida': 'amarillo'
        }
        
        # Evaluar entrada
        if entrada_real and entrada_programada:
            diff = self._calcular_diferencia_minutos(entrada_real, entrada_programada)
            resultado['diferencia_entrada_minutos'] = diff
            resultado['color_entrada'] = self._clasificar_puntualidad(diff, True)
        
        # Evaluar salida
        if salida_real and salida_programada:
            diff = self._calcular_diferencia_minutos(salida_real, salida_programada)
            resultado['diferencia_salida_minutos'] = diff
            resultado['color_salida'] = self._clasificar_puntualidad(diff, False)
        
        return resultado
    
    def _calcular_diferencia_minutos(self, hora1: str, hora2: str) -> float:
        """Calcula diferencia en minutos entre dos horas"""
        try:
            h1 = datetime.strptime(hora1, '%H:%M:%S')
            h2 = datetime.strptime(hora2, '%H:%M:%S')
            return (h1 - h2).total_seconds() / 60
        except:
            return 0
    
    def _clasificar_puntualidad(self, diferencia: float, es_entrada: bool) -> str:
        """Clasifica puntualidad según diferencia"""
        if es_entrada:
            if diferencia <= -5: return 'verde'    # Temprano
            if diferencia <= 5: return 'amarillo'  # A tiempo
            return 'rojo'                          # Tarde
        else:
            if diferencia >= 5: return 'verde'     # Se quedó más
            if diferencia >= -5: return 'amarillo' # A tiempo
            return 'rojo'                          # Se fue temprano
    
    def _crear_hoja_resumen_diario(self, wb, df_resumen):
        """Crea hoja de resumen diario"""
        ws = wb.create_sheet("Resumen Diario", 2)
        
        # Encabezados
        encabezados = ['ID', 'Nombre', 'Apellido', 'Fecha', 'Entrada', 'Salida', 
                      'Horas Trabajadas', 'Horas Descanso', 'Horas Netas']
        
        for col, encabezado in enumerate(encabezados, 1):
            celda = ws.cell(row=1, column=col, value=encabezado)
            celda.font = self.styles.fuente_encabezado()
            celda.fill = self.styles.fill_encabezado_principal()
            celda.alignment = self.styles.alineacion_centro()
        
        # Datos
        for row_idx, (_, registro) in enumerate(df_resumen.iterrows(), 2):
            for col_idx, campo in enumerate(encabezados, 1):
                valor = registro.get(campo, '')
                celda = ws.cell(row=row_idx, column=col_idx, value=valor)
                celda.alignment = self.styles.alineacion_centro()
                
                if row_idx % 2 == 0:
                    celda.fill = self.styles.fill_fila_par()
    
    def _crear_hoja_registros_brutos(self, wb, df_raw):
        """Crea hoja con registros brutos"""
        ws = wb.create_sheet("Registros Brutos", 3)
        
        # Encabezados
        for col, nombre_col in enumerate(df_raw.columns, 1):
            celda = ws.cell(row=1, column=col, value=nombre_col)
            celda.font = self.styles.fuente_encabezado()
            celda.fill = self.styles.fill_encabezado_principal()
            celda.alignment = self.styles.alineacion_centro()
        
        # Datos
        for row_idx, (_, fila) in enumerate(df_raw.iterrows(), 2):
            for col_idx, valor in enumerate(fila, 1):
                celda = ws.cell(row=row_idx, column=col_idx, value=valor)
                celda.alignment = self.styles.alineacion_centro()
                
                if row_idx % 2 == 0:
                    celda.fill = self.styles.fill_fila_par()
    
    def _aplicar_formato_global(self, wb):
        """Aplica formato consistente a todo el workbook"""
        for ws in wb.worksheets:
            # Ajustar anchos de columna
            for col in ws.columns:
                max_length = 0
                col_letter = get_column_letter(col[0].column)
                
                for cell in col:
                    try:
                        if cell.value:
                            max_length = max(max_length, len(str(cell.value)))
                    except:
                        pass
                
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[col_letter].width = adjusted_width
            
            # Aplicar bordes
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        cell.border = self.styles.borde_sutil()
    
    def _guardar_archivo(self, wb, input_path: str, json_rows: List[Dict]) -> str:
        """Guarda archivo y opcionalmente lo sube a API"""
        try:
            # Crear nombre de archivo
            base_name = os.path.splitext(os.path.basename(input_path))[0]
            fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S")
            excel_name = f"{FILE_CONFIG.EXCEL_OUTPUT_DIR}/Reporte_Asistencia_{fecha_actual}.xlsx"
            
            # Guardar
            wb.save(excel_name)
            print(f"✅ Excel guardado: {excel_name}")
            
            # Crear backup JSON
            self._crear_backup_json(json_rows)
            
            # Subir a API
            if api_manager.autenticar():
                if api_manager.subir_archivo_excel(excel_name):
                    print("✅ Archivo subido a API exitosamente")
                else:
                    print("⚠️ No se pudo subir archivo a API")
            
            return excel_name
            
        except Exception as e:
            print(f"❌ Error guardando archivo: {e}")
            return None
    
    def _crear_backup_json(self, json_rows: List[Dict]):
        """Crea backup de datos JSON"""
        try:
            if not json_rows:
                return
            
            fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_file = f"{FILE_CONFIG.BACKUP_DIR}/backup_{fecha_actual}.json"
            
            import json
            with open(backup_file, "w", encoding="utf-8") as f:
                json.dump(json_rows, f, ensure_ascii=False, indent=2)
            
            print(f"💾 Backup JSON guardado: {backup_file}")
        except Exception as e:
            print(f"⚠️ Error creando backup JSON: {e}")

# Instancia global
excel_generator = ExcelGenerator()