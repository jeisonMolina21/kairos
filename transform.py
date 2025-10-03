import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta
from openpyxl.worksheet.datavalidation import DataValidation
import os
import json
import requests
import urllib3

# Desactivar advertencias SSL (opcional)
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# Configuración API
BASE_URL = "http://10.0.1.14:8000"
ADMIN_MAIL = "admin@admin.com"
ADMIN_PASSWORD = "Admin3811"

timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

# ========== ESTILOS MODERNOS FUNDACIÓN UNIVERSITARIA DE HORIZONTE ==========
class EstilosModernos:
    # Paleta de colores institucionales modernos
    AZUL_PRINCIPAL = "0054A6"      # Azul principal institucional
    AZUL_SECUNDARIO = "0078D4"     # Azul secundario
    VERDE_EXITO = "107C10"         # Verde para indicadores positivos
    NARANJA_ALERTA = "D83B01"      # Naranja para advertencias
    ROJO_CRITICO = "E81123"        # Rojo para situaciones críticas
    GRIS_CLARO = "F3F2F1"          # Gris claro para fondos
    GRIS_MEDIO = "E1DFDD"          # Gris medio para bordes
    BLANCO = "FFFFFF"              # Blanco
    NEGRO = "323130"               # Negro moderno (no puro)
    
    # MODIFICACIÓN: Colores MÁS INTENSOS para mejor visibilidad
    VERDE_SUTIL = "C6E0B4"         # Verde más intenso para llegadas tempranas
    AMARILLO_SUTIL = "FFE699"      # Amarillo más intenso para llegadas a tiempo
    ROJO_SUTIL = "F8CBAD"          # Rojo más intenso para llegadas tardías
    
    # Fuentes modernas
    @staticmethod
    def fuente_titulo():
        return Font(bold=True, size=16, color=EstilosModernos.BLANCO, name='Arial')
    
    @staticmethod
    def fuente_subtitulo():
        return Font(bold=True, size=12, color=EstilosModernos.BLANCO, name='Arial')
    
    @staticmethod
    def fuente_encabezado():
        return Font(bold=True, size=11, color=EstilosModernos.BLANCO, name='Arial')
    
    @staticmethod
    def fuente_normal():
        return Font(size=10, name='Arial')
    
    @staticmethod
    def fuente_destacada():
        return Font(bold=True, size=10, name='Arial')
    
    # Alineaciones modernas
    @staticmethod
    def alineacion_centro():
        return Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    @staticmethod
    def alineacion_izquierda():
        return Alignment(horizontal="left", vertical="center", wrap_text=True)
    
    @staticmethod
    def alineacion_derecha():
        return Alignment(horizontal="right", vertical="center", wrap_text=True)
    
    # Bordes modernos y sutiles
    @staticmethod
    def borde_sutil():
        return Border(
            left=Side(style='thin', color=EstilosModernos.GRIS_MEDIO),
            right=Side(style='thin', color=EstilosModernos.GRIS_MEDIO),
            top=Side(style='thin', color=EstilosModernos.GRIS_MEDIO),
            bottom=Side(style='thin', color=EstilosModernos.GRIS_MEDIO)
        )
    
    @staticmethod
    def borde_destacado():
        return Border(
            left=Side(style='medium', color=EstilosModernos.AZUL_PRINCIPAL),
            right=Side(style='medium', color=EstilosModernos.AZUL_PRINCIPAL),
            top=Side(style='medium', color=EstilosModernos.AZUL_PRINCIPAL),
            bottom=Side(style='medium', color=EstilosModernos.AZUL_PRINCIPAL)
        )
    
    # Fills modernos
    @staticmethod
    def fill_encabezado_principal():
        return PatternFill(start_color=EstilosModernos.AZUL_PRINCIPAL, 
                          end_color=EstilosModernos.AZUL_PRINCIPAL, 
                          fill_type="solid")
    
    @staticmethod
    def fill_encabezado_secundario():
        return PatternFill(start_color=EstilosModernos.AZUL_SECUNDARIO, 
                          end_color=EstilosModernos.AZUL_SECUNDARIO, 
                          fill_type="solid")
    
    @staticmethod
    def fill_fila_par():
        return PatternFill(start_color=EstilosModernos.GRIS_CLARO, 
                          end_color=EstilosModernos.GRIS_CLARO, 
                          fill_type="solid")
    
    @staticmethod
    def fill_verde():
        return PatternFill(start_color=EstilosModernos.VERDE_EXITO, 
                          end_color=EstilosModernos.VERDE_EXITO, 
                          fill_type="solid")
    
    @staticmethod
    def fill_naranja():
        return PatternFill(start_color=EstilosModernos.NARANJA_ALERTA, 
                          end_color=EstilosModernos.NARANJA_ALERTA, 
                          fill_type="solid")
    
    @staticmethod
    def fill_rojo():
        return PatternFill(start_color=EstilosModernos.ROJO_CRITICO, 
                          end_color=EstilosModernos.ROJO_CRITICO, 
                          fill_type="solid")
    
    # Fills sutiles para puntualidad (MODIFICADOS: más intensos)
    @staticmethod
    def fill_verde_sutil():
        return PatternFill(start_color=EstilosModernos.VERDE_SUTIL, 
                          end_color=EstilosModernos.VERDE_SUTIL, 
                          fill_type="solid")
    
    @staticmethod
    def fill_amarillo_sutil():
        return PatternFill(start_color=EstilosModernos.AMARILLO_SUTIL, 
                          end_color=EstilosModernos.AMARILLO_SUTIL, 
                          fill_type="solid")
    
    @staticmethod
    def fill_rojo_sutil():
        return PatternFill(start_color=EstilosModernos.ROJO_SUTIL, 
                          end_color=EstilosModernos.ROJO_SUTIL, 
                          fill_type="solid")

def autenticar():
    url = f"{BASE_URL}/api/auth/login"
    payload = {"mail": ADMIN_MAIL, "password": ADMIN_PASSWORD}
    try:
        r = requests.post(url, json=payload, timeout=15, verify=False)
        print(f"🌐 URL de autenticación: {url}")
        if r.status_code == 200:
            token = r.json().get("token")
            if token:
                print("✅ Token recibido")
                return token
        print(f"❌ Error login ({r.status_code}): {r.text}")
        return None
    except Exception as e:
        print(f"❌ Excepción en autenticación: {e}")
        return None

def get_headers(token):
    return {"Authorization": f"Bearer {token}"}

def obtener_permisos(token):
    """Obtiene permisos de la API según la estructura específica proporcionada"""
    url = f"{BASE_URL}/api/permissions/my-permissions/"
    try:
        r = requests.get(url, headers=get_headers(token), timeout=15, verify=False)
        if r.status_code == 200:
            data = r.json()
            print("✅ Permisos obtenidos de la API")
            
            # DEPURACIÓN: Imprimir estructura de la respuesta
            print(f"🔍 Estructura de respuesta de permisos: tipo={type(data)}")
            
            # Extraer la lista de permisos de la clave 'allPermissions'
            permisos_lista = []
            
            if isinstance(data, dict) and 'allPermissions' in data:
                print("✅ Encontrada lista de permisos en clave 'allPermissions'")
                permisos_lista = data['allPermissions']
            elif isinstance(data, list):
                print("✅ La respuesta es directamente una lista")
                permisos_lista = data
            else:
                print("❌ No se pudo extraer la lista de permisos")
                return []
            
            print(f"✅ {len(permisos_lista)} permisos encontrados")
            
            # Procesar cada permiso según la estructura específica
            permisos_procesados = []
            for permiso in permisos_lista:
                try:
                    # Verificar que el permiso esté aprobado (solo procesar "Aprobado")
                    if permiso.get('status') != 'Aprobado':
                        print(f"⏭️  Permiso no aprobado, omitiendo: {permiso.get('status')}")
                        continue
                    
                    # Obtener number_id del usuario según la estructura
                    user_data = permiso.get('user', {})
                    number_id = str(user_data.get('number_id', ''))
                    if not number_id:
                        print("⏭️  Permiso sin number_id, omitiendo")
                        continue
                    
                    # Obtener fechas según la estructura
                    start_date_str = permiso.get('start_date_time', '')
                    end_date_str = permiso.get('end_date_time', '')
                    
                    if not start_date_str or not end_date_str:
                        print("⏭️  Permiso sin fechas válidas, omitiendo")
                        continue
                    
                    # Convertir fechas (formato: "2025-09-10T09:00:00.000Z")
                    start_date = datetime.fromisoformat(start_date_str.replace('Z', '+00:00'))
                    end_date = datetime.fromisoformat(end_date_str.replace('Z', '+00:00'))
                    
                    # Calcular duración en segundos (diferencia entre end y start)
                    duration_seconds = int((end_date - start_date).total_seconds())
                    
                    # Obtener tipo de permiso según la estructura
                    type_permission_data = permiso.get('typePermission', {})
                    permission_type_full = type_permission_data.get('type', 'Permiso')
                    
                    # Clasificar el tipo de permiso según las siglas
                    if permission_type_full.startswith('LR'):
                        permission_type = 'LR - Licencia Remunerada'
                    elif permission_type_full.startswith('LNR'):
                        permission_type = 'LNR - Licencia No Remunerada'
                    elif permission_type_full.startswith('PR'):
                        permission_type = 'PR - Permiso Remunerado'
                    elif permission_type_full.startswith('PRN'):
                        permission_type = 'PRN - Permiso No Remunerado'
                    else:
                        permission_type = permission_type_full
                    
                    permisos_procesados.append({
                        'user_id': number_id,
                        'start_date': start_date.date(),
                        'end_date': end_date.date(),
                        'duration_seconds': duration_seconds,
                        'type': permission_type,
                        'type_full': permission_type_full,
                        'status': permiso.get('status', '')
                    })
                    
                    print(f"✅ Permiso procesado: {number_id}, {start_date.date()}, {permission_type}, {duration_seconds} segundos")
                    
                except Exception as e:
                    print(f"❌ Error al procesar permiso: {e}")
                    continue
            
            print(f"✅ {len(permisos_procesados)} permisos válidos procesados")
            return permisos_procesados
            
        print(f"❌ Error al obtener permisos ({r.status_code}): {r.text}")
        return []
    except Exception as e:
        print(f"❌ Excepción al obtener permisos: {e}")
        return []

def obtener_horarios_api(token):
    """Obtiene los horarios de la API"""
    url = f"{BASE_URL}/api/schedules"
    try:
        r = requests.get(url, headers=get_headers(token), timeout=15, verify=False)
        if r.status_code == 200:
            print("✅ Horarios obtenidos de la API")
            return r.json()
        else:
            print(f"❌ Error al obtener horarios ({r.status_code}): {r.text}")
            return []
    except Exception as e:
        print(f"❌ Excepción al obtener horarios: {e}")
        return []

def obtener_horario_usuario_default(user_id, fecha):
    """Retorna horario por defecto si no hay horario en la API: 8:00 AM - 4:00 PM"""
    return "08:00:00", "16:00:00"

def analizar_puntualidad(df_resumen, horarios_api):
    """Analiza la puntualidad comparando con los horarios programados"""
    # Crear diccionario de horarios por usuario
    horarios_por_usuario = {}
    if horarios_api:
        for horario in horarios_api:
            user_id = horario['user']['number_id']
            horarios_por_usuario[user_id] = horario
    
    # Analizar puntualidad para cada registro
    resultados_puntualidad = []
    
    for _, registro in df_resumen.iterrows():
        user_id = str(registro['ID'])
        fecha = registro['Fecha']
        
        # Obtener horario programado o usar por defecto
        if user_id in horarios_por_usuario:
            horario = horarios_por_usuario[user_id]
            dia_semana = fecha.strftime('%A').lower()
            
            # Mapear días en español
            dias_map = {
                'monday': 'monday',
                'tuesday': 'tuesday', 
                'wednesday': 'wednesday',
                'thursday': 'thursday',
                'friday': 'friday',
                'saturday': 'saturday'
            }
            
            dia_key = dias_map.get(dia_semana)
            if dia_key:
                hora_entrada_programada = horario.get(f'{dia_key}_start')
                hora_salida_programada = horario.get(f'{dia_key}_end')
            else:
                # Si no encuentra el día, usar por defecto
                hora_entrada_programada, hora_salida_programada = obtener_horario_usuario_default(user_id, fecha)
        else:
            # Usar horario por defecto
            hora_entrada_programada, hora_salida_programada = obtener_horario_usuario_default(user_id, fecha)
        
        # Si no hay horario programado, usar por defecto
        if not hora_entrada_programada:
            hora_entrada_programada = "08:00:00"
        if not hora_salida_programada:
            hora_salida_programada = "16:00:00"
        
        hora_entrada_real = registro['Entrada']
        hora_salida_real = registro['Salida']
        
        # Analizar puntualidad de entrada
        diferencia_entrada = 0
        color_entrada = "amarillo"
        
        if hora_entrada_real and hora_entrada_programada:
            try:
                # Crear objetos datetime para comparación
                hora_programada_entrada = datetime.strptime(hora_entrada_programada, '%H:%M:%S')
                hora_real_entrada = datetime.strptime(hora_entrada_real, '%H:%M:%S')
                
                # Calcular diferencia en minutos
                diferencia_entrada = (hora_real_entrada - hora_programada_entrada).total_seconds() / 60
                
                # Clasificar puntualidad de entrada
                if diferencia_entrada <= -5:  # Llegó 5+ minutos antes
                    color_entrada = "verde"
                elif diferencia_entrada <= 5:  # Llegó dentro de ±5 minutos
                    color_entrada = "amarillo" 
                else:  # Llegó más de 5 minutos tarde
                    color_entrada = "rojo"
            except Exception as e:
                print(f"⚠️ Error procesando horario de entrada para {user_id}: {e}")
                color_entrada = "amarillo"  # Valor por defecto
        
        # Analizar puntualidad de salida
        diferencia_salida = 0
        color_salida = "amarillo"
        
        if hora_salida_real and hora_salida_programada:
            try:
                # Crear objetos datetime para comparación
                hora_programada_salida = datetime.strptime(hora_salida_programada, '%H:%M:%S')
                hora_real_salida = datetime.strptime(hora_salida_real, '%H:%M:%S')
                
                # Calcular diferencia en minutos
                diferencia_salida = (hora_real_salida - hora_programada_salida).total_seconds() / 60
                
                # Clasificar puntualidad de salida
                if diferencia_salida >= 5:  # Se fue 5+ minutos después
                    color_salida = "verde"
                elif diferencia_salida >= -5:  # Se fue dentro de ±5 minutos
                    color_salida = "amarillo" 
                else:  # Se fue más de 5 minutos antes
                    color_salida = "rojo"
            except Exception as e:
                print(f"⚠️ Error procesando horario de salida para {user_id}: {e}")
                color_salida = "amarillo"  # Valor por defecto
        
        resultados_puntualidad.append({
            'user_id': user_id,
            'nombre': registro['Nombre'],
            'apellido': registro['Apellido'],
            'fecha': fecha,
            'dia_semana': fecha.strftime('%A').capitalize(),
            'hora_entrada_programada': hora_entrada_programada,
            'hora_entrada_real': hora_entrada_real,
            'diferencia_entrada_minutos': diferencia_entrada,
            'color_entrada': color_entrada,
            'hora_salida_programada': hora_salida_programada,
            'hora_salida_real': hora_salida_real,
            'diferencia_salida_minutos': diferencia_salida,
            'color_salida': color_salida
        })
    
    return resultados_puntualidad

def crear_top5_llegadas_tempranas(resultados_puntualidad):
    """Crea el top 5 de empleados que más días llegaron temprano en el mes"""
    if not resultados_puntualidad:
        return []
    
    # Contar días que llegó temprano por usuario
    usuarios_dias_temprano = {}
    
    for resultado in resultados_puntualidad:
        user_id = resultado['user_id']
        if user_id not in usuarios_dias_temprano:
            usuarios_dias_temprano[user_id] = {
                'nombre': resultado['nombre'],
                'apellido': resultado['apellido'],
                'dias_temprano': 0,
                'total_dias': 0,
                'registros': []
            }
        
        usuarios_dias_temprano[user_id]['total_dias'] += 1
        
        # Contar como día temprano si llegó 5+ minutos antes
        if resultado['color_entrada'] == 'verde':
            usuarios_dias_temprano[user_id]['dias_temprano'] += 1
        
        usuarios_dias_temprano[user_id]['registros'].append(resultado)
    
    # Calcular porcentaje de días temprano
    usuarios_ranking = []
    for user_id, data in usuarios_dias_temprano.items():
        if data['total_dias'] > 0:
            porcentaje_temprano = (data['dias_temprano'] / data['total_dias']) * 100
        else:
            porcentaje_temprano = 0
        
        usuarios_ranking.append({
            'user_id': user_id,
            'nombre': data['nombre'],
            'apellido': data['apellido'],
            'dias_temprano': data['dias_temprano'],
            'total_dias': data['total_dias'],
            'porcentaje_temprano': porcentaje_temprano,
            'color': 'verde' if porcentaje_temprano >= 80 else 'amarillo' if porcentaje_temprano >= 60 else 'rojo'
        })
    
    # Ordenar por días temprano (descendente)
    usuarios_ranking.sort(key=lambda x: x['dias_temprano'], reverse=True)
    
    # Tomar los top 5
    return usuarios_ranking[:5]

def crear_lista_completa_puntualidad(resultados_puntualidad):
    """Crea una lista completa de todos los empleados con su puntualidad"""
    if not resultados_puntualidad:
        return []
    
    # Agrupar por usuario
    usuarios_puntualidad = {}
    
    for resultado in resultados_puntualidad:
        user_id = resultado['user_id']
        if user_id not in usuarios_puntualidad:
            usuarios_puntualidad[user_id] = {
                'nombre': resultado['nombre'],
                'apellido': resultado['apellido'],
                'dias_temprano': 0,
                'dias_a_tiempo': 0,
                'dias_tarde': 0,
                'total_dias': 0,
                'registros': []
            }
        
        usuarios_puntualidad[user_id]['total_dias'] += 1
        
        # Contar por categoría de puntualidad
        if resultado['color_entrada'] == 'verde':
            usuarios_puntualidad[user_id]['dias_temprano'] += 1
        elif resultado['color_entrada'] == 'amarillo':
            usuarios_puntualidad[user_id]['dias_a_tiempo'] += 1
        else:
            usuarios_puntualidad[user_id]['dias_tarde'] += 1
        
        usuarios_puntualidad[user_id]['registros'].append(resultado)
    
    # Calcular estadísticas por usuario
    usuarios_estadisticas = []
    for user_id, data in usuarios_puntualidad.items():
        if data['total_dias'] > 0:
            porcentaje_temprano = (data['dias_temprano'] / data['total_dias']) * 100
            porcentaje_a_tiempo = (data['dias_a_tiempo'] / data['total_dias']) * 100
            porcentaje_tarde = (data['dias_tarde'] / data['total_dias']) * 100
        else:
            porcentaje_temprano = porcentaje_a_tiempo = porcentaje_tarde = 0
        
        # Determinar color general
        if porcentaje_temprano >= 80:
            color_general = 'verde'
        elif porcentaje_temprano >= 60 or porcentaje_a_tiempo >= 80:
            color_general = 'amarillo'
        else:
            color_general = 'rojo'
        
        usuarios_estadisticas.append({
            'user_id': user_id,
            'nombre': data['nombre'],
            'apellido': data['apellido'],
            'dias_temprano': data['dias_temprano'],
            'dias_a_tiempo': data['dias_a_tiempo'],
            'dias_tarde': data['dias_tarde'],
            'total_dias': data['total_dias'],
            'porcentaje_temprano': porcentaje_temprano,
            'porcentaje_a_tiempo': porcentaje_a_tiempo,
            'porcentaje_tarde': porcentaje_tarde,
            'color': color_general
        })
    
    # Ordenar por porcentaje de días temprano (descendente)
    usuarios_estadisticas.sort(key=lambda x: x['porcentaje_temprano'], reverse=True)
    
    return usuarios_estadisticas

def generar_hoja_horarios(wb, df_resumen, token):
    """Genera la hoja de horarios con top 5 y lista completa - FORMATO MODERNO"""
    try:
        # Obtener horarios de la API
        horarios_api = obtener_horarios_api(token)
        
        # Analizar puntualidad
        resultados_puntualidad = analizar_puntualidad(df_resumen, horarios_api)
        if not resultados_puntualidad:
            print("⚠️ No hay datos de puntualidad para generar la hoja Horarios")
            return
        
        # Crear top 5 de llegadas tempranas
        top5_llegadas_tempranas = crear_top5_llegadas_tempranas(resultados_puntualidad)
        
        # Crear lista completa
        lista_completa = crear_lista_completa_puntualidad(resultados_puntualidad)
        
        # Crear hoja
        if 'Horarios' in wb.sheetnames:
            ws_horarios = wb['Horarios']
            # Limpiar hoja existente
            ws_horarios.delete_rows(1, ws_horarios.max_row)
        else:
            ws_horarios = wb.create_sheet("Horarios")
        
        # ========== TOP 5 LLEGADAS TEMPRANAS - FORMATO MODERNO ==========
        # Título principal
        ws_horarios.merge_cells('A1:G1')
        titulo = ws_horarios.cell(row=1, column=1, value="TOP 5 - EMPLEADOS CON MÁS DÍAS DE LLEGADA TEMPRANA")
        titulo.font = EstilosModernos.fuente_titulo()
        titulo.fill = EstilosModernos.fill_encabezado_principal()
        titulo.alignment = EstilosModernos.alineacion_centro()
        
        # Subtítulo
        ws_horarios.merge_cells('A2:G2')
        subtitulo = ws_horarios.cell(row=2, column=1, 
                                   value="Empleados con mayor cantidad de días llegando 5+ minutos antes de su horario programado")
        subtitulo.font = EstilosModernos.fuente_subtitulo()
        subtitulo.fill = EstilosModernos.fill_encabezado_secundario()
        subtitulo.alignment = EstilosModernos.alineacion_centro()
        
        # Información de período
        ws_horarios.merge_cells('A3:G3')
        info_periodo = ws_horarios.cell(row=3, column=1, 
                                      value=f"Período analizado: {df_resumen['Fecha'].min().strftime('%d/%m/%Y')} - {df_resumen['Fecha'].max().strftime('%d/%m/%Y')}")
        info_periodo.font = Font(bold=True, size=10, color=EstilosModernos.AZUL_PRINCIPAL, name='Arial')
        info_periodo.alignment = EstilosModernos.alineacion_centro()
        info_periodo.fill = PatternFill(start_color="E6F3FF", end_color="E6F3FF", fill_type="solid")
        
        # Espaciado
        fila_encabezados_top5 = 5
        
        # Encabezados del top 5
        encabezados_top5 = ["#", "Documento", "Nombre", "Apellido", 
                          "Días que Llegó Temprano", "Días Analizados", "Estado"]
        
        for col, encabezado in enumerate(encabezados_top5, 1):
            celda = ws_horarios.cell(row=fila_encabezados_top5, column=col, value=encabezado)
            celda.font = EstilosModernos.fuente_encabezado()
            celda.fill = EstilosModernos.fill_encabezado_secundario()
            celda.alignment = EstilosModernos.alineacion_centro()
            celda.border = EstilosModernos.borde_destacado()
        
        # Datos del top 5
        fila_actual = fila_encabezados_top5 + 1
        for i, empleado in enumerate(top5_llegadas_tempranas, 1):
            # Determinar estado y color
            if empleado['color'] == 'verde':
                estado = "Excelente"
                color_fondo = EstilosModernos.VERDE_EXITO
            elif empleado['color'] == 'amarillo':
                estado = "Bueno" 
                color_fondo = EstilosModernos.NARANJA_ALERTA
            else:
                estado = "A mejorar"
                color_fondo = EstilosModernos.ROJO_CRITICO
            
            # Escribir datos
            ws_horarios.cell(row=fila_actual, column=1, value=i).alignment = EstilosModernos.alineacion_centro()
            ws_horarios.cell(row=fila_actual, column=2, value=empleado['user_id']).alignment = EstilosModernos.alineacion_centro()
            ws_horarios.cell(row=fila_actual, column=3, value=empleado['nombre']).alignment = EstilosModernos.alineacion_izquierda()
            ws_horarios.cell(row=fila_actual, column=4, value=empleado['apellido']).alignment = EstilosModernos.alineacion_izquierda()
            ws_horarios.cell(row=fila_actual, column=5, value=f"{empleado['dias_temprano']} días ({empleado['porcentaje_temprano']:.1f}%)").alignment = EstilosModernos.alineacion_centro()
            ws_horarios.cell(row=fila_actual, column=6, value=empleado['total_dias']).alignment = EstilosModernos.alineacion_centro()
            
            celda_estado = ws_horarios.cell(row=fila_actual, column=7, value=estado)
            celda_estado.fill = PatternFill(start_color=color_fondo, end_color=color_fondo, fill_type="solid")
            celda_estado.font = Font(color=EstilosModernos.BLANCO, bold=True, name='Arial')
            celda_estado.alignment = EstilosModernos.alineacion_centro()
            
            # Aplicar estilo de fila alternado
            if fila_actual % 2 == 0:
                for col in range(1, 8):
                    ws_horarios.cell(row=fila_actual, column=col).fill = EstilosModernos.fill_fila_par()
            
            fila_actual += 1
        
        # ========== LISTA COMPLETA DE EMPLEADOS - FORMATO MODERNO ==========
        fila_separacion = fila_actual + 3
        
        # Título de lista completa
        ws_horarios.merge_cells(f'A{fila_separacion}:H{fila_separacion}')
        titulo_lista = ws_horarios.cell(row=fila_separacion, column=1, value="LISTA COMPLETA - PUNTUALIDAD GENERAL")
        titulo_lista.font = EstilosModernos.fuente_titulo()
        titulo_lista.fill = EstilosModernos.fill_encabezado_principal()
        titulo_lista.alignment = EstilosModernos.alineacion_centro()
        
        # Información de resumen
        ws_horarios.merge_cells(f'A{fila_separacion+1}:H{fila_separacion+1}')
        info_resumen = ws_horarios.cell(row=fila_separacion+1, column=1, 
                                      value=f"Total de empleados analizados: {len(lista_completa)} | Período: {df_resumen['Fecha'].min().strftime('%d/%m/%Y')} - {df_resumen['Fecha'].max().strftime('%d/%m/%Y')}")
        info_resumen.font = Font(bold=True, size=10, color=EstilosModernos.AZUL_PRINCIPAL, name='Arial')
        info_resumen.alignment = EstilosModernos.alineacion_centro()
        info_resumen.fill = PatternFill(start_color="E6F3FF", end_color="E6F3FF", fill_type="solid")
        
        # Encabezados de lista completa
        fila_encabezados_lista = fila_separacion + 2
        encabezados_lista = ["#", "Documento", "Nombre", "Apellido", 
                           "Días Temprano", "Días a Tiempo", "Días Tarde", "Estado"]
        
        for col, encabezado in enumerate(encabezados_lista, 1):
            celda = ws_horarios.cell(row=fila_encabezados_lista, column=col, value=encabezado)
            celda.font = EstilosModernos.fuente_encabezado()
            celda.fill = EstilosModernos.fill_encabezado_secundario()
            celda.alignment = EstilosModernos.alineacion_centro()
            celda.border = EstilosModernos.borde_destacado()
        
        # Datos de lista completa
        fila_actual_lista = fila_encabezados_lista + 1
        for i, empleado in enumerate(lista_completa, 1):
            # Determinar estado y color
            if empleado['color'] == 'verde':
                estado = "Excelente"
                color_fondo = EstilosModernos.VERDE_EXITO
            elif empleado['color'] == 'amarillo':
                estado = "Bueno" 
                color_fondo = EstilosModernos.NARANJA_ALERTA
            else:
                estado = "A mejorar"
                color_fondo = EstilosModernos.ROJO_CRITICO
            
            # Escribir datos
            ws_horarios.cell(row=fila_actual_lista, column=1, value=i).alignment = EstilosModernos.alineacion_centro()
            ws_horarios.cell(row=fila_actual_lista, column=2, value=empleado['user_id']).alignment = EstilosModernos.alineacion_centro()
            ws_horarios.cell(row=fila_actual_lista, column=3, value=empleado['nombre']).alignment = EstilosModernos.alineacion_izquierda()
            ws_horarios.cell(row=fila_actual_lista, column=4, value=empleado['apellido']).alignment = EstilosModernos.alineacion_izquierda()
            ws_horarios.cell(row=fila_actual_lista, column=5, value=f"{empleado['dias_temprano']} ({empleado['porcentaje_temprano']:.1f}%)").alignment = EstilosModernos.alineacion_centro()
            ws_horarios.cell(row=fila_actual_lista, column=6, value=f"{empleado['dias_a_tiempo']} ({empleado['porcentaje_a_tiempo']:.1f}%)").alignment = EstilosModernos.alineacion_centro()
            ws_horarios.cell(row=fila_actual_lista, column=7, value=f"{empleado['dias_tarde']} ({empleado['porcentaje_tarde']:.1f}%)").alignment = EstilosModernos.alineacion_centro()
            
            celda_estado = ws_horarios.cell(row=fila_actual_lista, column=8, value=estado)
            celda_estado.fill = PatternFill(start_color=color_fondo, end_color=color_fondo, fill_type="solid")
            celda_estado.font = Font(color=EstilosModernos.BLANCO, bold=True, name='Arial')
            celda_estado.alignment = EstilosModernos.alineacion_centro()
            
            # Aplicar estilo de fila alternado
            if fila_actual_lista % 2 == 0:
                for col in range(1, 9):
                    ws_horarios.cell(row=fila_actual_lista, column=col).fill = EstilosModernos.fill_fila_par()
            
            fila_actual_lista += 1
        
        # Ajustar anchos de columnas
        for col in range(1, 9):
            if col in [1, 6, 7]:  # Columnas estrechas
                ws_horarios.column_dimensions[get_column_letter(col)].width = 12
            elif col in [3, 4]:   # Columnas de nombres más anchas
                ws_horarios.column_dimensions[get_column_letter(col)].width = 20
            elif col == 2:        # Documento
                ws_horarios.column_dimensions[get_column_letter(col)].width = 15
            elif col == 5:        # Días temprano
                ws_horarios.column_dimensions[get_column_letter(col)].width = 18
            elif col == 8:        # Estado
                ws_horarios.column_dimensions[get_column_letter(col)].width = 15
        
        # Aplicar bordes a todas las celdas con datos
        for fila in range(5, fila_actual):
            for col in range(1, 8):
                ws_horarios.cell(row=fila, column=col).border = EstilosModernos.borde_sutil()
        
        for fila in range(fila_encabezados_lista, fila_actual_lista):
            for col in range(1, 9):
                ws_horarios.cell(row=fila, column=col).border = EstilosModernos.borde_sutil()
        
        print("✅ Hoja 'Horarios' generada exitosamente con formato moderno")
        
    except Exception as e:
        print(f"❌ Error al generar hoja de horarios: {e}")

def aplicar_formato_puntualidad_resumen(ws_resumen, df_resumen, token):
    """Aplica formato de colores a las horas de ingreso y salida en Resumen Diario"""
    try:
        # Obtener horarios de la API
        horarios_api = obtener_horarios_api(token)
        
        # Analizar puntualidad
        resultados_puntualidad = analizar_puntualidad(df_resumen, horarios_api)
        if not resultados_puntualidad:
            print("⚠️ No hay datos de puntualidad para aplicar formato")
            return
        
        # Crear diccionario para búsqueda rápida por usuario y fecha
        puntualidad_dict = {}
        for resultado in resultados_puntualidad:
            key = f"{resultado['user_id']}_{resultado['fecha'].strftime('%Y-%m-%d')}"
            puntualidad_dict[key] = resultado
        
        # MODIFICACIÓN: Contador para verificar cuántas celdas se están coloreando
        celdas_coloreadas = 0
        
        # Aplicar formato a cada fila en Resumen Diario
        for fila in range(3, len(df_resumen) + 3):  # Fila 3 en adelante (fila 1-2 son encabezados/títulos)
            user_id = ws_resumen.cell(row=fila, column=1).value  # Columna A: ID
            fecha_celda = ws_resumen.cell(row=fila, column=4).value  # Columna D: Fecha
            
            if user_id and fecha_celda:
                # Convertir fecha a formato string para búsqueda
                if isinstance(fecha_celda, datetime):
                    fecha_str = fecha_celda.strftime('%Y-%m-%d')
                else:
                    try:
                        fecha_str = pd.to_datetime(fecha_celda).strftime('%Y-%m-%d')
                    except:
                        continue
                
                key = f"{user_id}_{fecha_str}"
                
                if key in puntualidad_dict:
                    resultado = puntualidad_dict[key]
                    
                    # Aplicar color a hora de entrada (Columna E)
                    celda_entrada = ws_resumen.cell(row=fila, column=5)
                    if resultado['color_entrada'] == 'verde':
                        celda_entrada.fill = EstilosModernos.fill_verde_sutil()
                        celdas_coloreadas += 1
                    elif resultado['color_entrada'] == 'amarillo':
                        celda_entrada.fill = EstilosModernos.fill_amarillo_sutil()
                        celdas_coloreadas += 1
                    else:  # rojo
                        celda_entrada.fill = EstilosModernos.fill_rojo_sutil()
                        celdas_coloreadas += 1
                    
                    # Aplicar color a hora de salida (Columna F)
                    celda_salida = ws_resumen.cell(row=fila, column=6)
                    if resultado['color_salida'] == 'verde':
                        celda_salida.fill = EstilosModernos.fill_verde_sutil()
                        celdas_coloreadas += 1
                    elif resultado['color_salida'] == 'amarillo':
                        celda_salida.fill = EstilosModernos.fill_amarillo_sutil()
                        celdas_coloreadas += 1
                    else:  # rojo
                        celda_salida.fill = EstilosModernos.fill_rojo_sutil()
                        celdas_coloreadas += 1
        
        print(f"✅ Formato de puntualidad aplicado en Resumen Diario ({celdas_coloreadas} celdas coloreadas)")
        
    except Exception as e:
        print(f"❌ Error al aplicar formato de puntualidad: {e}")

# ========== FUNCIONES AUXILIARES ==========

def calcular_semana_mes(fecha):
    if pd.isna(fecha):
        return 0
    primer_dia = fecha.replace(day=1)
    dia_semana = primer_dia.weekday()
    dias_hasta_sabado = (5 - dia_semana) % 7
    primer_sabado = primer_dia + timedelta(days=int(dias_hasta_sabado))
    if fecha <= primer_sabado:
        return 1
    else:
        dias_despues_sabado = (fecha - primer_sabado).days
        return int(2 + (dias_despues_sabado // 7))

def obtener_rango_semana(año, mes_num, semana):
    """Obtiene el rango de fechas (inicio y fin) para una semana específica del mes"""
    # Convertir a tipos nativos de Python
    año = int(año)
    mes_num = int(mes_num)
    semana = int(semana)
    
    if mes_num < 1 or mes_num > 12:
        return "Rango no disponible"
    
    # Primer día del mes
    primer_dia = datetime(año, mes_num, 1)
    
    # Calcular el primer sábado del mes
    dia_semana_primer_dia = primer_dia.weekday()
    dias_hasta_primer_sabado = (5 - dia_semana_primer_dia) % 7
    primer_sabado = primer_dia + timedelta(days=int(dias_hasta_primer_sabado))
    
    if semana == 1:
        inicio_semana = primer_dia
        fin_semana = primer_sabado
    else:
        # Para semanas posteriores, calcular a partir del primer sábado
        inicio_semana = primer_sabado + timedelta(days=int((semana-2)*7 + 1))
        fin_semana = primer_sabado + timedelta(days=int((semana-1)*7))
    
    # Asegurarse de que fin_semana no exceda el último día del mes
    if mes_num == 12:
        ultimo_dia_mes = datetime(año, 12, 31)
    else:
        ultimo_dia_mes = datetime(año, mes_num+1, 1) - timedelta(days=1)
    
    if fin_semana > ultimo_dia_mes:
        fin_semana = ultimo_dia_mes
    
    # Formatear las fechas
    formato_fecha = "%d/%m"
    inicio_str = inicio_semana.strftime(formato_fecha)
    fin_str = fin_semana.strftime(formato_fecha)
    
    # Obtener nombre abreviado del mes
    meses_abreviados = {
        1: "ene", 2: "feb", 3: "mar", 4: "abr", 5: "may", 6: "jun",
        7: "jul", 8: "ago", 9: "sep", 10: "oct", 11: "nov", 12: "dic"
    }
    mes_abreviado = meses_abreviados.get(mes_num, "")
    
    return f"{inicio_str} {mes_abreviado} - {fin_str} {mes_abreviado}"

def formatear_hora(segundos):
    if pd.isna(segundos) or segundos == 0:
        return "00:00:00"
    try:
        segundos = int(segundos)
        h = segundos // 3600
        m = (segundos % 3600) // 60
        s = segundos % 60
        return f"{h:02d}:{m:02d}:{s:02d}"
    except:
        return "00:00:00"

def hhmmss_a_segundos(hhmmss):
    try:
        if pd.isna(hhmmss) or hhmmss == "":
            return 0
        partes = str(hhmmss).split(":")
        if len(partes) == 3:
            h, m, s = map(int, partes)
            return h * 3600 + m * 60 + s
        return 0
    except:
        return 0

def subir_excel_api(token, file_path):
    url = f"{BASE_URL}/api/attendance-reports/upload-excel"
    
    try:
        print(f"🌐 URL de subida: {url}")
        print(f"📁 Archivo a subir: {file_path}")
        
        headers = {
            "Authorization": f"Bearer {token}"
        }
        
        current_date = datetime.now()
        year = str(current_date.year)
        month = str(current_date.month).zfill(2)
        
        data = {
            "year": year,
            "month": month
        }
        
        with open(file_path, 'rb') as f:
            files = {
                "attendance_excel": (os.path.basename(file_path), f, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            }
            
            print("🌐 Subiendo archivo a la API...")
            response = requests.post(url, headers=headers, data=data, files=files, timeout=30, verify=False)
        
        if response.status_code in [200, 201]:
            print("✅ Archivo subido exitosamente a la API")
            return True
        else:
            print(f"❌ Error al subir a la API: {response.status_code}")
            return False
            
    except Exception as e:
        print(f"❌ Error inesperado al subir archivo: {e}")
        return False

def aplicar_formato_moderno(ws, tipo_hoja):
    """Aplica formato moderno consistente a toda la hoja"""
    # Aplicar bordes sutiles a todas las celdas con datos
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                cell.border = EstilosModernos.borde_sutil()
                # Aplicar alineación centrada por defecto
                cell.alignment = EstilosModernos.alineacion_centro()
    
    # Ajustar anchos de columna específicos para cada tipo de hoja
    if tipo_hoja == "Semanas":
        anchos = {'A': 12, 'B': 30}  # Documento y Nombre
        for col, width in anchos.items():
            ws.column_dimensions[col].width = width
        
        # Columnas de días (C en adelante)
        for col in range(3, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 15
    
    elif tipo_hoja == "Resumen Diario":
        anchos = {
            'A': 10, 'B': 20, 'C': 20, 'D': 12, 
            'E': 10, 'F': 10, 'G': 12, 'H': 12, 'I': 12
        }
        for col, width in anchos.items():
            if col in ws.column_dimensions:
                ws.column_dimensions[col].width = width
    
    elif tipo_hoja == "Registros Brutos":
        # Autoajuste inteligente para registros brutos
        for col in range(1, ws.max_column + 1):
            max_length = 0
            col_letter = get_column_letter(col)
            for cell in ws[col_letter]:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            adjusted_width = min(max_length + 2, 25)
            ws.column_dimensions[col_letter].width = adjusted_width

def generar_excel_personalizado(df_raw, df_resumen, json_rows, input_path, valid_ids):
    # Procesar df_resumen
    df_resumen['ID'] = df_resumen['ID'].astype(str).str.replace(r'\.0$', '', regex=True)
    valid_ids_str = [str(i).replace('.0', '') for i in valid_ids]
    df_resumen = df_resumen[df_resumen['ID'].isin(valid_ids_str)].copy()
    df_resumen['horas_netas_segundos'] = df_resumen['HorasNetas'].apply(hhmmss_a_segundos)
    
    # Convertir a tipos nativos de Python
    df_resumen['ID'] = df_resumen['ID'].apply(lambda x: int(x))
    df_resumen['Nombre'] = df_resumen['Nombre'].astype(str)
    df_resumen['Apellido'] = df_resumen['Apellido'].astype(str)
    df_resumen['Fecha'] = pd.to_datetime(df_resumen['Fecha'])
    
    # Crear columnas derivadas de la fecha
    df_resumen['año'] = df_resumen['Fecha'].dt.year
    df_resumen['mes'] = df_resumen['Fecha'].dt.month_name(locale='es_ES')
    df_resumen['mes_num'] = df_resumen['Fecha'].dt.month
    df_resumen['semana_mes'] = df_resumen['Fecha'].apply(calcular_semana_mes)
    df_resumen['dia_semana'] = df_resumen['Fecha'].dt.day_name(locale='es_ES').str.lower()
    
    # Convertir a tipos nativos
    df_resumen['año'] = df_resumen['año'].apply(lambda x: int(x))
    df_resumen['mes_num'] = df_resumen['mes_num'].apply(lambda x: int(x))
    df_resumen['semana_mes'] = df_resumen['semana_mes'].apply(lambda x: int(x))
    
    dias_orden = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado']
    df_resumen = df_resumen[df_resumen['dia_semana'].isin(dias_orden)]
    df_resumen['nombre_completo'] = df_resumen['Nombre'] + " " + df_resumen['Apellido']

    # Separar apellidos
    def separar_apellidos(apellido):
        if pd.isna(apellido):
            return "", ""
        partes = str(apellido).split()
        if len(partes) >= 2:
            return partes[0], " ".join(partes[1:])
        elif len(partes) == 1:
            return partes[0], ""
        else:
            return "", ""

    apellidos_separados = df_resumen['Apellido'].apply(separar_apellidos)
    df_resumen['apellido1'] = apellidos_separados.str[0]
    df_resumen['apellido2'] = apellidos_separados.str[1]

    # Procesar df_raw
    df_raw['id'] = df_raw['id'].astype(str).str.replace(r'\.0$', '', regex=True)
    df_raw = df_raw[df_raw['id'].isin(valid_ids_str)]
    df_raw = df_raw[df_raw['id'] != '1111111112']

    # Crear workbook
    wb = openpyxl.Workbook()
    del wb[wb.sheetnames[0]]
    
    # Crear hojas en el orden solicitado: Resumen Semanal, Horarios, Resumen Diario, Registros Brutos
    ws_semanas = wb.create_sheet("Resumen Semanal", 0)      # Posición 0
    ws_horarios_temp = wb.create_sheet("Horarios_temp", 1)  # Temporal para luego reordenar
    ws_resumen = wb.create_sheet("Resumen Diario", 2)       # Posición 2
    ws_brutos = wb.create_sheet("Registros Brutos", 3)      # Posición 3

    # ========== HOJA SEMANAS - FORMATO MODERNO ==========
    # Título principal - MODIFICADO: Mostrar todos los meses presentes
    if not df_resumen.empty:
        meses_presentes = sorted(df_resumen['mes'].unique())
        if len(meses_presentes) == 1:
            titulo_mes = f"Mes: {meses_presentes[0]}"
        else:
            titulo_mes = f"Meses: {', '.join(meses_presentes)}"
        
        fecha_min = df_resumen['Fecha'].min().strftime('%d/%m/%Y')
        fecha_max = df_resumen['Fecha'].max().strftime('%d/%m/%Y')
        titulo_completo = f"INFORME DE ASISTENCIA SEMANAL - {titulo_mes} - Período: {fecha_min} a {fecha_max}"
    else:
        titulo_completo = "INFORME DE ASISTENCIA SEMANAL"
    
    ws_semanas.merge_cells('A1:Z1')
    titulo_principal = ws_semanas.cell(row=1, column=1, value=titulo_completo)
    titulo_principal.font = EstilosModernos.fuente_titulo()
    titulo_principal.fill = EstilosModernos.fill_encabezado_principal()
    titulo_principal.alignment = EstilosModernos.alineacion_centro()

    # Información adicional
    if not df_resumen.empty:
        ws_semanas.merge_cells('A2:Z2')
        info_empleados = ws_semanas.cell(row=2, column=1, value=f"Total empleados: {len(df_resumen['ID'].unique())} | Total registros: {len(df_resumen)}")
        info_empleados.font = EstilosModernos.fuente_subtitulo()
        info_empleados.fill = EstilosModernos.fill_encabezado_secundario()
        info_empleados.alignment = EstilosModernos.alineacion_centro()

    # Configurar controles
    ws_semanas['A4'] = "AÑO"
    año = df_resumen['año'].iloc[0] if not df_resumen.empty else datetime.now().year
    ws_semanas['B4'] = int(año)
    ws_semanas['A5'] = "MES"
    meses_unicos = sorted(df_resumen['mes'].unique())
    
    # Aplicar estilos modernos a controles
    for celda in ['A4', 'A5', 'B4', 'B5']:
        ws_semanas[celda].font = EstilosModernos.fuente_destacada()
        ws_semanas[celda].alignment = EstilosModernos.alineacion_centro()
        ws_semanas[celda].border = EstilosModernos.borde_destacado()
        ws_semanas[celda].fill = PatternFill(start_color="F0F8FF", end_color="F0F8FF", fill_type="solid")

    # Lista de validación para mes
    if meses_unicos:
        dv = DataValidation(type="list", formula1=f'"{",".join(meses_unicos)}"', allow_blank=False)
        ws_semanas.add_data_validation(dv)
        if meses_unicos:
            ws_semanas["B5"].value = meses_unicos[0]
            dv.add(ws_semanas["B5"])

    # Configurar semanas
    semanas = sorted([int(s) for s in df_resumen['semana_mes'].unique()])
    num_semanas = len(semanas)
    fila_titulos_semanas = 8
    fila_encabezados = 9
    col_actual = 3

    # Encabezados fijos con estilo moderno
    ws_semanas.cell(row=fila_encabezados, column=1, value="Documento")
    ws_semanas.cell(row=fila_encabezados, column=2, value="Nombre Completo")

    # Obtener el número de mes para calcular rangos
    mes_num = int(df_resumen['mes_num'].iloc[0]) if not df_resumen.empty else datetime.now().month

    for semana in semanas:
        celda_inicio = get_column_letter(col_actual)
        celda_fin = get_column_letter(col_actual + 6)
        ws_semanas.merge_cells(f"{celda_inicio}{fila_titulos_semanas}:{celda_fin}{fila_titulos_semanas}")
        
        # Obtener rango de fechas para la semana
        rango_semana = obtener_rango_semana(año, mes_num, semana)
        
        celda_titulo = ws_semanas.cell(row=fila_titulos_semanas, column=col_actual, value=f"SEMANA {semana}: {rango_semana}")
        celda_titulo.alignment = EstilosModernos.alineacion_centro()
        celda_titulo.font = EstilosModernos.fuente_encabezado()
        celda_titulo.fill = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
        
        # Encabezados de días simplificados
        dias = ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado', 'Total Semanal']
        for i, dia in enumerate(dias):
            celda_dia = ws_semanas.cell(row=fila_encabezados, column=col_actual+i, value=dia)
            celda_dia.alignment = EstilosModernos.alineacion_centro()
            celda_dia.font = EstilosModernos.fuente_encabezado()
            celda_dia.fill = EstilosModernos.fill_encabezado_secundario()
        col_actual += 7

    # ========== APLICAR ESTILOS MODERNOS A ENCABEZADOS SEMANAS ==========
    for col in range(1, ws_semanas.max_column + 1):
        celda = ws_semanas.cell(row=fila_encabezados, column=col)
        celda.fill = EstilosModernos.fill_encabezado_secundario()
        celda.font = EstilosModernos.fuente_encabezado()
        celda.alignment = EstilosModernos.alineacion_centro()
        celda.border = EstilosModernos.borde_destacado()

    # ========== HOJA RESUMEN DIARIO - FORMATO MODERNO ==========
    # Título principal
    ws_resumen.merge_cells('A1:I1')
    titulo_resumen = ws_resumen.cell(row=1, column=1, value="DETALLE DIARIO DE ASISTENCIA")
    titulo_resumen.font = EstilosModernos.fuente_titulo()
    titulo_resumen.fill = EstilosModernos.fill_encabezado_principal()
    titulo_resumen.alignment = EstilosModernos.alineacion_centro()

    # Encabezados específicos para Resumen Diario simplificados
    encabezados_resumen = ['ID', 'Nombre', 'Apellido', 'Fecha', 'Entrada', 'Salida', 'Horas Trabajadas', 'Horas Descanso', 'Horas Netas']
    
    # Escribir encabezados con estilo moderno
    for col_idx, col_name in enumerate(encabezados_resumen, 1):
        celda = ws_resumen.cell(row=2, column=col_idx, value=col_name)
        celda.fill = EstilosModernos.fill_encabezado_secundario()
        celda.font = EstilosModernos.fuente_encabezado()
        celda.alignment = EstilosModernos.alineacion_centro()
        celda.border = EstilosModernos.borde_destacado()

    # Escribir datos
    for row_idx, row in enumerate(df_resumen[['ID', 'Nombre', 'Apellido', 'Fecha', 'Entrada', 'Salida', 'HorasTrabajadas', 'HorasDescanso', 'HorasNetas']].itertuples(index=False), 3):
        for col_idx, val in enumerate(row, 1):
            celda = ws_resumen.cell(row=row_idx, column=col_idx, value=val)
            celda.alignment = EstilosModernos.alineacion_centro()
            celda.font = EstilosModernos.fuente_normal()
            
            # Aplicar estilo de fila alternado
            if row_idx % 2 == 0:
                celda.fill = EstilosModernos.fill_fila_par()

    # ========== HOJA REGISTROS BRUTOS - FORMATO MODERNO ==========
    # Título principal
    ws_brutos.merge_cells(f'A1:{get_column_letter(len(df_raw.columns))}1')
    titulo_brutos = ws_brutos.cell(row=1, column=1, value="REGISTROS BRUTOS DE ASISTENCIA")
    titulo_brutos.font = EstilosModernos.fuente_titulo()
    titulo_brutos.fill = EstilosModernos.fill_encabezado_principal()
    titulo_brutos.alignment = EstilosModernos.alineacion_centro()

    # Escribir encabezados
    for col_idx, col_name in enumerate(df_raw.columns, 1):
        celda = ws_brutos.cell(row=2, column=col_idx, value=col_name)
        celda.fill = EstilosModernos.fill_encabezado_secundario()
        celda.font = EstilosModernos.fuente_encabezado()
        celda.alignment = EstilosModernos.alineacion_centro()
        celda.border = EstilosModernos.borde_destacado()

    # Escribir datos
    for row_idx, row in enumerate(df_raw.itertuples(index=False), 3):
        for col_idx, val in enumerate(row, 1):
            celda = ws_brutos.cell(row=row_idx, column=col_idx, value=val)
            celda.alignment = EstilosModernos.alineacion_centro()
            celda.font = EstilosModernos.fuente_normal()
            
            # Aplicar estilo de fila alternado
            if row_idx % 2 == 0:
                celda.fill = EstilosModernos.fill_fila_par()

    # ========== PROCESAR PERMISOS DE API ==========
    token = autenticar()
    permisos_api = []
    if token:
        permisos_api = obtener_permisos(token)
    
    # Reorganizar permisos por user_id y fecha
    permisos_dict = {}
    for permiso in permisos_api:
        user_id = permiso['user_id']
        start_date = permiso['start_date']
        end_date = permiso['end_date']
        
        # Si el permiso abarca múltiples días, crear una entrada para cada día
        current_date = start_date
        while current_date <= end_date:
            if user_id not in permisos_dict:
                permisos_dict[user_id] = {}
            
            if current_date not in permisos_dict[user_id]:
                permisos_dict[user_id][current_date] = []
            
            # CORRECCIÓN: Cada día de permiso cuenta como 8 horas completas
            duracion_dia = 8 * 3600  # 8 horas en segundos (jornada completa)
            
            permisos_dict[user_id][current_date].append({
                'type': permiso['type'],
                'duration_seconds': duracion_dia,
                'type_full': permiso['type_full']
            })
            
            current_date += timedelta(days=1)

    # ========== CREAR HOJA DE HORARIOS ==========
    if token:
        print("📊 Generando hoja de Horarios con formato moderno...")
        generar_hoja_horarios(wb, df_resumen, token)
        # Eliminar la hoja temporal y mantener la hoja de horarios real
        if 'Horarios_temp' in wb.sheetnames:
            del wb['Horarios_temp']
    else:
        # Si no hay token, eliminar la hoja temporal
        if 'Horarios_temp' in wb.sheetnames:
            del wb['Horarios_temp']

    # ========== APLICAR FORMATO DE PUNTUALIDAD A RESUMEN DIARIO ==========
    if token:
        print("🎨 Aplicando formato de puntualidad a Resumen Diario...")
        aplicar_formato_puntualidad_resumen(ws_resumen, df_resumen, token)

    # ========== LLENAR DATOS SEMANAS CON FORMATO MODERNO ==========
    fila_actual = fila_encabezados + 1
    empleados_unicos = df_resumen[['ID', 'nombre_completo']].drop_duplicates().sort_values(by='nombre_completo')

    for idx, (_, empleado) in enumerate(empleados_unicos.iterrows(), 1):
        id_emp = str(empleado['ID'])
        nombre_comp = empleado['nombre_completo']
        ws_semanas.cell(row=fila_actual, column=1, value=id_emp).alignment = EstilosModernos.alineacion_centro()
        ws_semanas.cell(row=fila_actual, column=2, value=nombre_comp).alignment = EstilosModernos.alineacion_izquierda()
        
        # Aplicar estilo de fila alternado
        if idx % 2 == 0:
            for col in range(1, 3):
                ws_semanas.cell(row=fila_actual, column=col).fill = EstilosModernos.fill_fila_par()
        
        col_actual = 3
        for semana in semanas:
            datos_semana = df_resumen[(df_resumen['ID'].astype(str) == id_emp) & (df_resumen['semana_mes'] == semana)]
            
            # Calcular horas de lunes a viernes
            horas_lunes_viernes = 0
            for dia_str in ['lunes', 'martes', 'miércoles', 'jueves', 'viernes']:
                datos_dia = datos_semana[datos_semana['dia_semana'] == dia_str]
                if not datos_dia.empty:
                    horas_lunes_viernes += datos_dia['horas_netas_segundos'].sum()
            
            total_semanal_netas_con_permiso = 0
            texto_celda_por_dia = {dia: "00:00:00" for dia in ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado']}
            tipo_permiso_por_dia = {dia: "" for dia in ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado']}
            horas_por_dia_con_permiso = {dia: 0 for dia in ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado']}
            
            # Procesar horas de asistencia
            for dia_str in ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado']:
                datos_dia = datos_semana[datos_semana['dia_semana'] == dia_str]
                if not datos_dia.empty:
                    horas_netas_asistencia = datos_dia['horas_netas_segundos'].sum()
                    horas_por_dia_con_permiso[dia_str] = horas_netas_asistencia
                    texto_celda_por_dia[dia_str] = formatear_hora(horas_netas_asistencia)
                    total_semanal_netas_con_permiso += horas_netas_asistencia
            
            # Procesar permisos de la API
            if id_emp in permisos_dict:
                for fecha_permiso, permisos in permisos_dict[id_emp].items():
                    fecha_permiso_dt = pd.to_datetime(fecha_permiso)
                    semana_permiso = calcular_semana_mes(fecha_permiso_dt)
                    
                    if semana_permiso == semana:
                        dia_semana_num = fecha_permiso_dt.weekday()
                        if dia_semana_num < 6:
                            dia_semana_permiso = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'][dia_semana_num]
                            
                            for permiso in permisos:
                                horas_permiso = permiso['duration_seconds']
                                horas_por_dia_con_permiso[dia_semana_permiso] += horas_permiso
                                total_semanal_netas_con_permiso += horas_permiso
                                
                                horas_permiso_formateadas = formatear_hora(horas_permiso)
                                
                                if texto_celda_por_dia[dia_semana_permiso] == "00:00:00":
                                    texto_celda_por_dia[dia_semana_permiso] = f"{horas_permiso_formateadas} {permiso['type']}"
                                else:
                                    texto_celda_por_dia[dia_semana_permiso] = f"{formatear_hora(horas_por_dia_con_permiso[dia_semana_permiso])} {permiso['type']}"
                                
                                tipo_permiso_por_dia[dia_semana_permiso] = permiso['type']
            
            # REGLA MODIFICADA: Si de lunes a viernes completó al menos 42 horas, el sábado se considera completo
            for dia_str in ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado']:
                if dia_str == 'sábado' and horas_lunes_viernes >= 42 * 3600:
                    if texto_celda_por_dia[dia_str] == "00:00:00" and not tipo_permiso_por_dia[dia_str]:
                        texto_celda_por_dia[dia_str] = "Completas"
                        horas_por_dia_con_permiso[dia_str] = 8 * 3600
                        total_semanal_netas_con_permiso += 8 * 3600
                    continue
                
                if (texto_celda_por_dia[dia_str] == "00:00:00" and not tipo_permiso_por_dia[dia_str]):
                    texto_celda_por_dia[dia_str] = "No asistió"
            
            # Escribir datos en Excel con formato moderno
            for i, dia_str in enumerate(['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado']):
                celda = ws_semanas.cell(row=fila_actual, column=col_actual+i, value=texto_celda_por_dia[dia_str])
                celda.alignment = EstilosModernos.alineacion_centro()
                celda.font = EstilosModernos.fuente_normal()
                
                # Aplicar estilo de fila alternado
                if idx % 2 == 0:
                    celda.fill = EstilosModernos.fill_fila_par()
                
                # Colores de estado modernos
                if texto_celda_por_dia[dia_str] == "No asistió":
                    celda.fill = PatternFill(start_color="FFE6E6", end_color="FFE6E6", fill_type="solid")
                elif texto_celda_por_dia[dia_str] == "Completas":
                    celda.fill = PatternFill(start_color="E6F7E6", end_color="E6F7E6", fill_type="solid")
                
                if tipo_permiso_por_dia[dia_str]:
                    if 'LR' in tipo_permiso_por_dia[dia_str] or 'PR' in tipo_permiso_por_dia[dia_str]:
                        celda.fill = PatternFill(start_color="E6F3FF", end_color="E6F3FF", fill_type="solid")
                    elif 'LNR' in tipo_permiso_por_dia[dia_str] or 'PRN' in tipo_permiso_por_dia[dia_str]:
                        celda.fill = PatternFill(start_color="FFF0E6", end_color="FFF0E6", fill_type="solid")
            
            # Total semanal
            total_celda = ws_semanas.cell(row=fila_actual, column=col_actual+6, value=formatear_hora(total_semanal_netas_con_permiso))
            total_celda.alignment = EstilosModernos.alineacion_centro()
            total_celda.font = EstilosModernos.fuente_destacada()
            
            if idx % 2 == 0:
                total_celda.fill = EstilosModernos.fill_fila_par()
            
            # Colores para total semanal modernos
            if 42 * 3600 <= total_semanal_netas_con_permiso <= 44 * 3600:
                total_celda.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
            elif total_semanal_netas_con_permiso > 44 * 3600:
                total_celda.fill = PatternFill(start_color="E6F7E6", end_color="E6F7E6", fill_type="solid")
            
            col_actual += 7
        
        fila_actual += 1

    # ========== APLICAR FORMATO MODERNO A TODAS LAS HOJAS ==========
    aplicar_formato_moderno(ws_semanas, "Semanas")
    aplicar_formato_moderno(ws_resumen, "Resumen Diario")
    aplicar_formato_moderno(ws_brutos, "Registros Brutos")
    
    # Aplicar formato moderno a la hoja de horarios si existe
    if 'Horarios' in wb.sheetnames:
        aplicar_formato_moderno(wb['Horarios'], "Horarios")

    # ========== APLICAR FILTROS MODERNOS ==========
    if fila_encabezados > 0:
        ws_semanas.auto_filter.ref = f"A{fila_encabezados}:{get_column_letter(ws_semanas.max_column)}{fila_encabezados}"
    
    ws_resumen.auto_filter.ref = "A2:I2"
    
    # Filtros para Registros Brutos
    if len(df_raw.columns) > 0:
        ws_brutos.auto_filter.ref = f"A2:{get_column_letter(len(df_raw.columns))}2"

    # ========== CONGELAR PANELES PARA MEJOR NAVEGACIÓN ==========
    ws_semanas.freeze_panes = "A10"  # Congelar encabezados y controles
    ws_resumen.freeze_panes = "A3"   # Congelar título y encabezados
    ws_brutos.freeze_panes = "A3"    # Congelar título y encabezados
    
    # Congelar paneles en horarios si existe
    if 'Horarios' in wb.sheetnames:
        wb['Horarios'].freeze_panes = "A6"

    # ========== REORDENAR HOJAS SEGÚN SOLICITUD ==========
    # Orden deseado: Resumen Semanal, Horarios, Resumen Diario, Registros Brutos
    orden_hojas = ['Resumen Semanal', 'Horarios', 'Resumen Diario', 'Registros Brutos']
    
    # Reordenar las hojas
    for i, nombre_hoja in enumerate(orden_hojas):
        if nombre_hoja in wb.sheetnames:
            # Mover la hoja a la posición deseada
            hoja = wb[nombre_hoja]
            wb._sheets.insert(i, wb._sheets.pop(wb._sheets.index(hoja)))

    # ========== GUARDAR ARCHIVO ==========
    os.makedirs("output_excel", exist_ok=True)
    base_name = os.path.splitext(os.path.basename(input_path))[0]
    fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S")
    excel_name = f"output_excel/Reporte_Asistencia_Moderno_{fecha_actual}.xlsx"
    
    try:
        wb.save(excel_name)
        print(f"✅ Excel moderno generado: {excel_name}")
        