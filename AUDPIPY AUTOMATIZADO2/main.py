import pandas as pd
import tkinter as tk
from tkinter import filedialog
import os
import json
import requests
from datetime import datetime, timedelta
import urllib3
import openpyxl # Importar openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# Desactivar advertencias SSL (opcional)
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# --- Configuración Global ---
BASE_URL = "http://10.0.1.14:8000"
ADMIN_MAIL = "admin@admin.com"
ADMIN_PASSWORD = "Admin3811"
CEDULAS_TXT = "ids.txt"
EXCEL_OUTPUT_DIR = "output_excel"
JSON_OUTPUT_DIR = "output_json"
MIN_HOURS_PER_WEEK_SECONDS = 42 * 3600
MIN_DAYS_PER_WEEK = 5
DAYS_OF_WEEK_TO_CHECK = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado"]
API_TIMEOUT = 15 # segundos

# Crear directorios de salida si no existen
os.makedirs(EXCEL_OUTPUT_DIR, exist_ok=True)
os.makedirs(JSON_OUTPUT_DIR, exist_ok=True)

# --- Funciones de Interfaz de Usuario ---
def seleccionar_archivo():
    """
    Abre un cuadro de diálogo para que el usuario seleccione un archivo Excel.
    """
    root = tk.Tk()
    root.withdraw()  # Oculta la ventana principal de Tkinter
    path = filedialog.askopenfilename(
        title="Seleccione el archivo Excel",
        filetypes=[("Archivos Excel", "*.xls *.xlsx")]
    )
    return path

# --- Estilos Modernos para Excel ---
class EstilosModernos:
    AZUL_PRINCIPAL = "0054A6"
    AZUL_SECUNDARIO = "0078D4"
    VERDE_EXITO = "107C10"
    NARANJA_ALERTA = "D83B01"
    ROJO_CRITICO = "E81123"
    GRIS_CLARO = "F3F2F1"
    GRIS_MEDIO = "E1DFDD"
    BLANCO = "FFFFFF"
    NEGRO = "323130"
    VERDE_SUTIL = "C6E0B4"
    AMARILLO_SUTIL = "FFE699"
    ROJO_SUTIL = "F8CBAD"
    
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
    
    @staticmethod
    def alineacion_centro():
        return Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    @staticmethod
    def alineacion_izquierda():
        return Alignment(horizontal="left", vertical="center", wrap_text=True)
    
    @staticmethod
    def alineacion_derecha():
        return Alignment(horizontal="right", vertical="center", wrap_text=True)
    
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
    
    @staticmethod
    def fill_encabezado_principal():
        return PatternFill(start_color=EstilosModernos.AZUL_PRINCIPAL, end_color=EstilosModernos.AZUL_PRINCIPAL, fill_type="solid")
    
    @staticmethod
    def fill_encabezado_secundario():
        return PatternFill(start_color=EstilosModernos.AZUL_SECUNDARIO, end_color=EstilosModernos.AZUL_SECUNDARIO, fill_type="solid")
    
    @staticmethod
    def fill_fila_par():
        return PatternFill(start_color=EstilosModernos.GRIS_CLARO, end_color=EstilosModernos.GRIS_CLARO, fill_type="solid")
    
    @staticmethod
    def fill_verde():
        return PatternFill(start_color=EstilosModernos.VERDE_EXITO, end_color=EstilosModernos.VERDE_EXITO, fill_type="solid")
    
    @staticmethod
    def fill_naranja():
        return PatternFill(start_color=EstilosModernos.NARANJA_ALERTA, end_color=EstilosModernos.NARANJA_ALERTA, fill_type="solid")
    
    @staticmethod
    def fill_rojo():
        return PatternFill(start_color=EstilosModernos.ROJO_CRITICO, end_color=EstilosModernos.ROJO_CRITICO, fill_type="solid")
    
    @staticmethod
    def fill_verde_sutil():
        return PatternFill(start_color=EstilosModernos.VERDE_SUTIL, end_color=EstilosModernos.VERDE_SUTIL, fill_type="solid")
    
    @staticmethod
    def fill_amarillo_sutil():
        return PatternFill(start_color=EstilosModernos.AMARILLO_SUTIL, end_color=EstilosModernos.AMARILLO_SUTIL, fill_type="solid")
    
    @staticmethod
    def fill_rojo_sutil():
        return PatternFill(start_color=EstilosModernos.ROJO_SUTIL, end_color=EstilosModernos.ROJO_SUTIL, fill_type="solid")

# --- Funciones de Utilidad ---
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

def calcular_semana_mes(fecha):
    """Calcula la semana del mes para una fecha dada."""
    if pd.isna(fecha):
        return 0
    primer_dia = fecha.replace(day=1)
    dia_semana = primer_dia.weekday()
    dias_hasta_sabado = (5 - dia_semana) % 7
    primer_sabado = primer_dia + timedelta(days=dias_hasta_sabado)
    if fecha <= primer_sabado:
        return 1
    else:
        dias_despues_sabado = (fecha - primer_sabado).days
        return 2 + (dias_despues_sabado // 7)

def clasificar_evento(punto):
    """Clasifica un evento como 'Entrada', 'Salida' u 'Otro'."""
    if pd.isna(punto):
        return "Otro"
    if not isinstance(punto, str):
        punto = str(punto)
    p = punto.strip().upper()
    if "ENTRADA" in p or ("ENT" in p and "SAL" not in p):
        return "Entrada"
    if "SALIDA" in p or "SAL" in p:
        return "Salida"
    return "Otro"

def eliminar_eventos_cercanos(df, segundos=5):
    """
    Elimina eventos duplicados o muy cercanos en el tiempo para el mismo ID.
    Se queda con el primer evento si la diferencia es menor o igual a 'segundos'.
    """
    if df.empty or "id" not in df.columns or "tiempo_dt" not in df.columns:
        return df
    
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

def obtener_rango_semana(año, mes_num, semana):
    """Obtiene el rango de fechas (inicio y fin) para una semana específica del mes"""
    año = int(año)
    mes_num = int(mes_num)
    semana = int(semana)
    
    if mes_num < 1 or mes_num > 12:
        return "Rango no disponible"
    
    primer_dia = datetime(año, mes_num, 1)
    dia_semana_primer_dia = primer_dia.weekday()
    dias_hasta_primer_sabado = (5 - dia_semana_primer_dia) % 7
    primer_sabado = primer_dia + timedelta(days=int(dias_hasta_primer_sabado))
    
    if semana == 1:
        inicio_semana = primer_dia
        fin_semana = primer_sabado
    else:
        inicio_semana = primer_sabado + timedelta(days=int((semana-2)*7 + 1))
        fin_semana = primer_sabado + timedelta(days=int((semana-1)*7))
    
    if mes_num == 12:
        ultimo_dia_mes = datetime(año, 12, 31)
    else:
        ultimo_dia_mes = datetime(año, mes_num+1, 1) - timedelta(days=1)
    
    if fin_semana > ultimo_dia_mes:
        fin_semana = ultimo_dia_mes
    
    formato_fecha = "%d/%m"
    inicio_str = inicio_semana.strftime(formato_fecha)
    fin_str = fin_semana.strftime(formato_fecha)
    
    meses_abreviados = {
        1: "ene", 2: "feb", 3: "mar", 4: "abr", 5: "may", 6: "jun",
        7: "jul", 8: "ago", 9: "sep", 10: "oct", 11: "nov", 12: "dic"
    }
    mes_abreviado = meses_abreviados.get(mes_num, "")
    
    return f"{inicio_str} {mes_abreviado} - {fin_str} {mes_abreviado}"

# --- Funciones de API ---
def autenticar():
    url = f"{BASE_URL}/api/auth/login"
    payload = {"mail": ADMIN_MAIL, "password": ADMIN_PASSWORD}
    try:
        r = requests.post(url, json=payload, timeout=API_TIMEOUT, verify=False)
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

def obtener_datos_api_una_vez(token):
    """
    Obtiene todos los horarios y permisos de la API en una sola llamada
    y los preprocesa para un acceso eficiente.
    """
    horarios_por_usuario = {}
    permisos_por_usuario_fecha = {}

    if not token:
        print("⚠️ No hay token de autenticación para obtener datos de la API.")
        return horarios_por_usuario, permisos_por_usuario_fecha

    # Obtener Horarios
    try:
        url_schedules = f"{BASE_URL}/api/schedules"
        r_schedules = requests.get(url_schedules, headers=get_headers(token), timeout=API_TIMEOUT, verify=False)
        if r_schedules.status_code == 200:
            horarios_data = r_schedules.json()
            for horario in horarios_data:
                user_id = str(horario['user']['number_id'])
                horarios_por_usuario[user_id] = horario
            print(f"✅ {len(horarios_data)} horarios obtenidos de la API.")
        else:
            print(f"❌ Error al obtener horarios ({r_schedules.status_code}): {r_schedules.text}")
    except Exception as e:
        print(f"❌ Excepción al obtener horarios: {e}")

    # Obtener Permisos
    try:
        url_permissions = f"{BASE_URL}/api/permissions/my-permissions/"
        r_permissions = requests.get(url_permissions, headers=get_headers(token), timeout=API_TIMEOUT, verify=False)
        if r_permissions.status_code == 200:
            permissions_data = r_permissions.json()
            permisos_lista = []
            if isinstance(permissions_data, dict) and 'allPermissions' in permissions_data:
                permisos_lista = permissions_data['allPermissions']
            elif isinstance(permissions_data, list):
                permisos_lista = permissions_data
            
            for permiso in permisos_lista:
                if permiso.get('status') != 'Aprobado':
                    continue
                
                user_data = permiso.get('user', {})
                number_id = str(user_data.get('number_id', ''))
                if not number_id:
                    continue
                
                start_date_str = permiso.get('start_date_time', '')
                end_date_str = permiso.get('end_date_time', '')
                
                if not start_date_str or not end_date_str:
                    continue
                
                try:
                    start_date = datetime.fromisoformat(start_date_str.replace('Z', '+00:00')).date()
                    end_date = datetime.fromisoformat(end_date_str.replace('Z', '+00:00')).date()
                    
                    current_date = start_date
                    while current_date <= end_date:
                        if number_id not in permisos_por_usuario_fecha:
                            permisos_por_usuario_fecha[number_id] = {}
                        if current_date not in permisos_por_usuario_fecha[number_id]:
                            permisos_por_usuario_fecha[number_id][current_date] = []
                        
                        # Cada día de permiso cuenta como 8 horas completas
                        duracion_dia = 8 * 3600
                        
                        type_permission_data = permiso.get('typePermission', {})
                        permission_type_full = type_permission_data.get('type', 'Permiso')
                        
                        permisos_por_usuario_fecha[number_id][current_date].append({
                            'permission_id': permiso.get('id'),
                            'start_time': start_date_str[11:19] if len(start_date_str) > 19 else "09:00:00",
                            'end_time': end_date_str[11:19] if len(end_date_str) > 19 else "17:00:00",
                            'reason': permiso.get('reason', 'Permiso aprobado'),
                            'type': permission_type_full,
                            'duration_seconds': duracion_dia
                        })
                        current_date += timedelta(days=1)
                except Exception as e:
                    print(f"⚠️ Error procesando fecha de permiso para {number_id}: {e}")
            print(f"✅ {len(permisos_lista)} permisos obtenidos de la API.")
        else:
            print(f"❌ Error al obtener permisos ({r_permissions.status_code}): {r_permissions.text}")
    except Exception as e:
        print(f"❌ Excepción al obtener permisos: {e}")

    return horarios_por_usuario, permisos_por_usuario_fecha

def subir_excel_api(token, file_path):
    url = f"{BASE_URL}/api/attendance-reports/upload-excel"
    try:
        headers = {"Authorization": f"Bearer {token}"}
        current_date = datetime.now()
        year = str(current_date.year)
        month = str(current_date.month).zfill(2)
        data = {"year": year, "month": month}
        
        with open(file_path, 'rb') as f:
            files = {"attendance_excel": (os.path.basename(file_path), f, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')}
            print("🌐 Subiendo archivo a la API...")
            response = requests.post(url, headers=headers, data=data, files=files, timeout=API_TIMEOUT, verify=False)
        
        if response.status_code in [200, 201]:
            print("✅ Archivo subido exitosamente a la API")
            return True
        else:
            print(f"❌ Error al subir a la API: {response.status_code}")
            return False
    except Exception as e:
        print(f"❌ Error inesperado al subir archivo: {e}")
        return False

def enviar_json_api(json_rows, token):
    """
    Envía los registros JSON a la API de manera robusta.
    """
    if not token:
        print("❌ No se pudo autenticar para enviar datos a la API")
        return False
    
    url = f"{BASE_URL}/api/attendance-reports/bulk-create"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    
    print(f"🌐 Procesando {len(json_rows)} registros para envío...")
    
    registros_limpios = []
    for i, registro in enumerate(json_rows):
        registro_limpio = validar_y_limpiar_registro(registro)
        if registro_limpio:
            registros_limpios.append(registro_limpio)
        else:
            print(f"⚠️ Registro {i} descartado por ser inválido")
    
    print(f"📊 Registros válidos después de limpieza: {len(registros_limpios)}")
    
    if not registros_limpios:
        print("❌ No hay registros válidos para enviar")
        return False
    
    lote_size = 10
    exitosos = 0
    total_lotes = (len(registros_limpios) + lote_size - 1) // lote_size
    
    for i in range(0, len(registros_limpios), lote_size):
        lote_numero = (i // lote_size) + 1
        lote = registros_limpios[i:i + lote_size]
        
        print(f"📤 Enviando lote {lote_numero}/{total_lotes} ({len(lote)} registros)...")
        
        try:
            response = requests.post(url, json=lote, headers=headers, timeout=API_TIMEOUT, verify=False)
            
            if response.status_code in [200, 201]:
                exitosos += len(lote)
                print(f"✅ Lote {lote_numero} enviado correctamente")
            else:
                print(f"❌ Error en lote {lote_numero}: {response.status_code}")
                print(f"   Mensaje: {response.text}")
                
                for j, registro in enumerate(lote):
                    try:
                        individual_response = requests.post(url, json=[registro], headers=headers, timeout=API_TIMEOUT, verify=False)
                        if individual_response.status_code in [200, 201]:
                            exitosos += 1
                            print(f"   ✅ Registro {j+1} enviado individualmente")
                        else:
                            print(f"   ❌ Registro {j+1}: {individual_response.status_code} - {individual_response.text}")
                    except Exception as e:
                        print(f"   ❌ Error en registro {j+1}: {e}")
                        
        except requests.exceptions.Timeout:
            print(f"⏰ Timeout en lote {lote_numero}")
        except Exception as e:
            print(f"❌ Error en lote {lote_numero}: {e}")
    
    print(f"📊 Resumen final: {exitosos}/{len(registros_limpios)} registros enviados exitosamente")
    return exitosos >= len(registros_limpios) * 0.8

def validar_y_limpiar_registro(registro):
    """
    Valida y limpia un registro para cumplir con los requisitos de la API.
    Retorna el registro limpio o None si es inválido.
    """
    try:
        registro_limpio = registro.copy()
        
        if not registro_limpio.get("user_id") or registro_limpio["user_id"] == 0:
            return None
        if not registro_limpio.get("attendance_date"):
            return None
        
        campos_hora = ["arrival_time", "assigned_arrival_time", "exit_time", 
                      "assigned_exit_time", "total_worked_hours", "out_of_institution_hours"]
        
        for campo in campos_hora:
            if not registro_limpio.get(campo) or registro_limpio[campo] is None:
                registro_limpio[campo] = "08:00:00" if campo == "total_worked_hours" else "00:00:00"
            
            try:
                partes = registro_limpio[campo].split(":")
                if len(partes) != 3:
                    registro_limpio[campo] = "08:00:00" if campo == "total_worked_hours" else "00:00:00"
                else:
                    int(partes[0]), int(partes[1]), int(partes[2])
            except:
                registro_limpio[campo] = "08:00:00" if campo == "total_worked_hours" else "00:00:00"
        
        if not registro_limpio.get("permissions") or not isinstance(registro_limpio["permissions"], list):
            registro_limpio["permissions"] = []
        
        if registro_limpio["total_worked_hours"] == "00:00:00":
            return None
        
        return registro_limpio
        
    except Exception as e:
        print(f"⚠️ Error validando registro: {e}")
        return None

# --- Funciones de Procesamiento de Datos ---
def cargar_excel(path):
    if not path:
        return pd.DataFrame()
    try:
        df = pd.read_excel(path, header=1)
        df.columns = [str(col).strip().lower().replace(" ", "_").replace("-", "_").replace("+", "_") for col in df.columns]
        print("Columnas detectadas (normalizadas):", df.columns.tolist())
        if 'id' in df.columns:
            df['id'] = df['id'].astype(str).str.replace(r'\.0$', '', regex=True)
        return df
    except Exception as e:
        print(f"❌ Error al cargar el archivo Excel '{path}': {e}")
        return pd.DataFrame()

def cargar_ids_txt(txt_path):
    if not os.path.exists(txt_path):
        print(f"⚠️ Advertencia: El archivo de IDs '{txt_path}' no se encontró.")
        return None
    try:
        with open(txt_path, "r", encoding="utf-8") as f:
            ids = [line.strip().replace('.0', '') for line in f if line.strip()]
        return ids
    except Exception as e:
        print(f"❌ Error al cargar IDs desde '{txt_path}': {e}")
        return None

def filtrar_registros(df, valid_ids):
    if valid_ids is None or len(valid_ids) == 0:
        print("⚠️ No se aplicó filtro por IDs porque la lista está vacía o no existe.")
        return df
    
    id_columns = ['id', 'cedula', 'documento', 'employee_id', 'user_id', 'identificacion']
    id_col = None
    for col in id_columns:
        if col.lower() in [c.lower() for c in df.columns]:
            id_col = col
            break
    
    if not id_col:
        raise KeyError("La columna de ID no existe en el DataFrame para filtrar.")
    
    df[id_col] = df[id_col].astype(str).str.replace(r'\.0$', '', regex=True)
    valid_ids_str = [str(i).replace('.0', '') for i in valid_ids]
    df_filtrado = df[df[id_col].isin(valid_ids_str)].copy()
    df_filtrado = df_filtrado[df_filtrado[id_col] != '1111111112'] # Eliminar ID específico
    
    print(f"✅ Filtrado por ID: {len(df_filtrado)} filas después del filtro.")
    return df_filtrado

def procesar_calculos(df, horarios_api_data, permisos_api_data):
    """
    Procesa los cálculos de asistencia, utilizando los datos de la API pre-cargados.
    """
    df.columns = [str(col).strip().lower().replace(" ", "_").replace("-", "_").replace("+", "_") for col in df.columns]

    posibles_cols_fecha = ["tiempo", "fecha", "hora", "fecha_hora", "timestamp", "fechahora"]
    posibles_cols_evento = ["punto_del_evento", "evento", "punto", "tipo", "event_type", "tipo_evento"]
    posibles_cols_id = ["id", "id_de_evento", "cedula", "documento", "employee_id", "user_id", "identificacion"]
    posibles_cols_nombre = ["nombre", "nombre_de_área", "name", "first_name"]
    posibles_cols_apellido = ["apellido", "last_name", "surname"]

    col_fecha = next((col for col in posibles_cols_fecha if col in df.columns), None)
    if not col_fecha:
        for col in df.columns:
            try:
                pd.to_datetime(df[col].head(5), errors='raise')
                col_fecha = col
                break
            except: pass
    if not col_fecha:
        raise KeyError(f"No se encontró una columna de tiempo válida. Columnas: {list(df.columns)}")

    df = df.rename(columns={col_fecha: "tiempo_dt"})
    df["tiempo_dt"] = pd.to_datetime(df["tiempo_dt"], errors="coerce")
    df = df.dropna(subset=["tiempo_dt"])
    if df.empty:
        raise ValueError("No hay registros con fecha/hora válida después de la conversión.")

    col_evento = next((col for col in posibles_cols_evento if col in df.columns), None)
    df = df.rename(columns={col_evento: "punto_evento"}) if col_evento else df.assign(punto_evento="Entrada")
    df["eventotipo"] = df["punto_evento"].apply(clasificar_evento)

    col_id = next((col for col in posibles_cols_id if col in df.columns), None)
    if not col_id:
        raise KeyError("No se encontró columna de ID en el archivo.")
    df = df.rename(columns={col_id: "id"})
    df['id'] = df['id'].astype(str)

    col_nombre = next((col for col in posibles_cols_nombre if col in df.columns), None)
    df = df.rename(columns={col_nombre: "nombre"}) if col_nombre else df.assign(nombre="")

    col_apellido = next((col for col in posibles_cols_apellido if col in df.columns), None)
    df = df.rename(columns={col_apellido: "apellido"}) if col_apellido else df.assign(apellido="")

    df["fecha"] = df["tiempo_dt"].dt.date
    df["semana_del_mes"] = df["tiempo_dt"].apply(calcular_semana_mes)

    df = eliminar_eventos_cercanos(df, segundos=5)

    registros = []
    json_registros = []

    group_cols = ["id", "nombre", "apellido", "fecha"]
    for (uid, nombre, apellido, fecha), grupo in df.groupby(group_cols, sort=False):
        grupo = grupo.sort_values("tiempo_dt")
        entradas = grupo[grupo["eventotipo"] == "Entrada"]["tiempo_dt"]
        salidas = grupo[grupo["eventotipo"] == "Salida"]["tiempo_dt"]

        entrada_principal = entradas.iloc[0] if not entradas.empty else None
        salida_principal = salidas.iloc[-1] if not salidas.empty else None

        total_segundos_bruto = 0
        if entrada_principal and salida_principal:
            if entrada_principal.date() == salida_principal.date() == fecha:
                if salida_principal > entrada_principal:
                    total_segundos_bruto = (salida_principal - entrada_principal).total_seconds()
                else:
                    print(f"⚠️ Advertencia: Salida anterior a entrada para {uid} el {fecha}")
            else:
                if entrada_principal.date() == fecha:
                    medianoche = datetime.combine(fecha, datetime.max.time()).replace(hour=23, minute=59, second=59)
                    total_segundos_bruto = (medianoche - entrada_principal).total_seconds()
                elif salida_principal.date() == fecha:
                    medianoche = datetime.combine(fecha, datetime.min.time())
                    total_segundos_bruto = (salida_principal - medianoche).total_seconds()
                else:
                    total_segundos_bruto = 24 * 3600

        out_sec = 0
        eventos_filtrados = [(t, e) for t, e in zip(grupo["tiempo_dt"], grupo["eventotipo"]) if e in ["Entrada", "Salida"] and t.date() == fecha]
        
        for i in range(len(eventos_filtrados) - 1):
            tiempo_actual, tipo_actual = eventos_filtrados[i]
            tiempo_siguiente, tipo_siguiente = eventos_filtrados[i + 1]
            
            if tipo_actual == "Salida" and tipo_siguiente == "Entrada":
                delta = (tiempo_siguiente - tiempo_actual).total_seconds()
                if 300 <= delta <= 4 * 3600:
                    out_sec += delta
                elif delta > 4 * 3600:
                    print(f"⚠️ Descanso muy largo ({delta/3600:.2f}h) para {uid} el {fecha}")

        worked_sec = max(0, total_segundos_bruto - out_sec) if total_segundos_bruto > 0 else 0
        if worked_sec > 12 * 3600:
            print(f"🚨 CORRECCIÓN: Más de 12 horas para {uid} el {fecha}: {worked_sec/3600:.2f}h -> ajustando a 8h")
            worked_sec = 8 * 3600
        worked_sec = min(worked_sec, 12 * 3600)
        net_sec = worked_sec

        # Obtener horarios asignados del diccionario pre-cargado
        assigned_arrival, assigned_exit = "08:00:00", "17:00:00"
        if uid in horarios_api_data:
            horario_user = horarios_api_data[uid]
            dia_semana_key = fecha.strftime('%A').lower()
            dias_map = {'monday': 'monday', 'tuesday': 'tuesday', 'wednesday': 'wednesday',
                        'thursday': 'thursday', 'friday': 'friday', 'saturday': 'saturday'}
            
            dia_key = dias_map.get(dia_semana_key)
            if dia_key:
                assigned_arrival = horario_user.get(f'{dia_key}_start') or assigned_arrival
                assigned_exit = horario_user.get(f'{dia_key}_end') or assigned_exit

        # Obtener permisos del diccionario pre-cargado
        permisos_dia = permisos_api_data.get(uid, {}).get(fecha, [])

        registros.append({
            "ID": uid,
            "Nombre": nombre,
            "Apellido": apellido,
            "Fecha": fecha,
            "Entrada": entrada_principal.strftime("%H:%M:%S") if entrada_principal else "",
            "Salida": salida_principal.strftime("%H:%M:%S") if salida_principal else "",
            "HorasTrabajadas": segundos_a_hhmmss(worked_sec),
            "HorasDescanso": segundos_a_hhmmss(out_sec),
            "HorasNetas": segundos_a_hhmmss(net_sec)
        })

        if entrada_principal and salida_principal and worked_sec > 0:
            horas_trabajadas_decimal = worked_sec / 3600
            if 0.016 <= horas_trabajadas_decimal <= 12.0:
                json_record = {
                    "user_id": int(uid.replace('.0', '')) if uid.replace('.0', '').replace('.', '').isdigit() else 0,
                    "attendance_date": str(fecha),
                    "arrival_time": entrada_principal.strftime("%H:%M:%S"),
                    "assigned_arrival_time": assigned_arrival,
                    "exit_time": salida_principal.strftime("%H:%M:%S"),
                    "assigned_exit_time": assigned_exit,
                    "total_worked_hours": segundos_a_hhmmss(worked_sec),
                    "out_of_institution_hours": segundos_a_hhmmss(out_sec) if out_sec > 0 else "00:00:00",
                    "permissions": permisos_dia
                }
                json_registros.append(json_record)
            else:
                print(f"⚠️ Registro descartado: Horas trabajadas fuera de rango ({horas_trabajadas_decimal:.2f}h) para {uid} el {fecha}")

    df_resumen = pd.DataFrame(registros)
    if not df_resumen.empty:
        df_resumen["Fecha"] = pd.to_datetime(df_resumen["Fecha"])
        df_resumen = df_resumen.sort_values(by=["Apellido", "ID", "Fecha"])

    print(f"📊 Registros válidos para API: {len(json_registros)}")
    return df, df_resumen, json_registros

def construir_tabla_semanal(df_resumen, permisos_api_data):
    if df_resumen.empty:
        return pd.DataFrame([["No hay datos disponibles para el informe semanal."]])

    df_resumen["Fecha"] = pd.to_datetime(df_resumen["Fecha"])
    df_resumen["Mes"] = df_resumen["Fecha"].dt.month_name(locale="es_ES")
    df_resumen["Año"] = df_resumen["Fecha"].dt.year
    df_resumen["Semana_del_Mes"] = df_resumen["Fecha"].apply(calcular_semana_mes)
    df_resumen["Dia_Semana_Nombre"] = df_resumen["Fecha"].dt.day_name(locale="es_ES")

    tabla_semanal_data = []

    for (uid, nombre, apellido), grupo_empleado in df_resumen.groupby(["ID", "Nombre", "Apellido"], sort=False):
        tabla_semanal_data.append([f"Empleado: {nombre} {apellido} (ID: {uid})"])
        tabla_semanal_data.append([])

        for (año, mes_nombre, semana_num), grupo_semana in grupo_empleado.groupby(["Año", "Mes", "Semana_del_Mes"], sort=False):
            min_date_week = grupo_semana["Fecha"].min()
            max_date_week = grupo_semana["Fecha"].max()

            tabla_semanal_data.append([f"Año: {año}, Mes: {mes_nombre}, Semana: {semana_num} ({min_date_week.strftime('%d/%m')} - {max_date_week.strftime('%d/%m')})"])
            headers_semana = ["Día", "Entrada", "Salida", "Horas Trabajadas", "Horas Descanso", "Horas Netas", "Alerta Día"]
            tabla_semanal_data.append(headers_semana)

            total_semana_sec = 0
            dias_presentes_semana = set()
            horas_lunes_a_viernes_sec = 0

            texto_celda_por_dia = {dia: "00:00:00" for dia in ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado']}
            tipo_permiso_por_dia = {dia: "" for dia in ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado']}
            horas_por_dia_con_permiso = {dia: 0 for dia in ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado']}

            for _, row in grupo_semana.iterrows():
                dia_nombre = row["Dia_Semana_Nombre"]
                horas_netas_asistencia = hhmmss_a_segundos(row["HorasNetas"])
                
                if dia_nombre in DAYS_OF_WEEK_TO_CHECK:
                    dias_presentes_semana.add(dia_nombre)
                    horas_por_dia_con_permiso[dia_nombre] += horas_netas_asistencia
                    texto_celda_por_dia[dia_nombre] = segundos_a_hhmmss(horas_por_dia_con_permiso[dia_nombre])
                    
                    if dia_nombre in ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes"]:
                        horas_lunes_a_viernes_sec += horas_netas_asistencia

            # Integrar permisos
            for dia_dt in pd.date_range(start=min_date_week, end=max_date_week):
                dia_nombre = dia_dt.strftime('%A')
                if dia_nombre in DAYS_OF_WEEK_TO_CHECK:
                    permisos_en_dia = permisos_api_data.get(uid, {}).get(dia_dt.date(), [])
                    for permiso in permisos_en_dia:
                        horas_permiso = permiso['duration_seconds']
                        horas_por_dia_con_permiso[dia_nombre] += horas_permiso
                        
                        if texto_celda_por_dia[dia_nombre] == "00:00:00":
                            texto_celda_por_dia[dia_nombre] = f"{segundos_a_hhmmss(horas_permiso)} {permiso['type']}"
                        else:
                            texto_celda_por_dia[dia_nombre] = f"{segundos_a_hhmmss(horas_por_dia_con_permiso[dia_nombre])} {permiso['type']}"
                        tipo_permiso_por_dia[dia_nombre] = permiso['type']
            
            # Calcular total semanal después de integrar asistencia y permisos
            total_semana_sec = sum(horas_por_dia_con_permiso.values())

            # Regla de sábado completo
            if "Sábado" not in dias_presentes_semana and horas_lunes_a_viernes_sec >= 42 * 3600:
                if texto_celda_por_dia["Sábado"] == "00:00:00" and not tipo_permiso_por_dia["Sábado"]:
                    texto_celda_por_dia["Sábado"] = "Completas"
                    horas_por_dia_con_permiso["Sábado"] = 8 * 3600
                    total_semana_sec += 8 * 3600
                    dias_presentes_semana.add("Sábado")
            
            # Marcar días sin asistencia ni permiso
            for dia_str in ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado']:
                if texto_celda_por_dia[dia_str] == "00:00:00" and not tipo_permiso_por_dia[dia_str]:
                    texto_celda_por_dia[dia_str] = "No asistió"

            for dia_str in ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado']:
                alerta_dia = ""
                if horas_por_dia_con_permiso[dia_str] > 0 and horas_por_dia_con_permiso[dia_str] < 8 * 3600:
                    alerta_dia = "⚠️ Menos de 8h"
                
                # Buscar la fila original para Entrada/Salida/HorasTrabajadas/HorasDescanso
                original_row = grupo_semana[grupo_semana["Dia_Semana_Nombre"] == dia_str]
                entrada_val = original_row["Entrada"].iloc[0] if not original_row.empty else ""
                salida_val = original_row["Salida"].iloc[0] if not original_row.empty else ""
                horas_trabajadas_val = original_row["HorasTrabajadas"].iloc[0] if not original_row.empty else "00:00:00"
                horas_descanso_val = original_row["HorasDescanso"].iloc[0] if not original_row.empty else "00:00:00"

                tabla_semanal_data.append([
                    dia_str,
                    entrada_val,
                    salida_val,
                    horas_trabajadas_val,
                    horas_descanso_val,
                    texto_celda_por_dia[dia_str], # Horas Netas (con permiso si aplica)
                    alerta_dia
                ])
            
            alerta_semana = ""
            if total_semana_sec < MIN_HOURS_PER_WEEK_SECONDS:
                alerta_semana = f"⚠️ Total semana: {segundos_a_hhmmss(total_semana_sec)} < {MIN_HOURS_PER_WEEK_SECONDS / 3600}h requeridas"
            elif len(dias_presentes_semana) < MIN_DAYS_PER_WEEK:
                alerta_semana = f"⚠️ Días trabajados: {len(dias_presentes_semana)} < {MIN_DAYS_PER_WEEK} requeridos"

            tabla_semanal_data.append([f"Total Semana: {segundos_a_hhmmss(total_semana_sec)}", "", "", "", "", alerta_semana, ""])
            tabla_semanal_data.append([])

    return pd.DataFrame(tabla_semanal_data)

def analizar_puntualidad(df_resumen, horarios_api_data):
    """Analiza la puntualidad comparando con los horarios programados"""
    resultados_puntualidad = []
    
    for _, registro in df_resumen.iterrows():
        user_id = str(registro['ID'])
        fecha = registro['Fecha']
        
        hora_entrada_programada, hora_salida_programada = "08:00:00", "17:00:00"
        if user_id in horarios_api_data:
            horario = horarios_api_data[user_id]
            dia_semana = fecha.strftime('%A').lower()
            dias_map = {'monday': 'monday', 'tuesday': 'tuesday', 'wednesday': 'wednesday',
                        'thursday': 'thursday', 'friday': 'friday', 'saturday': 'saturday'}
            
            dia_key = dias_map.get(dia_semana)
            if dia_key:
                assigned_start = horario.get(f'{dia_key}_start')
                assigned_end = horario.get(f'{dia_key}_end')
                hora_entrada_programada = assigned_start if assigned_start else hora_entrada_programada
                hora_salida_programada = assigned_end if assigned_end else hora_salida_programada
        
        hora_entrada_real = registro['Entrada']
        hora_salida_real = registro['Salida']
        
        diferencia_entrada = 0
        color_entrada = "amarillo"
        if hora_entrada_real and hora_entrada_programada:
            try:
                hora_programada_entrada = datetime.strptime(hora_entrada_programada, '%H:%M:%S')
                hora_real_entrada = datetime.strptime(hora_entrada_real, '%H:%M:%S')
                diferencia_entrada = (hora_real_entrada - hora_programada_entrada).total_seconds() / 60
                if diferencia_entrada <= -5: color_entrada = "verde"
                elif diferencia_entrada <= 5: color_entrada = "amarillo" 
                else: color_entrada = "rojo"
            except Exception as e:
                print(f"⚠️ Error procesando horario de entrada para {user_id}: {e}")
        
        diferencia_salida = 0
        color_salida = "amarillo"
        if hora_salida_real and hora_salida_programada:
            try:
                hora_programada_salida = datetime.strptime(hora_salida_programada, '%H:%M:%S')
                hora_real_salida = datetime.strptime(hora_salida_real, '%H:%M:%S')
                diferencia_salida = (hora_real_salida - hora_programada_salida).total_seconds() / 60
                if diferencia_salida >= 5: color_salida = "verde"
                elif diferencia_salida >= -5: color_salida = "amarillo" 
                else: color_salida = "rojo"
            except Exception as e:
                print(f"⚠️ Error procesando horario de salida para {user_id}: {e}")
        
        resultados_puntualidad.append({
            'user_id': user_id, 'nombre': registro['Nombre'], 'apellido': registro['Apellido'],
            'fecha': fecha, 'dia_semana': fecha.strftime('%A').capitalize(),
            'hora_entrada_programada': hora_entrada_programada, 'hora_entrada_real': hora_entrada_real,
            'diferencia_entrada_minutos': diferencia_entrada, 'color_entrada': color_entrada,
            'hora_salida_programada': hora_salida_programada, 'hora_salida_real': hora_salida_real,
            'diferencia_salida_minutos': diferencia_salida, 'color_salida': color_salida
        })
    
    return resultados_puntualidad

def crear_top5_llegadas_tempranas(resultados_puntualidad):
    if not resultados_puntualidad: return []
    
    usuarios_dias_temprano = {}
    for resultado in resultados_puntualidad:
        user_id = resultado['user_id']
        usuarios_dias_temprano.setdefault(user_id, {'nombre': resultado['nombre'], 'apellido': resultado['apellido'], 'dias_temprano': 0, 'total_dias': 0})
        usuarios_dias_temprano[user_id]['total_dias'] += 1
        if resultado['color_entrada'] == 'verde':
            usuarios_dias_temprano[user_id]['dias_temprano'] += 1
    
    usuarios_ranking = []
    for user_id, data in usuarios_dias_temprano.items():
        porcentaje_temprano = (data['dias_temprano'] / data['total_dias']) * 100 if data['total_dias'] > 0 else 0
        usuarios_ranking.append({
            'user_id': user_id, 'nombre': data['nombre'], 'apellido': data['apellido'],
            'dias_temprano': data['dias_temprano'], 'total_dias': data['total_dias'],
            'porcentaje_temprano': porcentaje_temprano,
            'color': 'verde' if porcentaje_temprano >= 80 else 'amarillo' if porcentaje_temprano >= 60 else 'rojo'
        })
    
    usuarios_ranking.sort(key=lambda x: x['dias_temprano'], reverse=True)
    return usuarios_ranking[:5]

def crear_lista_completa_puntualidad(resultados_puntualidad):
    if not resultados_puntualidad: return []
    
    usuarios_puntualidad = {}
    for resultado in resultados_puntualidad:
        user_id = resultado['user_id']
        usuarios_puntualidad.setdefault(user_id, {'nombre': resultado['nombre'], 'apellido': resultado['apellido'], 'dias_temprano': 0, 'dias_a_tiempo': 0, 'dias_tarde': 0, 'total_dias': 0})
        usuarios_puntualidad[user_id]['total_dias'] += 1
        if resultado['color_entrada'] == 'verde': usuarios_puntualidad[user_id]['dias_temprano'] += 1
        elif resultado['color_entrada'] == 'amarillo': usuarios_puntualidad[user_id]['dias_a_tiempo'] += 1
        else: usuarios_puntualidad[user_id]['dias_tarde'] += 1
    
    usuarios_estadisticas = []
    for user_id, data in usuarios_puntualidad.items():
        if data['total_dias'] > 0:
            porcentaje_temprano = (data['dias_temprano'] / data['total_dias']) * 100
            porcentaje_a_tiempo = (data['dias_a_tiempo'] / data['total_dias']) * 100
            porcentaje_tarde = (data['dias_tarde'] / data['total_dias']) * 100
        else:
            porcentaje_temprano = porcentaje_a_tiempo = porcentaje_tarde = 0
        
        if porcentaje_temprano >= 80: color_general = 'verde'
        elif porcentaje_temprano >= 60 or porcentaje_a_tiempo >= 80: color_general = 'amarillo'
        else: color_general = 'rojo'
        
        usuarios_estadisticas.append({
            'user_id': user_id, 'nombre': data['nombre'], 'apellido': data['apellido'],
            'dias_temprano': data['dias_temprano'], 'dias_a_tiempo': data['dias_a_tiempo'],
            'dias_tarde': data['dias_tarde'], 'total_dias': data['total_dias'],
            'porcentaje_temprano': porcentaje_temprano, 'porcentaje_a_tiempo': porcentaje_a_tiempo,
            'porcentaje_tarde': porcentaje_tarde, 'color': color_general
        })
    
    usuarios_estadisticas.sort(key=lambda x: x['porcentaje_temprano'], reverse=True)
    return usuarios_estadisticas

# --- Funciones de Generación de Excel ---
def aplicar_formato_moderno_hoja(ws, tipo_hoja):
    """Aplica formato moderno consistente a toda la hoja"""
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                cell.border = EstilosModernos.borde_sutil()
                cell.alignment = EstilosModernos.alineacion_centro()
    
    if tipo_hoja == "Resumen Semanal":
        anchos = {'A': 12, 'B': 30}
        for col, width in anchos.items():
            ws.column_dimensions[col].width = width
        for col in range(3, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 15
    
    elif tipo_hoja == "Resumen Diario":
        anchos = {'A': 10, 'B': 20, 'C': 20, 'D': 12, 'E': 10, 'F': 10, 'G': 12, 'H': 12, 'I': 12}
        for col, width in anchos.items():
            if col in ws.column_dimensions:
                ws.column_dimensions[col].width = width
    
    elif tipo_hoja == "Registros Brutos":
        for col in range(1, ws.max_column + 1):
            max_length = 0
            col_letter = get_column_letter(col)
            for cell in ws[col_letter]:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            adjusted_width = min(max_length + 2, 25)
            ws.column_dimensions[col_letter].width = adjusted_width
    
    elif tipo_hoja == "Horarios":
        for col in range(1, ws.max_column + 1):
            if col in [1, 6, 7]: ws.column_dimensions[get_column_letter(col)].width = 12
            elif col in [3, 4]: ws.column_dimensions[get_column_letter(col)].width = 20
            elif col == 2: ws.column_dimensions[get_column_letter(col)].width = 15
            elif col == 5: ws.column_dimensions[get_column_letter(col)].width = 18
            elif col == 8: ws.column_dimensions[get_column_letter(col)].width = 15

def generar_hoja_horarios(wb, df_resumen, horarios_api_data):
    """Genera la hoja de horarios con top 5 y lista completa - FORMATO MODERNO"""
    try:
        resultados_puntualidad = analizar_puntualidad(df_resumen, horarios_api_data)
        if not resultados_puntualidad:
            print("⚠️ No hay datos de puntualidad para generar la hoja Horarios")
            return
        
        top5_llegadas_tempranas = crear_top5_llegadas_tempranas(resultados_puntualidad)
        lista_completa = crear_lista_completa_puntualidad(resultados_puntualidad)
        
        ws_horarios = wb.create_sheet("Horarios")
        
        # TOP 5 LLEGADAS TEMPRANAS
        ws_horarios.merge_cells('A1:G1')
        titulo = ws_horarios.cell(row=1, column=1, value="TOP 5 - EMPLEADOS CON MÁS DÍAS DE LLEGADA TEMPRANA")
        titulo.font = EstilosModernos.fuente_titulo()
        titulo.fill = EstilosModernos.fill_encabezado_principal()
        titulo.alignment = EstilosModernos.alineacion_centro()
        
        ws_horarios.merge_cells('A2:G2')
        subtitulo = ws_horarios.cell(row=2, column=1, value="Empleados con mayor cantidad de días llegando 5+ minutos antes de su horario programado")
        subtitulo.font = EstilosModernos.fuente_subtitulo()
        subtitulo.fill = EstilosModernos.fill_encabezado_secundario()
        subtitulo.alignment = EstilosModernos.alineacion_centro()
        
        ws_horarios.merge_cells('A3:G3')
        info_periodo = ws_horarios.cell(row=3, column=1, value=f"Período analizado: {df_resumen['Fecha'].min().strftime('%d/%m/%Y')} - {df_resumen['Fecha'].max().strftime('%d/%m/%Y')}")
        info_periodo.font = Font(bold=True, size=10, color=EstilosModernos.AZUL_PRINCIPAL, name='Arial')
        info_periodo.alignment = EstilosModernos.alineacion_centro()
        info_periodo.fill = PatternFill(start_color="E6F3FF", end_color="E6F3FF", fill_type="solid")
        
        fila_encabezados_top5 = 5
        encabezados_top5 = ["#", "Documento", "Nombre", "Apellido", "Días que Llegó Temprano", "Días Analizados", "Estado"]
        for col, encabezado in enumerate(encabezados_top5, 1):
            celda = ws_horarios.cell(row=fila_encabezados_top5, column=col, value=encabezado)
            celda.font = EstilosModernos.fuente_encabezado()
            celda.fill = EstilosModernos.fill_encabezado_secundario()
            celda.alignment = EstilosModernos.alineacion_centro()
            celda.border = EstilosModernos.borde_destacado()
        
        fila_actual = fila_encabezados_top5 + 1
        for i, empleado in enumerate(top5_llegadas_tempranas, 1):
            estado = "Excelente" if empleado['color'] == 'verde' else "Bueno" if empleado['color'] == 'amarillo' else "A mejorar"
            color_fondo = EstilosModernos.VERDE_EXITO if empleado['color'] == 'verde' else EstilosModernos.NARANJA_ALERTA if empleado['color'] == 'amarillo' else EstilosModernos.ROJO_CRITICO
            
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
            
            if fila_actual % 2 == 0:
                for col in range(1, 8):
                    ws_horarios.cell(row=fila_actual, column=col).fill = EstilosModernos.fill_fila_par()
            fila_actual += 1
        
        # LISTA COMPLETA DE EMPLEADOS
        fila_separacion = fila_actual + 3
        ws_horarios.merge_cells(f'A{fila_separacion}:H{fila_separacion}')
        titulo_lista = ws_horarios.cell(row=fila_separacion, column=1, value="LISTA COMPLETA - PUNTUALIDAD GENERAL")
        titulo_lista.font = EstilosModernos.fuente_titulo()
        titulo_lista.fill = EstilosModernos.fill_encabezado_principal()
        titulo_lista.alignment = EstilosModernos.alineacion_centro()
        
        ws_horarios.merge_cells(f'A{fila_separacion+1}:H{fila_separacion+1}')
        info_resumen = ws_horarios.cell(row=fila_separacion+1, column=1, value=f"Total de empleados analizados: {len(lista_completa)} | Período: {df_resumen['Fecha'].min().strftime('%d/%m/%Y')} - {df_resumen['Fecha'].max().strftime('%d/%m/%Y')}")
        info_resumen.font = Font(bold=True, size=10, color=EstilosModernos.AZUL_PRINCIPAL, name='Arial')
        info_resumen.alignment = EstilosModernos.alineacion_centro()
        info_resumen.fill = PatternFill(start_color="E6F3FF", end_color="E6F3FF", fill_type="solid")
        
        fila_encabezados_lista = fila_separacion + 2
        encabezados_lista = ["#", "Documento", "Nombre", "Apellido", "Días Temprano", "Días a Tiempo", "Días Tarde", "Estado"]
        for col, encabezado in enumerate(encabezados_lista, 1):
            celda = ws_horarios.cell(row=fila_encabezados_lista, column=col, value=encabezado)
            celda.font = EstilosModernos.fuente_encabezado()
            celda.fill = EstilosModernos.fill_encabezado_secundario()
            celda.alignment = EstilosModernos.alineacion_centro()
            celda.border = EstilosModernos.borde_destacado()
        
        fila_actual_lista = fila_encabezados_lista + 1
        for i, empleado in enumerate(lista_completa, 1):
            estado = "Excelente" if empleado['color'] == 'verde' else "Bueno" if empleado['color'] == 'amarillo' else "A mejorar"
            color_fondo = EstilosModernos.VERDE_EXITO if empleado['color'] == 'verde' else EstilosModernos.NARANJA_ALERTA if empleado['color'] == 'amarillo' else EstilosModernos.ROJO_CRITICO
            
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
            
            if fila_actual_lista % 2 == 0:
                for col in range(1, 9):
                    ws_horarios.cell(row=fila_actual_lista, column=col).fill = EstilosModernos.fill_fila_par()
            fila_actual_lista += 1
        
        for fila in range(5, fila_actual):
            for col in range(1, 8):
                ws_horarios.cell(row=fila, column=col).border = EstilosModernos.borde_sutil()
        for fila in range(fila_encabezados_lista, fila_actual_lista):
            for col in range(1, 9):
                ws_horarios.cell(row=fila, column=col).border = EstilosModernos.borde_sutil()
        
        print("✅ Hoja 'Horarios' generada exitosamente con formato moderno")
        
    except Exception as e:
        print(f"❌ Error al generar hoja de horarios: {e}")

def aplicar_formato_puntualidad_resumen(ws_resumen, df_resumen, horarios_api_data):
    """Aplica formato de colores a las horas de ingreso y salida en Resumen Diario"""
    try:
        resultados_puntualidad = analizar_puntualidad(df_resumen, horarios_api_data)
        if not resultados_puntualidad:
            print("⚠️ No hay datos de puntualidad para aplicar formato")
            return
        
        puntualidad_dict = {f"{r['user_id']}_{r['fecha'].strftime('%Y-%m-%d')}": r for r in resultados_puntualidad}
        
        celdas_coloreadas = 0
        for fila in range(3, len(df_resumen) + 3):
            user_id = str(ws_resumen.cell(row=fila, column=1).value)
            fecha_celda = ws_resumen.cell(row=fila, column=4).value
            
            if user_id and fecha_celda:
                fecha_str = pd.to_datetime(fecha_celda).strftime('%Y-%m-%d') if isinstance(fecha_celda, datetime) else pd.to_datetime(fecha_celda, errors='coerce').strftime('%Y-%m-%d')
                key = f"{user_id}_{fecha_str}"
                
                if key in puntualidad_dict:
                    resultado = puntualidad_dict[key]
                    
                    celda_entrada = ws_resumen.cell(row=fila, column=5)
                    if resultado['color_entrada'] == 'verde': celda_entrada.fill = EstilosModernos.fill_verde_sutil()
                    elif resultado['color_entrada'] == 'amarillo': celda_entrada.fill = EstilosModernos.fill_amarillo_sutil()
                    else: celda_entrada.fill = EstilosModernos.fill_rojo_sutil()
                    celdas_coloreadas += 1
                    
                    celda_salida = ws_resumen.cell(row=fila, column=6)
                    if resultado['color_salida'] == 'verde': celda_salida.fill = EstilosModernos.fill_verde_sutil()
                    elif resultado['color_salida'] == 'amarillo': celda_salida.fill = EstilosModernos.fill_amarillo_sutil()
                    else: celda_salida.fill = EstilosModernos.fill_rojo_sutil()
                    celdas_coloreadas += 1
        
        print(f"✅ Formato de puntualidad aplicado en Resumen Diario ({celdas_coloreadas} celdas coloreadas)")
        
    except Exception as e:
        print(f"❌ Error al aplicar formato de puntualidad: {e}")

def generar_excel_personalizado(df_raw, df_resumen, json_rows, input_path, valid_ids, horarios_api_data, permisos_api_data):
    df_resumen['ID'] = df_resumen['ID'].astype(str).str.replace(r'\.0$', '', regex=True)
    valid_ids_str = [str(i).replace('.0', '') for i in valid_ids]
    df_resumen = df_resumen[df_resumen['ID'].isin(valid_ids_str)].copy()
    df_resumen['horas_netas_segundos'] = df_resumen['HorasNetas'].apply(hhmmss_a_segundos)
    
    df_resumen['ID'] = df_resumen['ID'].apply(lambda x: int(x))
    df_resumen['Nombre'] = df_resumen['Nombre'].astype(str)
    df_resumen['Apellido'] = df_resumen['Apellido'].astype(str)
    df_resumen['Fecha'] = pd.to_datetime(df_resumen['Fecha'])
    
    df_resumen['año'] = df_resumen['Fecha'].dt.year
    df_resumen['mes'] = df_resumen['Fecha'].dt.month_name(locale='es_ES')
    df_resumen['mes_num'] = df_resumen['Fecha'].dt.month
    df_resumen['semana_mes'] = df_resumen['Fecha'].apply(calcular_semana_mes)
    df_resumen['dia_semana'] = df_resumen['Fecha'].dt.day_name(locale='es_ES').str.lower()
    
    df_resumen['año'] = df_resumen['año'].apply(lambda x: int(x))
    df_resumen['mes_num'] = df_resumen['mes_num'].apply(lambda x: int(x))
    df_resumen['semana_mes'] = df_resumen['semana_mes'].apply(lambda x: int(x))
    
    dias_orden = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado']
    df_resumen = df_resumen[df_resumen['dia_semana'].isin(dias_orden)]
    df_resumen['nombre_completo'] = df_resumen['Nombre'] + " " + df_resumen['Apellido']

    df_raw['id'] = df_raw['id'].astype(str).str.replace(r'\.0$', '', regex=True)
    df_raw = df_raw[df_raw['id'].isin(valid_ids_str)]
    df_raw = df_raw[df_raw['id'] != '1111111112']

    wb = openpyxl.Workbook()
    del wb[wb.sheetnames[0]]
    
    ws_semanas = wb.create_sheet("Resumen Semanal", 0)
    ws_resumen = wb.create_sheet("Resumen Diario", 1)
    ws_brutos = wb.create_sheet("Registros Brutos", 2)

    # HOJA RESUMEN SEMANAL
    if not df_resumen.empty:
        meses_presentes = sorted(df_resumen['mes'].unique())
        titulo_mes = f"Mes: {meses_presentes[0]}" if len(meses_presentes) == 1 else f"Meses: {', '.join(meses_presentes)}"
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

    if not df_resumen.empty:
        ws_semanas.merge_cells('A2:Z2')
        info_empleados = ws_semanas.cell(row=2, column=1, value=f"Total empleados: {len(df_resumen['ID'].unique())} | Total registros: {len(df_resumen)}")
        info_empleados.font = EstilosModernos.fuente_subtitulo()
        info_empleados.fill = EstilosModernos.fill_encabezado_secundario()
        info_empleados.alignment = EstilosModernos.alineacion_centro()

    ws_semanas['A4'] = "AÑO"
    año = df_resumen['año'].iloc[0] if not df_resumen.empty else datetime.now().year
    ws_semanas['B4'] = int(año)
    ws_semanas['A5'] = "MES"
    meses_unicos = sorted(df_resumen['mes'].unique())
    
    for celda in ['A4', 'A5', 'B4', 'B5']:
        ws_semanas[celda].font = EstilosModernos.fuente_destacada()
        ws_semanas[celda].alignment = EstilosModernos.alineacion_centro()
        ws_semanas[celda].border = EstilosModernos.borde_destacado()
        ws_semanas[celda].fill = PatternFill(start_color="F0F8FF", end_color="F0F8FF", fill_type="solid")

    if meses_unicos:
        dv = DataValidation(type="list", formula1=f'"{",".join(meses_unicos)}"', allow_blank=False)
        ws_semanas.add_data_validation(dv)
        if meses_unicos:
            ws_semanas["B5"].value = meses_unicos[0]
            dv.add(ws_semanas["B5"])

    semanas = sorted([int(s) for s in df_resumen['semana_mes'].unique()])
    fila_titulos_semanas = 8
    fila_encabezados = 9
    col_actual = 3

    ws_semanas.cell(row=fila_encabezados, column=1, value="Documento")
    ws_semanas.cell(row=fila_encabezados, column=2, value="Nombre Completo")

    mes_num = int(df_resumen['mes_num'].iloc[0]) if not df_resumen.empty else datetime.now().month

    for semana in semanas:
        celda_inicio = get_column_letter(col_actual)
        celda_fin = get_column_letter(col_actual + 6)
        ws_semanas.merge_cells(f"{celda_inicio}{fila_titulos_semanas}:{celda_fin}{fila_titulos_semanas}")
        
        rango_semana = obtener_rango_semana(año, mes_num, semana)
        
        celda_titulo = ws_semanas.cell(row=fila_titulos_semanas, column=col_actual, value=f"SEMANA {semana}: {rango_semana}")
        celda_titulo.alignment = EstilosModernos.alineacion_centro()
        celda_titulo.font = EstilosModernos.fuente_encabezado()
        celda_titulo.fill = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
        
        dias = ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado', 'Total Semanal']
        for i, dia in enumerate(dias):
            celda_dia = ws_semanas.cell(row=fila_encabezados, column=col_actual+i, value=dia)
            celda_dia.alignment = EstilosModernos.alineacion_centro()
            celda_dia.font = EstilosModernos.fuente_encabezado()
            celda_dia.fill = EstilosModernos.fill_encabezado_secundario()
        col_actual += 7

    for col in range(1, ws_semanas.max_column + 1):
        celda = ws_semanas.cell(row=fila_encabezados, column=col)
        celda.fill = EstilosModernos.fill_encabezado_secundario()
        celda.font = EstilosModernos.fuente_encabezado()
        celda.alignment = EstilosModernos.alineacion_centro()
        celda.border = EstilosModernos.borde_destacado()

    # HOJA RESUMEN DIARIO
    ws_resumen.merge_cells('A1:I1')
    titulo_resumen = ws_resumen.cell(row=1, column=1, value="DETALLE DIARIO DE ASISTENCIA")
    titulo_resumen.font = EstilosModernos.fuente_titulo()
    titulo_resumen.fill = EstilosModernos.fill_encabezado_principal()
    titulo_resumen.alignment = EstilosModernos.alineacion_centro()

    encabezados_resumen = ['ID', 'Nombre', 'Apellido', 'Fecha', 'Entrada', 'Salida', 'Horas Trabajadas', 'Horas Descanso', 'Horas Netas']
    for col_idx, col_name in enumerate(encabezados_resumen, 1):
        celda = ws_resumen.cell(row=2, column=col_idx, value=col_name)
        celda.fill = EstilosModernos.fill_encabezado_secundario()
        celda.font = EstilosModernos.fuente_encabezado()
        celda.alignment = EstilosModernos.alineacion_centro()
        celda.border = EstilosModernos.borde_destacado()

    for row_idx, row in enumerate(df_resumen[['ID', 'Nombre', 'Apellido', 'Fecha', 'Entrada', 'Salida', 'HorasTrabajadas', 'HorasDescanso', 'HorasNetas']].itertuples(index=False), 3):
        for col_idx, val in enumerate(row, 1):
            celda = ws_resumen.cell(row=row_idx, column=col_idx, value=val)
            celda.alignment = EstilosModernos.alineacion_centro()
            celda.font = EstilosModernos.fuente_normal()
            if row_idx % 2 == 0:
                celda.fill = EstilosModernos.fill_fila_par()

    # HOJA REGISTROS BRUTOS
    ws_brutos.merge_cells(f'A1:{get_column_letter(len(df_raw.columns))}1')
    titulo_brutos = ws_brutos.cell(row=1, column=1, value="REGISTROS BRUTOS DE ASISTENCIA")
    titulo_brutos.font = EstilosModernos.fuente_titulo()
    titulo_brutos.fill = EstilosModernos.fill_encabezado_principal()
    titulo_brutos.alignment = EstilosModernos.alineacion_centro()

    for col_idx, col_name in enumerate(df_raw.columns, 1):
        celda = ws_brutos.cell(row=2, column=col_idx, value=col_name)
        celda.fill = EstilosModernos.fill_encabezado_secundario()
        celda.font = EstilosModernos.fuente_encabezado()
        celda.alignment = EstilosModernos.alineacion_centro()
        celda.border = EstilosModernos.borde_destacado()

    for row_idx, row in enumerate(df_raw.itertuples(index=False), 3):
        for col_idx, val in enumerate(row, 1):
            celda = ws_brutos.cell(row=row_idx, column=col_idx, value=val)
            celda.alignment = EstilosModernos.alineacion_centro()
            celda.font = EstilosModernos.fuente_normal()
            if row_idx % 2 == 0:
                celda.fill = EstilosModernos.fill_fila_par()

    # CREAR HOJA DE HORARIOS
    generar_hoja_horarios(wb, df_resumen, horarios_api_data)

    # APLICAR FORMATO DE PUNTUALIDAD A RESUMEN DIARIO
    aplicar_formato_puntualidad_resumen(ws_resumen, df_resumen, horarios_api_data)

    # LLENAR DATOS SEMANAS
    fila_actual = fila_encabezados + 1
    empleados_unicos = df_resumen[['ID', 'nombre_completo']].drop_duplicates().sort_values(by='nombre_completo')

    for idx, (_, empleado) in enumerate(empleados_unicos.iterrows(), 1):
        id_emp = str(empleado['ID'])
        nombre_comp = empleado['nombre_completo']
        ws_semanas.cell(row=fila_actual, column=1, value=id_emp).alignment = EstilosModernos.alineacion_centro()
        ws_semanas.cell(row=fila_actual, column=2, value=nombre_comp).alignment = EstilosModernos.alineacion_izquierda()
        
        if idx % 2 == 0:
            for col in range(1, 3):
                ws_semanas.cell(row=fila_actual, column=col).fill = EstilosModernos.fill_fila_par()
        
        col_actual = 3
        for semana in semanas:
            datos_semana = df_resumen[(df_resumen['ID'].astype(str) == id_emp) & (df_resumen['semana_mes'] == semana)]
            
            horas_lunes_viernes = 0
            for dia_str in ['lunes', 'martes', 'miércoles', 'jueves', 'viernes']:
                datos_dia = datos_semana[datos_semana['dia_semana'] == dia_str]
                if not datos_dia.empty:
                    horas_lunes_viernes += datos_dia['horas_netas_segundos'].sum()
            
            total_semanal_netas_con_permiso = 0
            texto_celda_por_dia = {dia: "00:00:00" for dia in ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado']}
            tipo_permiso_por_dia = {dia: "" for dia in ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado']}
            horas_por_dia_con_permiso = {dia: 0 for dia in ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado']}
            
            dias_presentes_semana = set()

            for _, row in datos_semana.iterrows():
                dia_nombre = row["Dia_Semana_Nombre"]
                horas_netas_asistencia = hhmmss_a_segundos(row["HorasNetas"])
                
                if dia_nombre in DAYS_OF_WEEK_TO_CHECK:
                    dias_presentes_semana.add(dia_nombre)
                    horas_por_dia_con_permiso[dia_nombre] += horas_netas_asistencia
                    texto_celda_por_dia[dia_nombre] = segundos_a_hhmmss(horas_por_dia_con_permiso[dia_nombre])

            # Integrar permisos
            min_date_week = datos_semana["Fecha"].min() if not datos_semana.empty else datetime(año, mes_num, 1) # Fallback
            max_date_week = datos_semana["Fecha"].max() if not datos_semana.empty else datetime(año, mes_num, 1) # Fallback

            for dia_dt in pd.date_range(start=min_date_week, end=max_date_week):
                dia_nombre = dia_dt.strftime('%A')
                if dia_nombre in DAYS_OF_WEEK_TO_CHECK:
                    permisos_en_dia = permisos_api_data.get(id_emp, {}).get(dia_dt.date(), [])
                    for permiso in permisos_en_dia:
                        horas_permiso = permiso['duration_seconds']
                        horas_por_dia_con_permiso[dia_nombre] += horas_permiso
                        
                        if texto_celda_por_dia[dia_nombre] == "00:00:00":
                            texto_celda_por_dia[dia_nombre] = f"{segundos_a_hhmmss(horas_permiso)} {permiso['type']}"
                        else:
                            texto_celda_por_dia[dia_nombre] = f"{segundos_a_hhmmss(horas_por_dia_con_permiso[dia_nombre])} {permiso['type']}"
                        tipo_permiso_por_dia[dia_nombre] = permiso['type']
            
            total_semanal_netas_con_permiso = sum(horas_por_dia_con_permiso.values())

            if "Sábado" not in dias_presentes_semana and horas_lunes_viernes >= 42 * 3600:
                if texto_celda_por_dia["Sábado"] == "00:00:00" and not tipo_permiso_por_dia["Sábado"]:
                    texto_celda_por_dia["Sábado"] = "Completas"
                    horas_por_dia_con_permiso["Sábado"] = 8 * 3600
                    total_semanal_netas_con_permiso += 8 * 3600
                    dias_presentes_semana.add("Sábado")
            
            for dia_str in ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado']:
                if texto_celda_por_dia[dia_str] == "00:00:00" and not tipo_permiso_por_dia[dia_str]:
                    texto_celda_por_dia[dia_str] = "No asistió"
            
            for i, dia_str in enumerate(['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado']):
                celda = ws_semanas.cell(row=fila_actual, column=col_actual+i, value=texto_celda_por_dia[dia_str])
                celda.alignment = EstilosModernos.alineacion_centro()
                celda.font = EstilosModernos.fuente_normal()
                
                if idx % 2 == 0: celda.fill = EstilosModernos.fill_fila_par()
                
                if texto_celda_por_dia[dia_str] == "No asistió": celda.fill = PatternFill(start_color="FFE6E6", end_color="FFE6E6", fill_type="solid")
                elif texto_celda_por_dia[dia_str] == "Completas": celda.fill = PatternFill(start_color="E6F7E6", end_color="E6F7E6", fill_type="solid")
                
                if tipo_permiso_por_dia[dia_str]:
                    if 'LR' in tipo_permiso_por_dia[dia_str] or 'PR' in tipo_permiso_por_dia[dia_str]: celda.fill = PatternFill(start_color="E6F3FF", end_color="E6F3FF", fill_type="solid")
                    elif 'LNR' in tipo_permiso_por_dia[dia_str] or 'PRN' in tipo_permiso_por_dia[dia_str]: celda.fill = PatternFill(start_color="FFF0E6", end_color="FFF0E6", fill_type="solid")
            
            total_celda = ws_semanas.cell(row=fila_actual, column=col_actual+6, value=segundos_a_hhmmss(total_semanal_netas_con_permiso))
            total_celda.alignment = EstilosModernos.alineacion_centro()
            total_celda.font = EstilosModernos.fuente_destacada()
            
            if idx % 2 == 0: total_celda.fill = EstilosModernos.fill_fila_par()
            
            if 42 * 3600 <= total_semanal_netas_con_permiso <= 44 * 3600: total_celda.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
            elif total_semanal_netas_con_permiso > 44 * 3600: total_celda.fill = PatternFill(start_color="E6F7E6", end_color="E6F7E6", fill_type="solid")
            
            col_actual += 7
        fila_actual += 1

    aplicar_formato_moderno_hoja(ws_semanas, "Resumen Semanal")
    aplicar_formato_moderno_hoja(ws_resumen, "Resumen Diario")
    aplicar_formato_moderno_hoja(ws_brutos, "Registros Brutos")
    aplicar_formato_moderno_hoja(wb['Horarios'], "Horarios")

    if fila_encabezados > 0:
        ws_semanas.auto_filter.ref = f"A{fila_encabezados}:{get_column_letter(ws_semanas.max_column)}{fila_encabezados}"
    ws_resumen.auto_filter.ref = "A2:I2"
    if len(df_raw.columns) > 0:
        ws_brutos.auto_filter.ref = f"A2:{get_column_letter(len(df_raw.columns))}2"

    ws_semanas.freeze_panes = "A10"
    ws_resumen.freeze_panes = "A3"
    ws_brutos.freeze_panes = "A3"
    wb['Horarios'].freeze_panes = "A6"

    orden_hojas = ['Resumen Semanal', 'Horarios', 'Resumen Diario', 'Registros Brutos']
    for i, nombre_hoja in enumerate(orden_hojas):
        if nombre_hoja in wb.sheetnames:
            hoja = wb[nombre_hoja]
            wb._sheets.insert(i, wb._sheets.pop(wb._sheets.index(hoja)))

    os.makedirs(EXCEL_OUTPUT_DIR, exist_ok=True)
    base_name = os.path.splitext(os.path.basename(input_path))[0]
    fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S")
    excel_name = f"{EXCEL_OUTPUT_DIR}/Reporte_Asistencia_Moderno_{fecha_actual}.xlsx"
    
    try:
        wb.save(excel_name)
        print(f"✅ Excel moderno generado: {excel_name}")
        return excel_name
    except Exception as e:
        print(f"❌ Error al guardar Excel: {e}")
        return None

def main():
    """
    Función principal para ejecutar el procesamiento de datos de asistencia.
    """
    try:
        print("🚀 Iniciando procesamiento de datos...")
        
        path_excel = seleccionar_archivo()
        if not path_excel:
            print("❌ No se seleccionó archivo Excel. Proceso terminado.")
            return
        print(f"📂 Archivo seleccionado: {path_excel}")
        
        valid_ids = cargar_ids_txt(CEDULAS_TXT)
        if valid_ids is None:
            print("❌ No se pudieron cargar los IDs válidos. Proceso terminado.")
            return
        print(f"🔢 IDs válidos cargados: {len(valid_ids)}")
        
        df = cargar_excel(path_excel)
        if df.empty:
            print("⚠️ El archivo Excel está vacío o no se pudo cargar. Proceso terminado.")
            return
        print(f"📊 Total de filas cargadas: {len(df)}")
        
        df_filtrado = filtrar_registros(df.copy(), valid_ids)
        df_to_process = df_filtrado if not df_filtrado.empty else df.copy()
        
        print("🔄 Autenticando y obteniendo datos de la API (horarios y permisos)...")
        token = autenticar()
        horarios_api_data, permisos_api_data = obtener_datos_api_una_vez(token)
        
        print("🔄 Procesando cálculos de asistencia...")
        df_raw_processed, df_resumen, json_rows = procesar_calculos(df_to_process, horarios_api_data, permisos_api_data)
        
        if df_resumen.empty:
            print("⚠️ No se pudieron calcular resultados de resumen diario. Proceso terminado.")
            return
        
        print(f"✅ Registros brutos procesados: {len(df_raw_processed)} filas")
        print(f"📋 Resumen diario generado: {len(df_resumen)} registros")
        print(f"📄 Registros JSON generados: {len(json_rows)}")
        
        print("💾 Generando Excel personalizado...")
        excel_name = generar_excel_personalizado(df_raw_processed, df_resumen, json_rows, path_excel, valid_ids, horarios_api_data, permisos_api_data)
        
        if json_rows and token:
            print("📤 Enviando datos JSON a la API...")
            api_result = enviar_json_api(json_rows, token)
            if api_result:
                print(f"🌐 Estado del envío API: {'api_success' if api_result else 'api_partial'}")
            else:
                print("⚠️ El envío a la API tuvo problemas, pero el Excel se generó localmente")
        elif not token:
            print("⚠️ No se pudo enviar JSON a la API porque no se obtuvo un token.")
        else:
            print("⚠️ No hay registros JSON para enviar a la API")
        
        if excel_name:
            print("🎉 Proceso completado exitosamente!")
            print(f"📁 Excel guardado en: {excel_name}")
        else:
            print("❌ Error al generar el archivo Excel")

    except Exception as e:
        print(f"❌ Ocurrió un error inesperado: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()
