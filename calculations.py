import pandas as pd
from datetime import datetime, timedelta
from utils import segundos_a_hhmmss, hhmmss_a_segundos
from filters import clasificar_evento, eliminar_eventos_cercanos
from config import MIN_HOURS_PER_WEEK_SECONDS, MIN_DAYS_PER_WEEK, DAYS_OF_WEEK_TO_CHECK
from api_client import api_client
import requests

def calcular_semana_mes(fecha):
    """Calcula la semana del mes según el inicio real del mes"""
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

def obtener_usuarios_api():
    """Obtiene todos los usuarios de la API - Extrae number_id correctamente"""
    token = api_client.authenticate()
    if not token:
        return []
    
    url = f"{api_client.base_url}/api/users"
    headers = {"Authorization": f"Bearer {token}"}
    
    try:
        response = requests.get(url, headers=headers, timeout=api_client.timeout, verify=False)
        if response.status_code == 200:
            data = response.json()
            print(f"✅ Respuesta de /api/users recibida (longitud: {len(data) if isinstance(data, list) else 'dict'})")
            
            # Manejar si es lista o dict con clave interna
            if isinstance(data, list):
                usuarios = data
            elif isinstance(data, dict):
                # Posibles claves: 'data', 'users', 'results', etc.
                usuarios = data.get('data') or data.get('users') or data.get('results') or []
                if not isinstance(usuarios, list):
                    usuarios = []
                print(f"🔍 Extraída lista de {len(usuarios)} usuarios de clave interna")
            else:
                print(f"⚠️ Tipo inesperado de respuesta: {type(data)}")
                usuarios = []
            
            # Extraer number_id
            valid_ids = []
            for i, usuario in enumerate(usuarios):
                try:
                    if isinstance(usuario, dict):
                        # Buscar number_id directamente
                        if 'number_id' in usuario and usuario['number_id']:
                            valid_ids.append(str(usuario['number_id']))
                        # Si está anidado en 'user' (como en permisos)
                        elif 'user' in usuario and isinstance(usuario['user'], dict) and 'number_id' in usuario['user']:
                            valid_ids.append(str(usuario['user']['number_id']))
                        # Otras posibles claves: 'id', 'document', etc.
                        elif 'id' in usuario and isinstance(usuario['id'], (int, str)) and len(str(usuario['id'])) > 5:
                            valid_ids.append(str(usuario['id']))
                        else:
                            if i == 0:  # Solo imprimir el primero para depurar
                                print(f"🔍 Estructura del primer usuario: {usuario}")
                    else:
                        print(f"⚠️ Usuario no es dict: {usuario}")
                except Exception as e:
                    print(f"⚠️ Error extrayendo number_id del usuario {i}: {e}")
                    continue
            
            print(f"✅ {len(valid_ids)} number_id válidos extraídos de usuarios")
            if valid_ids:
                print(f"🔢 Ejemplo: {valid_ids[:3]}")
            return valid_ids
        else:
            print(f"❌ Error al obtener usuarios: {response.status_code} - {response.text[:200]}...")
            return []
    except Exception as e:
        print(f"❌ Error al obtener usuarios: {e}")
        return []

def obtener_horarios_y_permisos():
    """Obtiene todos los horarios y permisos en solo 2 consultas + usuarios"""
    token = api_client.authenticate()
    if not token:
        return {}, {}, []
    
    # Obtener usuarios de la API
    valid_ids = obtener_usuarios_api()
    
    # Plan B: Si no hay usuarios de API, extraer de horarios y permisos
    if not valid_ids:
        print("⚠️ Plan B: Extrayendo number_id de horarios y permisos...")
        valid_ids = set()
    
    # Consultas a API
    horarios = api_client.get_all_schedules()
    permisos = api_client.get_all_permissions()
    
    # Procesar horarios
    horarios_por_usuario = {}
    for horario in horarios:
        try:
            user_data = horario.get('user', {})
            user_id = str(user_data.get('number_id', ''))
            if user_id:
                horarios_por_usuario[user_id] = horario
                valid_ids.add(user_id)  # Plan B
        except Exception as e:
            print(f"⚠️ Error procesando horario: {e}")
            continue
    
    # Procesar permisos
    permisos_por_usuario = {}
    for permiso in permisos:
        try:
            if permiso.get('status') != 'Aprobado':
                continue
            user_data = permiso.get('user', {})
            user_id = str(user_data.get('number_id', ''))
            if not user_id:
                continue
            if user_id not in permisos_por_usuario:
                permisos_por_usuario[user_id] = []
            permisos_por_usuario[user_id].append(permiso)
            valid_ids.add(user_id)  # Plan B
        except Exception as e:
            print(f"⚠️ Error procesando permiso: {e}")
            continue
    
    valid_ids = list(valid_ids)
    print(f"✅ Total valid_ids finales: {len(valid_ids)} (de API/horarios/permisos)")
    return horarios_por_usuario, permisos_por_usuario, valid_ids

def obtener_horario_dia(horario_usuario, fecha):
    """Obtiene el horario para un día específico"""
    if not horario_usuario:
        return "08:00:00", "17:00:00"
    
    dia_semana = fecha.strftime('%A').lower()
    dias_map = {
        'monday': 'monday', 'tuesday': 'tuesday', 'wednesday': 'wednesday',
        'thursday': 'thursday', 'friday': 'friday', 'saturday': 'saturday'
    }
    
    dia_key = dias_map.get(dia_semana)
    if dia_key:
        entrada = horario_usuario.get(f'{dia_key}_start')
        salida = horario_usuario.get(f'{dia_key}_end')
        return entrada if entrada else "08:00:00", salida if salida else "17:00:00"
    
    return "08:00:00", "17:00:00"

def obtener_permisos_dia(permisos_usuario, fecha):
    """Obtiene los permisos para un día específico"""
    if not permisos_usuario:
        return []
    
    permisos_dia = []
    for permiso in permisos_usuario:
        start_date_str = permiso.get('start_date_time', '')
        end_date_str = permiso.get('end_date_time', '')
        
        if not start_date_str or not end_date_str:
            continue
            
        try:
            start_date = datetime.fromisoformat(start_date_str.replace('Z', '+00:00')).date()
            end_date = datetime.fromisoformat(end_date_str.replace('Z', '+00:00')).date()
            
            if start_date <= fecha <= end_date:
                permisos_dia.append({
                    "permission_id": permiso.get('id'),
                    "start_time": start_date_str[11:19] if len(start_date_str) > 19 else "09:00:00",
                    "end_time": end_date_str[11:19] if len(end_date_str) > 19 else "17:00:00",
                    "reason": permiso.get('reason', 'Permiso aprobado')
                })
        except Exception as e:
            print(f"⚠️ Error procesando fecha de permiso: {e}")
    
    return permisos_dia

def procesar_calculos(df):
    """Función principal que procesa los cálculos de asistencia"""
    print("🔄 Iniciando procesamiento de cálculos...")
    
    # Normalizar nombres de columnas
    df.columns = [str(col).strip().lower().replace(" ", "_").replace("-", "_").replace("+", "_") for col in df.columns]
    print(f"📊 Columnas detectadas: {list(df.columns)}")

    # Detectar columnas automáticamente
    posibles_cols_fecha = ["tiempo", "fecha", "hora", "fecha_hora", "timestamp", "fechahora"]
    posibles_cols_evento = ["punto_del_evento", "evento", "punto", "tipo", "event_type", "tipo_evento"]
    posibles_cols_id = ["id", "id_de_evento", "cedula", "documento", "employee_id", "user_id", "number_id"]
    posibles_cols_nombre = ["nombre", "nombre_de_área", "name", "first_name"]
    posibles_cols_apellido = ["apellido", "last_name", "surname"]

    # Detectar columna de fecha
    col_fecha = next((col for col in posibles_cols_fecha if col in df.columns), None)
    if not col_fecha:
        for col in df.columns:
            try:
                pd.to_datetime(df[col].head(5), errors='raise')
                col_fecha = col
                break
            except:
                continue
    
    if not col_fecha:
        raise KeyError(f"No se encontró una columna de tiempo válida. Columnas: {list(df.columns)}")

    # Renombrar columna de fecha
    if col_fecha != "tiempo_dt":
        df = df.rename(columns={col_fecha: "tiempo_dt"})
    
    df["tiempo_dt"] = pd.to_datetime(df["tiempo_dt"], errors="coerce")
    df = df.dropna(subset=["tiempo_dt"])
    
    if df.empty:
        raise ValueError("No hay registros con fecha/hora válida después de la conversión.")

    # Detectar y procesar otras columnas
    col_evento = next((col for col in posibles_cols_evento if col in df.columns), None)
    if col_evento and col_evento != "punto_evento":
        df = df.rename(columns={col_evento: "punto_evento"})
    else:
        df["punto_evento"] = "Entrada"

    df["eventotipo"] = df["punto_evento"].apply(clasificar_evento)

    # Detectar columna de ID
    col_id = next((col for col in posibles_cols_id if col in df.columns), None)
    if not col_id:
        raise KeyError("No se encontró columna de ID en el archivo.")
    
    if col_id != "id":
        df = df.rename(columns={col_id: "id"})

    df['id'] = df['id'].astype(str).str.strip()

    # Detectar columnas de nombre y apellido
    col_nombre = next((col for col in posibles_cols_nombre if col in df.columns), "nombre")
    if col_nombre != "nombre":
        df = df.rename(columns={col_nombre: "nombre"})
    
    col_apellido = next((col for col in posibles_cols_apellido if col in df.columns), "apellido")
    if col_apellido != "apellido":
        df = df.rename(columns={col_apellido: "apellido"})

    # Crear columnas derivadas
    df["fecha"] = df["tiempo_dt"].dt.date
    df["semana_del_mes"] = df["tiempo_dt"].apply(calcular_semana_mes)

    # Eliminar eventos duplicados
    df = eliminar_eventos_cercanos(df, segundos=5)

    # OBTENER TODOS LOS HORARIOS Y PERMISOS (SOLO 2 CONSULTAS)
    print("📡 Obteniendo datos de la API...")
    horarios_por_usuario, permisos_por_usuario, valid_ids = obtener_horarios_y_permisos()

    registros = []
    json_registros = []

    # Procesar por grupo (usuario + fecha)
    group_cols = ["id", "nombre", "apellido", "fecha"]
    
    # Contadores para depuración
    total_grupos = 0
    grupos_procesados = 0
    grupos_omitidos = 0
    
    for (uid, nombre, apellido, fecha), grupo in df.groupby(group_cols, sort=False):
        total_grupos += 1
        
        # Solo procesar usuarios que existen en la API (si hay valid_ids)
        if valid_ids is not None and uid not in valid_ids:
            grupos_omitidos += 1
            continue
            
        grupos_procesados += 1
        grupo = grupo.sort_values("tiempo_dt")
        entradas = grupo[grupo["eventotipo"] == "Entrada"]["tiempo_dt"]
        salidas = grupo[grupo["eventotipo"] == "Salida"]["tiempo_dt"]

        entrada_principal = entradas.iloc[0] if not entradas.empty else None
        salida_principal = salidas.iloc[-1] if not salidas.empty else None

        # MODIFICACIÓN: Cálculo de horas trabajadas bruto (salida - entrada, sin restar descansos)
        horas_trabajadas_segundos = 0
        if entrada_principal and salida_principal:
            if entrada_principal.date() == salida_principal.date() == fecha:
                if salida_principal > entrada_principal:
                    horas_trabajadas_segundos = (salida_principal - entrada_principal).total_seconds()
            else:
                # Manejo de casos especiales (entrada/salida en diferentes días)
                if entrada_principal.date() == fecha:
                    medianoche = datetime.combine(fecha, datetime.max.time()).replace(hour=23, minute=59, second=59)
                    horas_trabajadas_segundos = (medianoche - entrada_principal).total_seconds()
                elif salida_principal.date() == fecha:
                    medianoche = datetime.combine(fecha, datetime.min.time())
                    horas_trabajadas_segundos = (salida_principal - medianoche).total_seconds()
                else:
                    horas_trabajadas_segundos = 24 * 3600

        # Cálculo de descansos
        out_sec = 0
        tiempos = grupo["tiempo_dt"].tolist()
        eventotipos = grupo["eventotipo"].tolist()
        
        eventos_filtrados = []
        for i in range(len(tiempos)):
            if eventotipos[i] in ["Entrada", "Salida"] and tiempos[i].date() == fecha:
                eventos_filtrados.append((tiempos[i], eventotipos[i]))
        
        for i in range(len(eventos_filtrados) - 1):
            tiempo_actual, tipo_actual = eventos_filtrados[i]
            tiempo_siguiente, tipo_siguiente = eventos_filtrados[i + 1]
            
            if tipo_actual == "Salida" and tipo_siguiente == "Entrada":
                delta = (tiempo_siguiente - tiempo_actual).total_seconds()
                if 300 <= delta <= 4 * 3600:
                    out_sec += delta

        # Cálculo final de horas netas (horas trabajadas - descansos)
        net_sec = max(0, horas_trabajadas_segundos - out_sec) if horas_trabajadas_segundos > 0 else 0
        
        # Límite máximo de horas
        if net_sec > 12 * 3600:
            net_sec = 8 * 3600
        
        net_sec = min(net_sec, 12 * 3600)

        # Obtener horarios y permisos desde los datos cacheados
        horario_usuario = horarios_por_usuario.get(uid, {})
        assigned_arrival, assigned_exit = obtener_horario_dia(horario_usuario, fecha)
        
        permisos_usuario = permisos_por_usuario.get(uid, [])
        permisos_dia = obtener_permisos_dia(permisos_usuario, fecha)

        # MODIFICACIÓN: Calcular horas trabajadas como salida - entrada (formato HH:MM:SS)
        horas_trabajadas_str = "00:00:00"
        if entrada_principal and salida_principal:
            try:
                # Calcular diferencia directa entre salida y entrada
                diferencia = salida_principal - entrada_principal
                horas = int(diferencia.total_seconds() // 3600)
                minutos = int((diferencia.total_seconds() % 3600) // 60)
                segundos = int(diferencia.total_seconds() % 60)
                horas_trabajadas_str = f"{horas:02d}:{minutos:02d}:{segundos:02d}"
            except Exception as e:
                print(f"⚠️ Error calculando horas trabajadas para {uid}: {e}")
                horas_trabajadas_str = "00:00:00"

        # Construir registro para resumen diario
        registro_resumen = {
            "ID": uid,
            "Nombre": nombre,
            "Apellido": apellido,
            "Fecha": fecha,
            "Entrada": entrada_principal.strftime("%H:%M:%S") if entrada_principal else "",
            "Salida": salida_principal.strftime("%H:%M:%S") if salida_principal else "",
            # MODIFICACIÓN: Usar cálculo directo de horas trabajadas (salida - entrada)
            "HorasTrabajadas": horas_trabajadas_str,
            "HorasDescanso": segundos_a_hhmmss(out_sec),
            "HorasNetas": segundos_a_hhmmss(net_sec)
        }
        registros.append(registro_resumen)

        # Construir registro para JSON/API
        registro_json = {
            "user_id": uid,
            "attendance_date": fecha.strftime("%Y-%m-%d"),
            "arrival_time": entrada_principal.strftime("%H:%M:%S") if entrada_principal else "00:00:00",
            "assigned_arrival_time": assigned_arrival,
            "exit_time": salida_principal.strftime("%H:%M:%S") if salida_principal else "00:00:00",
            "assigned_exit_time": assigned_exit,
            "total_worked_hours": segundos_a_hhmmss(net_sec),
            "out_of_institution_hours": segundos_a_hhmmss(out_sec),
            "permissions": permisos_dia
        }
        json_registros.append(registro_json)

    print(f"📊 Grupos procesados: {grupos_procesados}/{total_grupos} (omitidos: {grupos_omitidos})")

    # Crear DataFrames finales
    df_raw_processed = df.copy()
    df_resumen = pd.DataFrame(registros)
    
    return df_raw_processed, df_resumen, json_registros, valid_ids