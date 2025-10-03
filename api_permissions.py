import requests
from datetime import datetime

# MODIFICACIÓN: Se ajusta la BASE_URL para que el endpoint de subida sea correcto en el puerto 8000.
BASE_URL = "http://10.0.1.14:8000" # <-- BASE_URL ajustada, quitando '/api'
ADMIN_MAIL = "admin@admin.com"
ADMIN_PASSWORD = "Admin3811"

def autenticar():
    url = f"{BASE_URL}/api/auth/login" # Mantener '/api' para el login si es necesario
    payload = {"mail": ADMIN_MAIL, "password": ADMIN_PASSWORD}
    r = requests.post(url, json=payload)
    if r.status_code == 200:
        token = r.json().get("token")
        if token:
            print("✅ Token recibido")
            return token
    print(f"❌ Error login ({r.status_code}): {r.text}")
    return None

def get_headers(token):
    return {"Authorization": f"Bearer {token}"}

def tiene_permiso(token, user_id, fecha_str):
    """
    Consulta la API para saber si el usuario tiene permiso en la fecha dada.
    fecha_str en formato 'YYYY-MM-DD'
    """
    url = f"{BASE_URL}/api/permissions/my-permissions" # Mantener '/api' para este endpoint
    headers = get_headers(token)
    try:
        r = requests.get(url, headers=headers)
        if r.status_code == 200:
            permisos = r.json()
            # Se asume que permisos es lista de dicts con campos user_id y fecha o similar
            for permiso in permisos:
                # Ajusta según estructura real de la API
                permiso_user_id = str(permiso.get("user_id") or permiso.get("id") or "")
                permiso_fecha = permiso.get("date") or permiso.get("fecha") or ""
                if permiso_user_id == str(user_id) and permiso_fecha == fecha_str:
                    return True
            return False
        else:
            print(f"❌ Error al consultar permisos ({r.status_code}): {r.text}")
            return False
    except Exception as e:
        print(f"❌ Excepción al consultar permisos: {e}")
        return False
# Agregar estas funciones al final del archivo api_permissions.py

def obtener_horarios_usuario(token, user_id):
    """
    Obtiene los horarios de un usuario específico desde la API
    """
    url = f"{BASE_URL}/api/schedules/user/{user_id}"
    headers = get_headers(token)
    try:
        r = requests.get(url, headers=headers, timeout=10, verify=False)
        if r.status_code == 200:
            return r.json()
        else:
            print(f"❌ Error al obtener horarios para usuario {user_id} ({r.status_code}): {r.text}")
            return None
    except Exception as e:
        print(f"❌ Excepción al obtener horarios para usuario {user_id}: {e}")
        return None

def obtener_permisos_usuario(token, user_id):
    """
    Obtiene los permisos de un usuario específico desde la API
    """
    url = f"{BASE_URL}/api/permissions/user/{user_id}"
    headers = get_headers(token)
    try:
        r = requests.get(url, headers=headers, timeout=10, verify=False)
        if r.status_code == 200:
            return r.json()
        else:
            print(f"❌ Error al obtener permisos para usuario {user_id} ({r.status_code}): {r.text}")
            return None
    except Exception as e:
        print(f"❌ Excepción al obtener permisos para usuario {user_id}: {e}")
        return None