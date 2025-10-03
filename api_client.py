import requests
import time
from datetime import datetime
from config import API_BASE_URL, API_TIMEOUT

class APIClient:
    def __init__(self):
        self.base_url = API_BASE_URL
        self.timeout = API_TIMEOUT
        self.token = None
        self._permissions_cache = None
        self._schedules_cache = None
        self._users_cache = None  # Ahora es un dict {number_id: user_id}
    
    def authenticate(self):
        """Autenticación única con la API"""
        if self.token:
            return self.token
            
        url = f"{self.base_url}/api/auth/login"
        payload = {"mail": "admin@admin.com", "password": "Admin3811"}
        
        try:
            response = requests.post(url, json=payload, timeout=self.timeout, verify=False)
            if response.status_code == 200:
                self.token = response.json().get("token")
                print("✅ Autenticación exitosa")
                return self.token
            else:
                print(f"❌ Error de autenticación: {response.status_code} - {response.text}")
                return None
        except Exception as e:
            print(f"❌ Error de conexión en autenticación: {e}")
            return None
    
    def get_all_users(self):
        """Obtiene mapeo {number_id: user_id} desde permisos (donde sí hay number_id)"""
        if self._users_cache is not None:
            return self._users_cache
            
        token = self.authenticate()
        if not token:
            print("❌ No se pudo autenticar para obtener usuarios")
            return {}
            
        # Obtener permisos (allPermissions tiene user.number_id y user.id)
        permisos = self.get_all_permissions()
        
        mapeo = {}  # {number_id: user_id}
        
        if permisos:
            for permiso in permisos:
                user = permiso.get('user', {})
                number_id = str(user.get('number_id', ''))
                user_id = user.get('id')
                if number_id and user_id:
                    mapeo[number_id] = user_id
        
        # Fallback: Si no hay permisos, intentar con horarios
        if not mapeo:
            horarios = self.get_all_schedules()
            for horario in horarios:
                user = horario.get('user', {})
                number_id = str(user.get('number_id', ''))
                user_id = user.get('id')
                if number_id and user_id:
                    mapeo[number_id] = user_id
        
        self._users_cache = mapeo
        print(f"✅ Mapeo creado: {len(mapeo)} number_id -> user_id")
        if mapeo:
            print(f"📋 Ejemplo: {dict(list(mapeo.items())[:3])}")
        return mapeo
    
    def get_all_permissions(self):
        """Obtener todos los permisos (una sola consulta)"""
        if self._permissions_cache is not None:
            return self._permissions_cache
            
        token = self.authenticate()
        if not token:
            return []
            
        url = f"{self.base_url}/api/permissions/my-permissions/"
        headers = {"Authorization": f"Bearer {token}"}
        
        try:
            response = requests.get(url, headers=headers, timeout=self.timeout, verify=False)
            if response.status_code == 200:
                data = response.json()
                permissions = data.get('allPermissions', []) if isinstance(data, dict) else data
                self._permissions_cache = permissions
                print(f"✅ {len(permissions)} permisos obtenidos")
                return permissions
            else:
                print(f"❌ Error al obtener permisos: {response.status_code}")
                return []
        except Exception as e:
            print(f"❌ Error al obtener permisos: {e}")
            return []
    
    def get_all_schedules(self):
        """Obtener todos los horarios (una sola consulta)"""
        if self._schedules_cache is not None:
            return self._schedules_cache
            
        token = self.authenticate()
        if not token:
            return []
            
        url = f"{self.base_url}/api/schedules"
        headers = {"Authorization": f"Bearer {token}"}
        
        try:
            response = requests.get(url, headers=headers, timeout=self.timeout, verify=False)
            if response.status_code == 200:
                schedules = response.json()
                self._schedules_cache = schedules
                print(f"✅ {len(schedules)} horarios obtenidos")
                return schedules
            else:
                print(f"❌ Error al obtener horarios: {response.status_code}")
                return []
        except Exception as e:
            print(f"❌ Error al obtener horarios: {e}")
            return []
    
    def send_attendance_data(self, json_data):
        """Enviar datos de asistencia en una sola consulta"""
        token = self.authenticate()
        if not token:
            return False
            
        url = f"{self.base_url}/api/attendance-reports/bulk-create"
        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json"
        }
        
        try:
            print(f"📤 Enviando {len(json_data)} registros a la API...")
            
            response = requests.post(
                url, 
                json=json_data, 
                headers=headers, 
                timeout=self.timeout,
                verify=False
            )
            
            if response.status_code in [200, 201]:
                print(f"✅ {len(json_data)} registros enviados exitosamente")
                return True
            else:
                print(f"❌ Error al enviar datos: {response.status_code} - {response.text}")
                return False
        except Exception as e:
            print(f"❌ Error al enviar datos: {e}")
            return False

# Instancia global del cliente API
api_client = APIClient()