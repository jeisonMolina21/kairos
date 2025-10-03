import requests
import json
import pandas as pd
from datetime import datetime, timedelta
from typing import Dict, List, Optional, Any, Tuple
from config import API_CONFIG
import urllib3
import time

# Desactivar advertencias SSL
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

class APIManager:
    """Gestor robusto para todas las operaciones con la API"""
    
    def __init__(self):
        self.base_url = API_CONFIG.BASE_URL
        self.timeout = API_CONFIG.TIMEOUT
        self.batch_size = API_CONFIG.BATCH_SIZE
        self._token = None
        self._horarios_cache = None
        self._permisos_cache = None
        self._last_fetch = None
        self._cache_ttl = 300  # 5 minutos
        
    def autenticar(self) -> Optional[str]:
        """Autentica y obtiene token con reintentos"""
        url = f"{self.base_url}/api/auth/login"
        payload = {
            "mail": API_CONFIG.ADMIN_MAIL,
            "password": API_CONFIG.ADMIN_PASSWORD
        }
        
        for intento in range(3):
            try:
                response = requests.post(
                    url, 
                    json=payload, 
                    timeout=self.timeout,
                    verify=False
                )
                
                if response.status_code == 200:
                    token = response.json().get("token")
                    if token:
                        self._token = token
                        print("✅ Autenticación exitosa")
                        return token
                
                print(f"❌ Error de autenticación (intento {intento + 1}): {response.status_code}")
                time.sleep(2)  # Espera antes de reintentar
                
            except requests.exceptions.Timeout:
                print(f"⏰ Timeout en autenticación (intento {intento + 1})")
            except Exception as e:
                print(f"❌ Error en autenticación (intento {intento + 1}): {e}")
            
            time.sleep(1)
        
        print("❌ No se pudo autenticar después de 3 intentos")
        return None

    def _get_headers(self) -> Dict[str, str]:
        """Obtiene headers con token actual"""
        return {
            "Authorization": f"Bearer {self._token}",
            "Content-Type": "application/json"
        }

    def _needs_refresh(self) -> bool:
        """Verifica si necesita refrescar la caché"""
        if not self._last_fetch:
            return True
        return (datetime.now() - self._last_fetch).total_seconds() > self._cache_ttl

    def obtener_horarios(self, force_refresh: bool = False) -> List[Dict]:
        """Obtiene todos los horarios de la API (con caché)"""
        if not force_refresh and not self._needs_refresh() and self._horarios_cache:
            return self._horarios_cache
        
        if not self._token:
            self.autenticar()
            if not self._token:
                return []
        
        url = f"{self.base_url}/api/schedules"
        try:
            response = requests.get(
                url,
                headers=self._get_headers(),
                timeout=self.timeout,
                verify=False
            )
            
            if response.status_code == 200:
                self._horarios_cache = response.json()
                self._last_fetch = datetime.now()
                print(f"✅ {len(self._horarios_cache)} horarios obtenidos de la API")
                return self._horarios_cache
            else:
                print(f"❌ Error al obtener horarios: {response.status_code}")
                return []
                
        except Exception as e:
            print(f"❌ Excepción al obtener horarios: {e}")
            return []

    def obtener_permisos(self, force_refresh: bool = False) -> List[Dict]:
        """Obtiene todos los permisos de la API (con caché)"""
        if not force_refresh and not self._needs_refresh() and self._permisos_cache:
            return self._permisos_cache
        
        if not self._token:
            self.autenticar()
            if not self._token:
                return []
        
        url = f"{self.base_url}/api/permissions/my-permissions/"
        try:
            response = requests.get(
                url,
                headers=self._get_headers(),
                timeout=self.timeout,
                verify=False
            )
            
            if response.status_code == 200:
                data = response.json()
                # Extraer lista de permisos según estructura de la API
                if isinstance(data, dict) and 'allPermissions' in data:
                    permisos_lista = data['allPermissions']
                elif isinstance(data, list):
                    permisos_lista = data
                else:
                    permisos_lista = []
                
                self._permisos_cache = permisos_lista
                self._last_fetch = datetime.now()
                print(f"✅ {len(permisos_lista)} permisos obtenidos de la API")
                return permisos_lista
            else:
                print(f"❌ Error al obtener permisos: {response.status_code}")
                return []
                
        except Exception as e:
            print(f"❌ Excepción al obtener permisos: {e}")
            return []

    def obtener_horario_usuario(self, user_id: str, fecha: datetime) -> Tuple[str, str]:
        """Obtiene horario específico de usuario con fallback a valores por defecto"""
        horarios = self.obtener_horarios()
        user_id_str = str(user_id)
        
        for horario in horarios:
            user_data = horario.get('user', {})
            if str(user_data.get('number_id', '')) == user_id_str:
                dia_semana = fecha.strftime('%A').lower()
                dias_map = {
                    'monday': 'monday', 'tuesday': 'tuesday', 'wednesday': 'wednesday',
                    'thursday': 'thursday', 'friday': 'friday', 'saturday': 'saturday'
                }
                
                dia_key = dias_map.get(dia_semana)
                if dia_key:
                    entrada = horario.get(f'{dia_key}_start', '08:00:00')
                    salida = horario.get(f'{dia_key}_end', '17:00:00')
                    return entrada or "08:00:00", salida or "17:00:00"
        
        return "08:00:00", "17:00:00"  # Valores por defecto

    def obtener_permisos_usuario_fecha(self, user_id: str, fecha: datetime) -> List[Dict]:
        """Obtiene permisos de un usuario en fecha específica"""
        permisos = self.obtener_permisos()
        permisos_dia = []
        user_id_str = str(user_id)
        fecha_date = fecha.date()
        
        for permiso in permisos:
            # Verificar que sea del usuario y esté aprobado
            user_data = permiso.get('user', {})
            if (str(user_data.get('number_id', '')) == user_id_str and 
                permiso.get('status') == 'Aprobado'):
                
                start_date_str = permiso.get('start_date_time', '')
                end_date_str = permiso.get('end_date_time', '')
                
                if start_date_str and end_date_str:
                    try:
                        start_date = datetime.fromisoformat(
                            start_date_str.replace('Z', '+00:00')
                        ).date()
                        end_date = datetime.fromisoformat(
                            end_date_str.replace('Z', '+00:00')
                        ).date()
                        
                        if start_date <= fecha_date <= end_date:
                            permisos_dia.append({
                                "permission_id": permiso.get('id'),
                                "start_time": start_date_str[11:19] if len(start_date_str) > 19 else "09:00:00",
                                "end_time": end_date_str[11:19] if len(end_date_str) > 19 else "17:00:00",
                                "reason": permiso.get('reason', 'Permiso aprobado'),
                                "type": permiso.get('typePermission', {}).get('type', 'Permiso')
                            })
                    except Exception as e:
                        print(f"⚠️ Error procesando fecha de permiso: {e}")
        
        return permisos_dia

    def enviar_registros_asistencia(self, registros: List[Dict]) -> bool:
        """Envía registros de asistencia a la API en lotes"""
        if not registros:
            print("⚠️ No hay registros para enviar")
            return True
        
        if not self._token:
            self.autenticar()
            if not self._token:
                return False
        
        url = f"{self.base_url}/api/attendance-reports/bulk-create"
        headers = self._get_headers()
        
        print(f"🌐 Enviando {len(registros)} registros a la API...")
        
        # Validar y limpiar registros
        registros_validos = [r for r in registros if self._validar_registro_api(r)]
        
        if not registros_validos:
            print("❌ No hay registros válidos para enviar")
            return False
        
        # Enviar en lotes
        exitosos = 0
        total_lotes = (len(registros_validos) + self.batch_size - 1) // self.batch_size
        
        for i in range(0, len(registros_validos), self.batch_size):
            lote_num = (i // self.batch_size) + 1
            lote = registros_validos[i:i + self.batch_size]
            
            print(f"📤 Enviando lote {lote_num}/{total_lotes} ({len(lote)} registros)...")
            
            try:
                response = requests.post(
                    url,
                    json=lote,
                    headers=headers,
                    timeout=30,
                    verify=False
                )
                
                if response.status_code in [200, 201]:
                    exitosos += len(lote)
                    print(f"✅ Lote {lote_num} enviado correctamente")
                else:
                    print(f"❌ Error en lote {lote_num}: {response.status_code}")
                    # Reintento individual
                    exitosos += self._enviar_individualmente(lote, headers, url)
                    
            except requests.exceptions.Timeout:
                print(f"⏰ Timeout en lote {lote_num}")
            except Exception as e:
                print(f"❌ Error en lote {lote_num}: {e}")
        
        porcentaje_exito = (exitosos / len(registros_validos)) * 100
        print(f"📊 Resumen: {exitosos}/{len(registros_validos)} registros enviados ({porcentaje_exito:.1f}%)")
        
        return porcentaje_exito >= 80  # Éxito si al menos 80% enviado

    def _enviar_individualmente(self, lote: List[Dict], headers: Dict, url: str) -> int:
        """Envía registros individualmente como fallback"""
        exitosos = 0
        for j, registro in enumerate(lote):
            try:
                response = requests.post(
                    url,
                    json=[registro],
                    headers=headers,
                    timeout=15,
                    verify=False
                )
                if response.status_code in [200, 201]:
                    exitosos += 1
                    print(f"   ✅ Registro {j+1} enviado individualmente")
                else:
                    print(f"   ❌ Registro {j+1}: {response.status_code}")
            except Exception as e:
                print(f"   ❌ Error en registro {j+1}: {e}")
        return exitosos

    def _validar_registro_api(self, registro: Dict) -> bool:
        """Valida registro para API"""
        try:
            if not registro.get("user_id") or registro["user_id"] == 0:
                return False
            
            if not registro.get("attendance_date"):
                return False
            
            # Validar formato de horas
            campos_hora = ["arrival_time", "assigned_arrival_time", "exit_time", 
                          "assigned_exit_time", "total_worked_hours", "out_of_institution_hours"]
            
            for campo in campos_hora:
                valor = registro.get(campo, "00:00:00")
                if not valor or valor is None:
                    registro[campo] = "08:00:00" if campo == "total_worked_hours" else "00:00:00"
                
                # Validar formato HH:MM:SS
                try:
                    partes = str(valor).split(":")
                    if len(partes) != 3:
                        registro[campo] = "08:00:00" if campo == "total_worked_hours" else "00:00:00"
                    else:
                        int(partes[0]), int(partes[1]), int(partes[2])
                except:
                    registro[campo] = "08:00:00" if campo == "total_worked_hours" else "00:00:00"
            
            if registro.get("total_worked_hours") == "00:00:00":
                return False
                
            return True
            
        except Exception as e:
            print(f"⚠️ Error validando registro para API: {e}")
            return False

    def subir_archivo_excel(self, file_path: str) -> bool:
        """Sube archivo Excel a la API"""
        if not self._token:
            self.autenticar()
            if not self._token:
                return False
        
        url = f"{self.base_url}/api/attendance-reports/upload-excel"
        headers = {"Authorization": f"Bearer {self._token}"}
        
        current_date = datetime.now()
        data = {
            "year": str(current_date.year),
            "month": str(current_date.month).zfill(2)
        }
        
        try:
            with open(file_path, 'rb') as f:
                files = {
                    "attendance_excel": (
                        os.path.basename(file_path), 
                        f, 
                        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                    )
                }
                
                response = requests.post(
                    url, 
                    headers=headers, 
                    data=data, 
                    files=files, 
                    timeout=60,
                    verify=False
                )
            
            if response.status_code in [200, 201]:
                print("✅ Archivo Excel subido exitosamente a la API")
                return True
            else:
                print(f"❌ Error al subir Excel: {response.status_code}")
                return False
                
        except Exception as e:
            print(f"❌ Error subiendo archivo Excel: {e}")
            return False

# Instancia global para reutilizar conexiones
api_manager = APIManager()