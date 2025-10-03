import json
import os
from datetime import datetime
from api_client import api_client

def validar_y_limpiar_registro(registro):
    """Valida y limpia un registro para la API"""
    try:
        registro_limpio = registro.copy()
        
        # Validar campos requeridos
        if not registro_limpio.get("user_id") or registro_limpio["user_id"] == 0:
            return None
        
        if not registro_limpio.get("attendance_date"):
            return None
        
        # Asegurar formato válido para horas
        campos_hora = ["arrival_time", "assigned_arrival_time", "exit_time", 
                      "assigned_exit_time", "total_worked_hours", "out_of_institution_hours"]
        
        for campo in campos_hora:
            if not registro_limpio.get(campo) or registro_limpio[campo] is None:
                if campo == "total_worked_hours":
                    registro_limpio[campo] = "08:00:00"
                else:
                    registro_limpio[campo] = "00:00:00"
            
            # Validar formato HH:MM:SS
            try:
                partes = registro_limpio[campo].split(":")
                if len(partes) != 3:
                    registro_limpio[campo] = "08:00:00" if campo == "total_worked_hours" else "00:00:00"
                else:
                    int(partes[0]), int(partes[1]), int(partes[2])
            except:
                registro_limpio[campo] = "08:00:00" if campo == "total_worked_hours" else "00:00:00"
        
        # Asegurar que permissions sea una lista
        if not registro_limpio.get("permissions") or not isinstance(registro_limpio["permissions"], list):
            registro_limpio["permissions"] = []
        
        # Validar que las horas trabajadas no sean cero
        if registro_limpio["total_worked_hours"] == "00:00:00":
            return None
        
        return registro_limpio
        
    except Exception as e:
        print(f"⚠️ Error validando registro: {e}")
        return None

def dividir_en_lotes(registros, tamano_lote=50):
    """Divide los registros en lotes más pequeños"""
    for i in range(0, len(registros), tamano_lote):
        yield registros[i:i + tamano_lote]

def generar_json_personalizado(json_rows, input_path):
    """Envía los registros JSON a la API en lotes más pequeños - SIN BACKUP LOCAL"""
    try:
        print("📤 Enviando datos a la API...")
        
        # Validar y limpiar registros
        registros_limpios = []
        for i, registro in enumerate(json_rows):
            registro_limpio = validar_y_limpiar_registro(registro)
            if registro_limpio:
                registros_limpios.append(registro_limpio)
            else:
                print(f"⚠️ Registro {i} descartado por ser inválido")
        
        print(f"📊 Registros válidos: {len(registros_limpios)}")
        
        if not registros_limpios:
            print("❌ No hay registros válidos para enviar")
            return "no_valid_records"
        
        # Dividir en lotes más pequeños
        lotes = list(dividir_en_lotes(registros_limpios, tamano_lote=30))
        
        print(f"📦 Enviando {len(lotes)} lotes de registros...")
        
        # Enviar cada lote individualmente
        lotes_exitosos = 0
        lotes_fallidos = 0
        
        for i, lote in enumerate(lotes, 1):
            print(f"📦 Enviando lote {i}/{len(lotes)} ({len(lote)} registros)...")
            
            if api_client.send_attendance_data(lote):
                lotes_exitosos += 1
                print(f"✅ Lote {i} enviado exitosamente")
            else:
                lotes_fallidos += 1
                print(f"❌ Error al enviar lote {i}")
        
        # Resumen final
        if lotes_fallidos == 0:
            print("✅ Todos los lotes enviados exitosamente a la API")
            return "api_success"
        elif lotes_exitosos > 0:
            print(f"⚠️ {lotes_exitosos} lotes exitosos, {lotes_fallidos} lotes fallidos")
            return "api_partial_success"
        else:
            print("❌ Todos los lotes fallaron al enviarse")
            return "api_error"
            
    except Exception as e:
        print(f"❌ Error inesperado al enviar archivo JSON a la API: {e}")
        return "api_exception"