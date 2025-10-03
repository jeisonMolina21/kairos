import requests
import json
from datetime import datetime

# 🔧 Configuración
BASE_URL = "http://10.0.1.14:8000/api"
ADMIN_MAIL = "admin@admin.com"
ADMIN_PASSWORD = "Admin3811"

# 📂 Carpeta para guardar resultados
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

def autenticar():
    url = f"{BASE_URL}/auth/login"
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

def explorar_permissions(token):
    posibles_endpoints = [
            "permissions/my-permissions/",
        
    ]
    
    for endpoint in posibles_endpoints:
        url = f"{BASE_URL}/{endpoint}"
        print(f"\n🔹 Consultando {url} ...")
        try:
            r = requests.get(url, headers=get_headers(token))
            if r.status_code == 200:
                data = r.json()
                print(f"   → Status: {r.status_code}")
                tipo = type(data).__name__
                print(f"   → Tipo de dato: {tipo}")
                if isinstance(data, list) and data:
                    print(f"   → Claves principales: {list(data[0].keys())}")
                elif isinstance(data, dict):
                    print(f"   → Claves principales: {list(data.keys())}")
                else:
                    print("   → Claves principales: N/A")

                # Guardar JSON
                filename = f"{endpoint.replace('/', '_')}_{timestamp}.json"
                with open(filename, "w", encoding="utf-8") as f:
                    json.dump(data, f, indent=2, ensure_ascii=False)
                print(f"   → Guardado en {filename}")

            else:
                print(f"   ❌ Error ({r.status_code}): {r.text}")
        except Exception as e:
            print(f"   ❌ Excepción: {e}")

if __name__ == "__main__":
    token = autenticar()
    if token:
        explorar_permissions(token)
        print("\n✅ Exploración de endpoints de permisos finalizada.")
