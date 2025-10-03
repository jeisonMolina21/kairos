import os

# Configuración global para rutas de archivos y directorios
EXCEL_OUTPUT_DIR = "output_excel"
JSON_OUTPUT_DIR = "output_json"

# Crear directorios de salida si no existen
os.makedirs(EXCEL_OUTPUT_DIR, exist_ok=True)
os.makedirs(JSON_OUTPUT_DIR, exist_ok=True)

# Configuración para validaciones semanales
MIN_HOURS_PER_WEEK_SECONDS = 42 * 3600
MIN_DAYS_PER_WEEK = 5
DAYS_OF_WEEK_TO_CHECK = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado"]

# Configuración para la API
API_BASE_URL = "http://10.0.1.14:8000"
API_TIMEOUT = 15  # segundos
API_MAX_RETRIES = 3
API_RETRY_DELAY = 2

# Días de la semana para mapeo con la API
DIAS_SEMANA_API = {
    'monday': 'lunes',
    'tuesday': 'martes', 
    'wednesday': 'miércoles',
    'thursday': 'jueves',
    'friday': 'viernes',
    'saturday': 'sábado'
}