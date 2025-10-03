import os
from dataclasses import dataclass
from typing import List, Dict, Any

@dataclass
class APIConfig:
    BASE_URL: str = "http://10.0.1.14:8000"
    ADMIN_MAIL: str = "admin@admin.com"
    ADMIN_PASSWORD: str = "Admin3811"
    TIMEOUT: int = 15
    BATCH_SIZE: int = 10

@dataclass
class FileConfig:
    CEDULAS_TXT: str = "ids.txt"
    EXCEL_OUTPUT_DIR: str = "output_excel"
    JSON_OUTPUT_DIR: str = "output_json"
    BACKUP_DIR: str = "output_json_backup"

@dataclass
class ValidationConfig:
    MIN_HOURS_PER_WEEK_SECONDS: int = 42 * 3600
    MIN_DAYS_PER_WEEK: int = 5
    DAYS_OF_WEEK_TO_CHECK: List[str] = None
    MAX_HOURS_PER_DAY: int = 12 * 3600
    MIN_HOURS_VALID: float = 0.016  # 1 minuto
    MAX_HOURS_VALID: float = 12.0
    
    def __post_init__(self):
        if self.DAYS_OF_WEEK_TO_CHECK is None:
            self.DAYS_OF_WEEK_TO_CHECK = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado"]

# Crear directorios
for directory in [FileConfig.EXCEL_OUTPUT_DIR, FileConfig.JSON_OUTPUT_DIR, FileConfig.BACKUP_DIR]:
    os.makedirs(directory, exist_ok=True)

# Configuración global
API_CONFIG = APIConfig()
FILE_CONFIG = FileConfig()
VALIDATION_CONFIG = ValidationConfig()