from pathlib import Path
from dotenv import dotenv_values

# ═══════════════════════════════════════════════════════════════
#  КОНФИГУРАЦИЯ ПАПОК
# ═══════════════════════════════════════════════════════════════

TEMPLATES_DIR = 'Шаблоны'
FILES_DIR = 'Файлы'

# ═══════════════════════════════════════════════════════════════
#  ПУТИ
# ═══════════════════════════════════════════════════════════════

base_path = Path.cwd()
templates_path = base_path / TEMPLATES_DIR
files_path = base_path / FILES_DIR

# ═══════════════════════════════════════════════════════════════
#  EXCEL КОНФИГУРАЦИЯ
# ═══════════════════════════════════════════════════════════════

# EXCEL_DATA_START_ROW = 7
# EXCEL_DATA_END_ROW = -1
# EXCEL_DATA_START_COL = 6
# EXCEL_DATA_END_COL = 21

# ═══════════════════════════════════════════════════════════════
#  БД КОНФИГУРАЦИЯ
# ═══════════════════════════════════════════════════════════════

config = dotenv_values(".env")

DB_USER = config.get('DB_USER')
DB_PASSWORD = config.get('DB_PASSWORD')
DB_HOST = config.get('DB_HOST')
DB_PORT = config.get('DB_PORT')
DB_NAME = config.get('DB_NAME')
