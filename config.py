import sys
from pathlib import Path
from dotenv import dotenv_values

# ═══════════════════════════════════════════════════════════════
#  КОНФИГУРАЦИЯ ПАПОК
# ═══════════════════════════════════════════════════════════════

TEMPLATES_DIR = 'Шаблоны'
FILES_DIR = 'Файлы'


def get_app_dir() -> Path:
    """Папка рядом с exe после сборки или с исходниками при разработке."""
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


# ═══════════════════════════════════════════════════════════════
#  ПУТИ
# ═══════════════════════════════════════════════════════════════

base_path = get_app_dir()
templates_path = base_path / TEMPLATES_DIR
files_path = base_path / FILES_DIR


def ensure_app_dirs() -> None:
    templates_path.mkdir(parents=True, exist_ok=True)
    files_path.mkdir(parents=True, exist_ok=True)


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

config = dotenv_values(base_path / '.env')

DB_USER = config.get('DB_USER')
DB_PASSWORD = config.get('DB_PASSWORD')
DB_HOST = config.get('DB_HOST')
DB_PORT = config.get('DB_PORT')
DB_NAME = config.get('DB_NAME')
