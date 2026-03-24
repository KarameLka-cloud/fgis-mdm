from pathlib import Path

# ═══════════════════════════════════════════════════════════════
#  КОНФИГУРАЦИЯ
# ═══════════════════════════════════════════════════════════════

TEMPLATES_DIR = 'templates'
FILES_DIR = 'files'

# EXCEL_SKIP_ROWS = 6
# FOLDER_COL_INDEX = 0
# FILE_COL_INDEX = 18

# ═══════════════════════════════════════════════════════════════
#  ПУТИ
# ═══════════════════════════════════════════════════════════════

base_path = Path.cwd()
sample_path = base_path / TEMPLATES_DIR
