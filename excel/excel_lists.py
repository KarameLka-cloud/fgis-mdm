import os
import sys
import shutil
from pathlib import Path
import pandas as pd

# ═══════════════════════════════════════════════════════════════
#  КОНФИГУРАЦИЯ
# ═══════════════════════════════════════════════════════════════

SAMPLE_DIR = "Шаблоны"

EXCEL_SKIP_ROWS = 6
FOLDER_COL_INDEX = 0
FILE_COL_INDEX = 18

# ═══════════════════════════════════════════════════════════════
#  ПУТИ
# ═══════════════════════════════════════════════════════════════

base_path = Path.cwd()
sample_path = base_path.parent / SAMPLE_DIR

excel_files = list(sample_path.glob("*.xls"))

if not excel_files:
    # log_err(f"В папке '{SAMPLE_DIR}' не найдено ни одного .xls файла")
    print(f"В папке '{SAMPLE_DIR}' не найдено ни одного .xls файла")
    sys.exit(1)


excel_path = excel_files[0]
excel_filename = excel_path.name

xls = pd.ExcelFile(excel_path)
sheet_name_list = xls.sheet_names

if len(sheet_name_list) != 0:
  print(f'Найдены отделы в шаблоне {excel_filename}:')
  for index, item in enumerate(sheet_name_list):
    if (item == 'hidden' or item == 'Справочная информация'):
      continue

    # sheet_name = xls.sheet_names[index]
    # df = pd.read_excel(xls, sheet_name=sheet_name, skiprows=EXCEL_SKIP_ROWS)

    print(f'{index}: код отдела {item}')
else:
  print("Нет")
