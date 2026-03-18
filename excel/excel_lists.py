import os
import sys
import shutil
from pathlib import Path
import pandas as pd

# ═══════════════════════════════════════════════════════════════
#  КОНФИГУРАЦИЯ
# ═══════════════════════════════════════════════════════════════

TEMPLATES_DIR = "Шаблоны"

EXCEL_SKIP_ROWS = 6
FOLDER_COL_INDEX = 0
FILE_COL_INDEX = 18

# ═══════════════════════════════════════════════════════════════
#  ПУТИ
# ═══════════════════════════════════════════════════════════════

base_path = Path.cwd()
sample_path = base_path.parent / TEMPLATES_DIR

excel_files = list(sample_path.glob("*.xls"))

if not excel_files:
    # log_err(f"В папке '{SAMPLE_DIR}' не найдено ни одного .xls файла")
    print(f"В папке '{TEMPLATES_DIR}' не найдено ни одного .xls файла")
    sys.exit(1)

# for path_excel in excel_files:
#   print(f'Имя файла: {path_excel.name}')
#   print(f'Путь до файла: {path_excel}')
#   print("-" * 50)

def get_user_choice_templates():
    print("\nВыберите шаблон:")
    for index, item in enumerate(excel_files):
        print(f'{index + 1}: {item.name}')
    # print("1 - МФЦ")
    # print("2 - ТОСП")
    
    while True:
        try:
            choice = int(input(f"Введите номер от 1 до {len(excel_files)}: "))
            if choice in range(1, len(excel_files) + 1):
                return choice - 1
            else:
                print(f"Пожалуйста, введите от 1 до {len(excel_files)}: ")
        except ValueError:
            print("Пожалуйста, введите число\n")

user_choice = get_user_choice_templates()

excel_path = excel_files[user_choice]
excel_filename = excel_path.name

xls = pd.ExcelFile(excel_path)
sheet_name_list = xls.sheet_names
sheet_name = xls.sheet_names[0]
df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
services = df.iloc[7:68, 4].dropna().tolist()
print(f'Всего услуг: {len(services)}')

for item in services:
    print(f'Наименование услуги: {item}')
    print('-' * 50)

if len(sheet_name_list) != 0:
  print(f'Найдены отделы в шаблоне: {excel_filename}')
  print(f'Всего отделов в шаблоне: {len(sheet_name_list) - 2}')
  for index, item in enumerate(sheet_name_list):
    if (item == 'hidden' or item == 'Справочная информация'):
      continue

    # sheet_name = xls.sheet_names[index]
    # df = pd.read_excel(xls, sheet_name=sheet_name, skiprows=EXCEL_SKIP_ROWS)

    print(f'{index + 1}: код отдела {item}')
else:
  print("Нет")
