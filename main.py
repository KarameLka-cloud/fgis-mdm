import re
import sys
import shutil
from pathlib import Path
import pandas as pd
from db.db_engine import engine
from db.sql_queries import queries_office_type_dict

# ═══════════════════════════════════════════════════════════════
#  КОНФИГУРАЦИЯ
# ═══════════════════════════════════════════════════════════════

TEMPLATES_DIR = 'templates'

EXCEL_SKIP_ROWS = 6
# FOLDER_COL_INDEX = 0
# FILE_COL_INDEX = 18

# ═══════════════════════════════════════════════════════════════
#  ПУТИ
# ═══════════════════════════════════════════════════════════════

base_path = Path.cwd()
sample_path = base_path / TEMPLATES_DIR

# ═══════════════════════════════════════════════════════════════
#  Основная функция
# ═══════════════════════════════════════════════════════════════


def main():

    # ═══════════════════════════════════════════════════════════════
    #  1. Получение списка шаблонов
    # ═══════════════════════════════════════════════════════════════

    excel_files = list(sample_path.glob('*.xls'))

    if not excel_files:
        print(f'В папке {TEMPLATES_DIR} не найдено ни одного .xls файла')
        sys.exit(1)

    # ═══════════════════════════════════════════════════════════════
    #  2. Выбор шаблона из сформированного списка
    # ═══════════════════════════════════════════════════════════════

    def get_user_choice_templates():
        print('\nВыберите шаблон:')
        print('-' * 50)
        for index, item in enumerate(excel_files):
            print(f'{index + 1}: {item.name}')

        while True:
            try:
                print('-' * 50)
                choice = int(
                    input(f"Введите номер от 1 до {len(excel_files)}: "))
                if choice in range(1, len(excel_files) + 1):
                    return choice - 1
                else:
                    print(f"Пожалуйста, введите от 1 до {len(excel_files)}: ")
                    print('-' * 50)
            except ValueError:
                print("Пожалуйста, введите число\n")

    user_choice = get_user_choice_templates()

    excel_path = excel_files[user_choice]
    excel_filename = excel_files[user_choice].name

    print('-' * 50)
    print(f'Выбран шаблон: {excel_filename}')

    # ═══════════════════════════════════════════════════════════════
    #  3. Получение списка кодов отделов из шаблона
    # ═══════════════════════════════════════════════════════════════

    department_codes_from_excel = []

    xls = pd.ExcelFile(excel_path)

    for item in xls.sheet_names:
        if item == 'hidden' or item == 'Справочная информация':
            continue

        department_codes_from_excel.append(item)

    print('-' * 50)
    print('Список кодов из файла excel:')
    print(department_codes_from_excel)
    print(f"✅ Найдено записей: {len(department_codes_from_excel)}")

    # ═══════════════════════════════════════════════════════════════
    #  4. Получение типа отдела из имени шаблона
    # ═══════════════════════════════════════════════════════════════

    def extract_type(excel_filename):
        match = re.search(r'(mfc|urm)', excel_filename)
        return match.group(1) if match else None

    department_type = extract_type(excel_filename)

    # ═══════════════════════════════════════════════════════════════
    #  5. Получение списка кодов из АИС
    # ═══════════════════════════════════════════════════════════════

    department_codes_from_ais = []

    try:
        query = queries_office_type_dict[department_type]

        with engine.connect() as conn:
            result = conn.execute(query)
            rows = result.fetchall()

            for item in rows:
                department_codes_from_ais.append(str(item[0]))

            print('-' * 50)
            print(department_codes_from_ais)
            print(f"✅ Найдено записей: {len(department_codes_from_ais)}")

    except Exception as e:
        print(f"❌ Ошибка при выполнении запроса: {e}")
    finally:
        engine.dispose()
        print("\n🔌 Соединения закрыты")

    # ═══════════════════════════════════════════════════════════════
    #  6. Сравнение кодов отделов из шаблона и АИС
    # ═══════════════════════════════════════════════════════════════

    def compare_mixed_lists(list1, list2):
        str_list1 = [str(x) for x in list1]
        str_list2 = [str(x) for x in list2]

        set1 = set(str_list1)
        set2 = set(str_list2)

        only_in_first = set1 - set2
        only_in_second = set2 - set1
        common = set1 & set2

        print("-" * 50)
        print(f"Всего элементов в первом списке: {len(list1)}")
        print(f"Всего элементов во втором списке: {len(list2)}")
        print(f"Уникальных в первом: {len(set1)}")
        print(f"Уникальных во втором: {len(set2)}")
        print(f"Совпадает: {len(common)}")

        if not only_in_first and not only_in_second:
            print("✅ Списки содержат одинаковые элементы")
        else:
            if only_in_first:
                print(f"❌ Только в первом списке ({len(only_in_first)}):")
                # Сортируем для удобства чтения
                for item in sorted(only_in_first, key=int):
                    print(f"   • {item}")

                sys.exit(1)

            if only_in_second:
                print(f"❌ Только во втором списке ({len(only_in_second)}):")
                for item in sorted(only_in_second, key=int):
                    print(f"   • {item}")

                sys.exit(1)

        return only_in_first, only_in_second

    compare_mixed_lists(department_codes_from_excel, department_codes_from_ais)


if __name__ == "__main__":
    main()
