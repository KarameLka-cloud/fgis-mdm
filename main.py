import re
import sys
# import shutil
# from pathlib import Path
import pandas as pd
from db.db_engine import engine
from db.sql_queries import queries_office_type_dict, queries_template_type_dict
from config import TEMPLATES_DIR, FILES_DIR, base_path, sample_path


def main():

    # ═══════════════════════════════════════════════════════════════
    #  1. Получение списка шаблонов
    # ═══════════════════════════════════════════════════════════════

    excel_files = list(sample_path.glob('*.xls'))

    list_files = {index: excel_file for index,
                  excel_file in enumerate(excel_files, start=1)}

    if not excel_files:
        print(f'В папке {TEMPLATES_DIR} не найдено ни одного .xls файла')
        sys.exit(1)

    # ═══════════════════════════════════════════════════════════════
    #  2. Выбор шаблона из сформированного списка
    # ═══════════════════════════════════════════════════════════════

    print(f"\nВыберите шаблон: \n{'-' * 50}")

    for index, excel_file in enumerate(excel_files, start=1):
        print(f'{index}: {excel_file.name}')

    print("-" * 50)

    user_choice = None

    while True:
        try:
            choice = int(
                input(f'Введите номер шаблона от 1 до {len(excel_files)}: '))

            if choice >= 1 and choice <= len(excel_files):
                user_choice = choice
                break
            else:
                print(f'{"-" * 50}\nШаблон с таким номером не найден\n{"-" * 50}')
        except ValueError:
            print(f'{"-" * 50}\nПожалуйста, введите число\n{"-" * 50}')

    excel_path = list_files[user_choice]
    excel_filename = list_files[user_choice].name

    print(f'{"-" * 50}\nВыбран шаблон: {excel_filename}\n{"-" * 50}')

    # ═══════════════════════════════════════════════════════════════
    #  3. Получение списка кодов отделов из шаблона
    # ═══════════════════════════════════════════════════════════════

    department_codes_from_excel = []

    xls = pd.ExcelFile(excel_path)

    for sheet_name in xls.sheet_names:
        if sheet_name == 'hidden' or sheet_name == 'Справочная информация':
            continue

        department_codes_from_excel.append(sheet_name)

    # print(f'✅ Найдено записей в excel шаблоне: {len(department_codes_from_excel)}\n{"-" * 50}')

    # ═══════════════════════════════════════════════════════════════
    #  4. Получение типа отдела из имени шаблона
    # ═══════════════════════════════════════════════════════════════

    def extract_type_department(excel_filename) -> str | None:
        match = re.search(r'(mfc|urm)', excel_filename)
        return match.group(1) if match else None

    def extract_type_template(excel_filename) -> str | None:
        match = re.search(
            r'(federal|municipal|otherServices|regional)', excel_filename)
        return match.group(1) if match else None

    department_type = extract_type_department(excel_filename)
    template_type = extract_type_template(excel_filename)

    # print(f'Тип отдела: {department_type}')
    # print(f'Тип шаблона: {template_type}')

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

    except Exception as e:
        print(
            f"❌ Ошибка при выполнении запроса для получения кодов отделов: {e}")

    # print(f'✅ Найдено записей в запросе АИС: {len(department_codes_from_ais)}\n{"-" * 50}')

    # ═══════════════════════════════════════════════════════════════
    #  6. Сравнение кодов отделов из шаблона и АИС
    # ═══════════════════════════════════════════════════════════════

    def compare_mixed_lists(list1, list2):
        set1 = set([str(x) for x in list1])
        set2 = set([str(x) for x in list2])

        only_in_first = set1 - set2
        only_in_second = set2 - set1
        common = set1 & set2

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

    # ═══════════════════════════════════════════════════════════════
    #  7. Копирование шаблона в папку файлы для дальнейшего заполнения информацией
    # ═══════════════════════════════════════════════════════════════

    # ═══════════════════════════════════════════════════════════════
    #  8. Получение данных из АИС согласно выбранному шаблону и типу отдела
    # ═══════════════════════════════════════════════════════════════

    data_dict = {}

    try:
        query = queries_template_type_dict['municipal_mfc']

        with engine.connect() as conn:
            result = conn.execute(query)
            rows = result.fetchall()

            data_dict = {item[3]: (item[4:19]) for item in rows}

            for code, data in data_dict.items():
                print(f"{code}: {data}")

            # print(data_dict)
    except Exception as e:
        print(
            f"❌ Ошибка при выполнении запроса для получения данных для заполнения шаблона: {e}")

    # ═══════════════════════════════════════════════════════════════
    #  9. Получение данных из АИС согласно выбранному шаблону и типу отдела
    # ═══════════════════════════════════════════════════════════════

    try:
        xls = pd.ExcelFile(excel_path)
        sheet_name = '5071'
        df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
        services = df.iloc[7:-1, 6:21]

        print(f'{"-" * 50}\nПолучение матрицы из шаблона:')
        print(services)

        # df.iloc[7, 6] = "New data"

        # df.to_excel(xls, sheet_name=sheet_name, index=False, header=False)

    except FileNotFoundError:
        print(f"Файл не найден: {excel_filename}")
        sys.exit(1)
    except Exception as e:
        print(f"Ошибка чтения Excel: {e}")
        sys.exit(1)

    # ═══════════════════════════════════════════════════════════════
    #  10. Запись полученных данных из АИС в шаблон
    # ═══════════════════════════════════════════════════════════════


if __name__ == "__main__":
    main()
