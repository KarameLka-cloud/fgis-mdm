import re
import sys
import shutil
# import pandas as pd
# from openpyxl import load_workbook
import xlrd
from xlutils.copy import copy
from db.db_engine import engine
from db.sql_queries import queries_office_type_dict, queries_template_type_dict
from config import TEMPLATES_DIR, FILES_DIR, base_path, templates_path, files_path, EXCEL_DATA_START_ROW, EXCEL_DATA_END_ROW, EXCEL_DATA_START_COL, EXCEL_DATA_END_COL


def main():

    # ═══════════════════════════════════════════════════════════════
    #  1. Получение списка шаблонов
    # ═══════════════════════════════════════════════════════════════

    excel_files = list(templates_path.glob('*.xls'))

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

    # xls = pd.ExcelFile(excel_path)

    xls = xlrd.open_workbook(excel_path)

    for sheet_name in xls.sheet_names():
        if sheet_name == 'hidden' or sheet_name == 'Справочная информация':
            continue

        department_codes_from_excel.append(sheet_name)

    print(f'✅ Найдено записей в excel шаблоне: {len(department_codes_from_excel)}\n{"-" * 50}')
    # print(department_codes_from_excel)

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

    print(f'✅ Найдено записей в запросе АИС: {len(department_codes_from_ais)}\n{"-" * 50}')
    # print(department_codes_from_ais)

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
    #  7. Получение данных из АИС согласно выбранному шаблону и типу отдела
    # ═══════════════════════════════════════════════════════════════

    data_dict = {}

    try:
        query = queries_template_type_dict['municipal_mfc']

        with engine.connect() as conn:
            result = conn.execute(query)
            rows = result.fetchall()

            data_dict = {str(item[3]): (item[4:20]) for item in rows}

            print(f'Данных из АИС: {len(data_dict)}')
    except Exception as e:
        print(
            f"❌ Ошибка при выполнении запроса для получения данных для заполнения шаблона: {e}")

    # # ═══════════════════════════════════════════════════════════════
    # #  8. Запись полученных данных из АИС в шаблон
    # # ═══════════════════════════════════════════════════════════════

    # print(data_dict['5071'])

    rb = xlrd.open_workbook(excel_path, formatting_info=True)
    wb = copy(rb)

    for code in department_codes_from_excel:
        sheet_index = department_codes_from_excel.index(code)
        sheet = wb.get_sheet(sheet_index)
        data = data_dict[code][:-1]
        sum = data_dict[code][-1]

        for index, value in enumerate(data, start=6):
            sheet.write(7, index, value)
            sheet.write(8, 19, sum)

    wb.save('files/file_modified.xls')

    # # ═══════════════════════════════════════════════════════════════
    # #  9. !!!
    # # ═══════════════════════════════════════════════════════════════


if __name__ == "__main__":
    main()
