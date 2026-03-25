import re
import sys
import shutil
from datetime import date
import xlrd
from xlutils.copy import copy
from db.db_engine import engine
from db.sql_queries import queries_office_type_dict, queries_template_type_dict
from config import TEMPLATES_DIR, FILES_DIR, base_path, templates_path, files_path, EXCEL_DATA_START_ROW, EXCEL_DATA_END_ROW, EXCEL_DATA_START_COL, EXCEL_DATA_END_COL

# ═══════════════════════════════════════════════════════════════
#  Основные переменные
# ═══════════════════════════════════════════════════════════════

# templates
list_template_excel_files_in_folder = None
dict_template_excel_files = None
selecting_excel_template_by_user = None

#excel
path_selected_excel_file = None
name_selected_excel_file = None
source_workbook = None
source_workbook_copy = None

# codes
list_department_codes_from_excel = []
list_department_codes_from_ais = []

# type and code from template
department_type = None
template_type = None

# data from ais
dict_data_from_ais = {}


def main():

    # ═══════════════════════════════════════════════════════════════
    #  1. Получение списка шаблонов
    # ═══════════════════════════════════════════════════════════════

    list_template_excel_files_in_folder = list(templates_path.glob('*.xls'))

    if not list_template_excel_files_in_folder:
        print(f'В папке {TEMPLATES_DIR} не найдено ни одного .xls файла')
        sys.exit(1)

    # ═══════════════════════════════════════════════════════════════
    #  2. Выбор шаблона из сформированного списка
    # ═══════════════════════════════════════════════════════════════

    # Преобразование списка шаблонов в словарь
    dict_template_excel_files = {index: excel_file for index,
            excel_file in enumerate(list_template_excel_files_in_folder, start=1)}

    print(f"\nВыберите шаблон: \n{'-' * 50}")

    for index, excel_file in enumerate(list_template_excel_files_in_folder, start=1):
        print(f'{index}: {excel_file.name}')

    print("-" * 50)

    while True:
        try:
            choice = int(
                input(f'Введите номер шаблона от 1 до {len(list_template_excel_files_in_folder)}: '))

            if choice >= 1 and choice <= len(list_template_excel_files_in_folder):
                selecting_excel_template_by_user = choice
                break
            else:
                print(f'{"-" * 50}\nШаблон с таким номером не найден\n{"-" * 50}')
        except ValueError:
            print(f'{"-" * 50}\nПожалуйста, введите число\n{"-" * 50}')

    excel_path = dict_template_excel_files[selecting_excel_template_by_user]
    excel_filename = dict_template_excel_files[selecting_excel_template_by_user].name

    print(f'{"-" * 50}\nВыбран шаблон: {excel_filename}\n{"-" * 50}')

    # ═══════════════════════════════════════════════════════════════
    #  3. Получение списка кодов отделов из шаблона
    # ═══════════════════════════════════════════════════════════════

    source_workbook = xlrd.open_workbook(excel_path, formatting_info=True)

    for sheet_name in source_workbook.sheet_names():
        if sheet_name == 'hidden' or sheet_name == 'Справочная информация':
            continue

        list_department_codes_from_excel.append(sheet_name)

    print(f'✅ Найдено записей в excel шаблоне: {len(list_department_codes_from_excel)}\n{"-" * 50}')
    # print(list_department_codes_from_excel)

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

    try:
        query = queries_office_type_dict[department_type]

        with engine.connect() as conn:
            result = conn.execute(query)
            rows = result.fetchall()

            for item in rows:
                list_department_codes_from_ais.append(str(item[0]))

    except Exception as e:
        print(
            f"❌ Ошибка при выполнении запроса для получения кодов отделов: {e}")

    print(f'✅ Найдено записей в запросе АИС: {len(list_department_codes_from_ais)}\n{"-" * 50}')
    # print(list_department_codes_from_ais)

    # ═══════════════════════════════════════════════════════════════
    #  6. Сравнение кодов отделов из шаблона и АИС
    # ═══════════════════════════════════════════════════════════════

    def compare_mixed_lists(list_from_excel, list_from_ais) -> None:
        set_excel = set([str(x) for x in list_from_excel])
        set_ais = set([str(x) for x in list_from_ais])

        only_in_first = set_excel - set_ais
        only_in_second = set_ais - set_excel
        common = set_excel & set_ais

        print(f"Всего элементов в списке шаблона: {len(list_from_excel)}")
        print(f"Всего элементов в списке АИС: {len(list_from_ais)}")
        print(f"Уникальных в шаблоне: {len(set_excel)}")
        print(f"Уникальных в АИС: {len(set_ais)}")
        print(f"Совпадает: {len(common)}")

        if not only_in_first and not only_in_second:
            print("✅ Списки содержат одинаковые элементы")
        else:
            if only_in_first:
                print(f"❌ Только в списке шаблона ({len(only_in_first)}):")
                for item in sorted(only_in_first, key=int):
                    print(f"   • {item}")

                sys.exit(1)

            if only_in_second:
                print(f"❌ Только в списке АИС ({len(only_in_second)}):")
                for item in sorted(only_in_second, key=int):
                    print(f"   • {item}")

                sys.exit(1)

        # return only_in_first, only_in_second

    compare_mixed_lists(list_department_codes_from_excel, list_department_codes_from_ais)

    # ═══════════════════════════════════════════════════════════════
    #  7. Получение данных из АИС согласно выбранному шаблону и типу отдела
    # ═══════════════════════════════════════════════════════════════

    try:
        query = queries_template_type_dict['municipal_mfc']

        with engine.connect() as conn:
            result = conn.execute(query)
            rows = result.fetchall()

            dict_data_from_ais = {str(item[3]): (item[4:20]) for item in rows}

            print(f'Данных из АИС: {len(dict_data_from_ais)}')
    except Exception as e:
        print(
            f"❌ Ошибка при выполнении запроса для получения данных для заполнения шаблона: {e}")

    # # ═══════════════════════════════════════════════════════════════
    # #  8. Запись полученных данных из АИС в шаблон
    # # ═══════════════════════════════════════════════════════════════

    # print(dict_data_from_ais['5071'])

    source_workbook = xlrd.open_workbook(excel_path, formatting_info=True)
    source_workbook_copy = copy(source_workbook)

    for code in list_department_codes_from_excel:
        sheet_index = list_department_codes_from_excel.index(code)
        sheet = source_workbook_copy.get_sheet(sheet_index)
        data = dict_data_from_ais[code][:-1]
        sum = dict_data_from_ais[code][-1]
        
        # column_values = source_workbook.get_sheet(sheet_index)
        # print(code)
        # print(source_workbook.sheet_by_index(sheet_index))

        for index, value in enumerate(data, start=6):
            sheet.write(7, index, value)
            sheet.write(8, 18, sum)
    
    today = date.today()

    source_workbook_copy.save(f'files/{template_type}_subject_{department_type}_{today.strftime("%d_%m_%Y")}.xls')

    # # ═══════════════════════════════════════════════════════════════
    # #  9. !!!
    # # ═══════════════════════════════════════════════════════════════


if __name__ == "__main__":
    main()
