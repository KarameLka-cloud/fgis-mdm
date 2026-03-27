import re
import sys
import shutil
from datetime import date
import xlrd
from xlutils.copy import copy
from db.db_engine import engine
from db.sql_queries import queries_office_type_dict
from config import TEMPLATES_DIR, FILES_DIR, base_path, templates_path, files_path, EXCEL_DATA_START_ROW, EXCEL_DATA_END_ROW, EXCEL_DATA_START_COL, EXCEL_DATA_END_COL
from utils.logger import print_section, print_warning, print_success, print_value
from sqlalchemy import text

# ═══════════════════════════════════════════════════════════════
#  Основные переменные
# ═══════════════════════════════════════════════════════════════

# templates
list_template_excel_files_in_folder = None
dict_template_excel_files = None
selecting_excel_template_by_user = None

# excel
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
        print_warning(
            f'В папке {TEMPLATES_DIR} не найдено ни одного .xls файла')
        sys.exit(1)

    # ═══════════════════════════════════════════════════════════════
    #  2. Выбор шаблона из сформированного списка
    # ═══════════════════════════════════════════════════════════════

    # Преобразование списка шаблонов в словарь
    dict_template_excel_files = {index: excel_file for index,
                                 excel_file in enumerate(list_template_excel_files_in_folder, start=1)}

    print_section('Выберите шаблон')

    for index, excel_file in enumerate(list_template_excel_files_in_folder, start=1):
        print_value(excel_file.name, index)

    while True:
        try:
            print('\n')
            choice = int(
                input(f'Введите номер шаблона от 1 до {len(list_template_excel_files_in_folder)}: '))

            if choice >= 1 and choice <= len(list_template_excel_files_in_folder):
                selecting_excel_template_by_user = choice
                break
            else:
                print_warning(f'Шаблон с таким номером не найден')
        except ValueError:
            print_warning(f'Пожалуйста, введите число')

    excel_path = dict_template_excel_files[selecting_excel_template_by_user]
    excel_filename = dict_template_excel_files[selecting_excel_template_by_user].name

    print('\n')
    print_success(f'Выбран шаблон: {excel_filename}')

    # ═══════════════════════════════════════════════════════════════
    #  3. Получение списка кодов отделов из шаблона
    # ═══════════════════════════════════════════════════════════════

    source_workbook = xlrd.open_workbook(excel_path, formatting_info=True)

    for sheet_name in source_workbook.sheet_names():
        if sheet_name == 'hidden' or sheet_name == 'Справочная информация':
            continue

        list_department_codes_from_excel.append(sheet_name)

    print_success(
        f'Найдено записей в excel шаблоне: {len(list_department_codes_from_excel)}')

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
        print_warning(
            f'Ошибка при выполнении запроса для получения кодов отделов: {e}')

    print_success(
        f'Найдено записей в запросе АИС: {len(list_department_codes_from_ais)}')

    # ═══════════════════════════════════════════════════════════════
    #  6. Сравнение кодов отделов из шаблона и АИС
    # ═══════════════════════════════════════════════════════════════

    def compare_mixed_lists(list_from_excel, list_from_ais) -> None:
        set_excel = set([str(x) for x in list_from_excel])
        set_ais = set([str(x) for x in list_from_ais])

        only_in_excel = set_excel - set_ais
        only_in_ais = set_ais - set_excel
        common = set_excel & set_ais

        # print(f"Всего элементов в списке шаблона: {len(list_from_excel)}")
        # print(f"Всего элементов в списке АИС: {len(list_from_ais)}")
        # print(f"Уникальных в шаблоне: {len(set_excel)}")
        # print(f"Уникальных в АИС: {len(set_ais)}")
        # print(f"Совпадает: {len(common)}")

        if not only_in_excel and not only_in_ais:
            print_success("Списки содержат одинаковые коды отделов")
        else:
            if only_in_excel:
                print_warning(
                    f'Только в списке шаблона ({len(only_in_excel)}):')
                for item in sorted(only_in_excel, key=int):
                    print(f"   • {item}")

                sys.exit(1)

            if only_in_ais:
                print_warning(f'Только в списке АИС ({len(only_in_ais)}):')
                for item in sorted(only_in_ais, key=int):
                    print(f"   • {item}")

                sys.exit(1)

    compare_mixed_lists(list_department_codes_from_excel,
                        list_department_codes_from_ais)

    # ═══════════════════════════════════════════════════════════════
    #  7. Получение данных из АИС согласно выбранному шаблону и типу отдела
    # ═══════════════════════════════════════════════════════════════

    try:
        # query = query_data

        arr_codes = []

        with engine.connect() as conn:
            result = conn.execute(
                text('SELECT * FROM "mes"."mdm_appeals"(:param1, :param2)'),
                {'param1': 4, 'param2': 'МФЦ'}
            )
            rows = result.fetchall()

            # for row in rows:
            #     print(row[0])

            # dict_data_from_ais = {str(item[2]): [] for item in rows}

            # for row in rows:
            #     i = str(row[2])
            #     dict_data_from_ais[i].append(row)

            for row in rows:
                code = str(row[0])
                arr_codes.append(code)
                if code not in dict_data_from_ais:
                    dict_data_from_ais[code] = []
                dict_data_from_ais[code].append(row)

            print_success(f'Данных из АИС для заполнения шаблона получены')
    except Exception as e:
        print_warning(
            f'Ошибка при выполнении запроса для получения данных для заполнения шаблона: {e}')

    # print(dict_data_from_ais['5071'])
    # print('5037' in list(set(arr_codes)))

    # ═══════════════════════════════════════════════════════════════
    #  8. Запись полученных данных из АИС в шаблон
    # ═══════════════════════════════════════════════════════════════

    source_workbook = xlrd.open_workbook(excel_path, formatting_info=True)
    source_workbook_copy = copy(source_workbook)

    for code in list_department_codes_from_excel:
        sheet_index = list_department_codes_from_excel.index(code)
        sheet = source_workbook_copy.get_sheet(sheet_index)

        if code not in list(dict_data_from_ais.keys()):
            continue
        else:
            # data = dict_data_from_ais[code][0][3:-1]
            # sum = dict_data_from_ais[code][0][-1]
            data = dict_data_from_ais[code]
            sum = dict_data_from_ais[code]

        # print(code, data)

        # row_data = sheet.col(5)
        # print(row_data)

        # column_values = source_workbook.get_sheet(sheet_index)
        # print(code)
        # print(source_workbook.sheet_by_index(sheet_index))

        start_row = 7

        for item in data:
            slice_data = item[3:-1]
            start_row += 1
            start_col = 6
            # for index, item in enumerate(slice_data, start=6):
            for data in slice_data:
                # print(start_row, start_col)
                sheet.write(start_row, start_col, data)
                start_col += 1

        #     for index, value in enumerate(item, start=6):
        #         print(start_row, index, value)
        #         # sheet.write(start_row, index, value)
        #         start_row += 1
        # #         sheet.write(8, 18, sum)

    today = date.today()

    source_workbook_copy.save(
        f'files/{template_type}_subject_{department_type}_{today.strftime("%d_%m_%Y")}.xls')

    # ═══════════════════════════════════════════════════════════════
    #  9. !!!
    # ═══════════════════════════════════════════════════════════════


if __name__ == "__main__":
    main()
