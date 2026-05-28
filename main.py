import re
import sys
from datetime import date
import xlrd
from xlutils.copy import copy
from xlwt import XFStyle, Alignment, Pattern, Borders
from db.db_engine import engine
from db.db_get_codes_offices import db_get_codes_offices
from db.db_get_data_from_ais import db_get_data_from_ais
from config import TEMPLATES_DIR, FILES_DIR, templates_path, files_path
from utils.logger import print_section, print_warning, print_success, print_value, print_error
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
template_type = None
office_type_tuple = None

# data from ais
dict_data_from_ais = {}

# Функция для проверки и преобразования значения в число


def convert_to_number(value):
    """Преобразует значение в число, если это возможно"""
    if isinstance(value, (int, float)):
        return value

    if isinstance(value, str):
        # Убираем пробелы и заменяем запятую на точку
        value = value.strip().replace(',', '.')

        # Пробуем преобразовать в целое число
        try:
            if '.' not in value and value.isdigit():
                return int(value)
        except:
            pass

        # Пробуем преобразовать в число с плавающей точкой
        try:
            return float(value)
        except:
            return value

    return value


def get_formatted_style():
    """Создает стиль для ячеек с форматированием и границами"""
    style = XFStyle()

    # Настройка выравнивания
    alignment = Alignment()
    alignment.horz = Alignment.HORZ_CENTER  # По центру по горизонтали
    alignment.vert = Alignment.VERT_TOP     # По верхнему краю по вертикали
    alignment.wrap = 1                      # Перенос строки

    style.alignment = alignment

    # Настройка границ
    borders = Borders()
    borders.left = Borders.THIN      # Тонкая левая граница
    borders.right = Borders.THIN     # Тонкая правая граница
    borders.top = Borders.THIN       # Тонкая верхняя граница
    borders.bottom = Borders.THIN    # Тонкая нижняя граница

    style.borders = borders

    return style


def write_to_sheet_cell(sheet, row, col, value):
    """Записывает значение в ячейку с автоматическим определением типа, форматированием и границами"""
    try:
        # Преобразуем в число, если возможно
        numeric_value = convert_to_number(value)

        # Получаем стиль с форматированием и границами
        style = get_formatted_style()

        # Проверяем, является ли значение числом
        if isinstance(numeric_value, (int, float)):
            sheet.write(row, col, numeric_value, style)
        else:
            text_value = str(value) if value is not None else ''
            sheet.write(row, col, text_value, style)
    except Exception as e:
        print_warning(f"Ошибка при записи в ячейку [{row}, {col}]: {e}")
        sheet.write(row, col, str(value) if value is not None else '')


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

    # Выводим шаблоны список шаблонов для выбора пользователем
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

    # Получаем путь и имя до шаблона
    excel_path = dict_template_excel_files[selecting_excel_template_by_user]
    excel_filename = dict_template_excel_files[selecting_excel_template_by_user].name

    print('\n')
    print_success(f'Выбран шаблон: {excel_filename}')

    # ═══════════════════════════════════════════════════════════════
    #  3. Получение списка кодов отделов из шаблона
    # ═══════════════════════════════════════════════════════════════

    # Формируем список кодов отделов полученный из листов шаблона
    source_workbook = xlrd.open_workbook(excel_path, formatting_info=True)
    try:
        source_workbook = xlrd.open_workbook(excel_path, formatting_info=True)
        print_success(f"Файл успешно открыт: {excel_path}")
    except Exception as e:
        print_error(f"Ошибка при открытии файла {excel_path}: {e}")
        sys.exit(1)

    # Убираем из списка не нужные параметры
    for sheet_name in source_workbook.sheet_names():
        if sheet_name == 'hidden' or sheet_name == 'Справочная информация':
            continue

        list_department_codes_from_excel.append(sheet_name)

    print_success(
        f'Найдено записей в excel шаблоне: {len(list_department_codes_from_excel)}')

    # ═══════════════════════════════════════════════════════════════
    #  4. Получение типа отдела из имени шаблона
    # ═══════════════════════════════════════════════════════════════

    # Из имени шаблона получаем тип отдела
    def extract_type_department(excel_filename) -> str | None:
        match = re.search(r'_([12])_', excel_filename)
        if not match:
            return None

        value = match.group(1)
        mapping = {"1": "mfc", "2": "urm"}
        return (value, mapping.get(value))

    # Из имени шаблона получаем тип шаблона
    def extract_type_template(excel_filename) -> str | None:
        match = re.search(
            r'(federal|municipal|otherServices|regional)', excel_filename)
        return match.group(1) if match else None

    # Сохраняем в отдельные переменные тип отдела и тип шаблона
    office_type_tuple = extract_type_department(excel_filename)
    template_type = extract_type_template(excel_filename)

    # ═══════════════════════════════════════════════════════════════
    #  5. Получение списка кодов из АИС
    # ═══════════════════════════════════════════════════════════════

    # Выполняем запрос для получения информации из БД и сохраняем в отдельный список только коды отделов
    try:
        with engine.connect() as conn:
            query = db_get_codes_offices(office_type_tuple[1])
            result = conn.execute(query)
            rows = result.fetchall()

            for item in rows:
                list_department_codes_from_ais.append(str(item[0]))

    except Exception as e:
        print_error(
            f'Ошибка при выполнении запроса для получения кодов отделов: {e}')
        sys.exit(1)

    print_success(
        f'Найдено записей в запросе АИС: {len(list_department_codes_from_ais)}')

    # ═══════════════════════════════════════════════════════════════
    #  6. Сравнение кодов отделов из шаблона и АИС
    # ═══════════════════════════════════════════════════════════════

    # Сравнение полученной информации об кодах отделов из шаблона и запроса
    def compare_mixed_lists(list_from_excel, list_from_ais) -> None:
        set_excel = set([str(x) for x in list_from_excel])
        set_ais = set([str(x) for x in list_from_ais])

        only_in_excel = set_excel - set_ais
        only_in_ais = set_ais - set_excel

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

    # Выполняем запрос для получения всех услуг связанных с отделом
    try:
        with engine.connect() as conn:
            result = None
            if template_type == 'municipal' and office_type_tuple[1] == 'mfc':
                query = text('SELECT * FROM "mes"."mdm_appeals_municipal"')
                result = conn.execute(query)
            else:
                query, params = db_get_data_from_ais(
                    template_type, office_type_tuple[1])
                result = conn.execute(query, params)

            rows = result.fetchall()

            for row in rows:
                code = str(row[0])
                if code not in dict_data_from_ais:
                    dict_data_from_ais[code] = []
                dict_data_from_ais[code].append(row)

            print_success(f'Данных из АИС для заполнения шаблона получены')
    except Exception as e:
        print_error(
            f'Ошибка при выполнении запроса для получения данных для заполнения шаблона: {e}')
        sys.exit(1)

    # ═══════════════════════════════════════════════════════════════
    #  8. Запись полученных данных из АИС в шаблон
    # ═══════════════════════════════════════════════════════════════

    # Создание копии для дальнейшего изменения
    source_workbook = xlrd.open_workbook(excel_path, formatting_info=True)
    source_workbook_copy = copy(source_workbook)

    # Цикл по отделам
    for code in list_department_codes_from_excel:
        sheet_index = list_department_codes_from_excel.index(code)
        sheet = source_workbook_copy.get_sheet(sheet_index)

        if code not in list(dict_data_from_ais.keys()):
            continue
        else:
            services = dict_data_from_ais[code]

        start_row = 6
        numberOfConsultations = 0

        # Цикл по услугам
        for service in services:
            start_row += 1
            start_col = 6

            # Получаем количество консультаций (последний элемент)
            consultations = service[-1]
            if isinstance(consultations, (int, float)):
                numberOfConsultations += consultations
            elif isinstance(consultations, str):
                try:
                    numberOfConsultations += float(consultations)
                except:
                    pass

            # Цикл по значениям, которые записываются в шаблон
            for idx, item in enumerate(service[3:]):
                if idx < len(service[3:]) - 1:
                    write_to_sheet_cell(sheet, start_row, start_col, item)
                    start_col += 1

        # Добавление суммы консультаций в поле "Общее количество консультаций/обращений"
        total_row = start_row + 1
        write_to_sheet_cell(sheet, total_row, 18, numberOfConsultations)

    print_success(f'Процесс заполнения завершён успешно')

    # ═══════════════════════════════════════════════════════════════
    #  9. Проверка/создание папки files
    # ═══════════════════════════════════════════════════════════════

    # Проверка на папку files
    if files_path.is_dir():
        print_success(f"Найдена папка \"{FILES_DIR}\"")
    else:
        print_warning(f"Папка \"{FILES_DIR}\" не найдена")
        try:
            files_path.mkdir(parents=True, exist_ok=True)
            print_success(f"Создана папка \"{FILES_DIR}\"")
        except OSError as e:
            print_error(f"Не удалось создать папку {FILES_DIR}: {e}")
            sys.exit(1)

    # ═══════════════════════════════════════════════════════════════
    #  10. Сохранение конечного файла
    # ═══════════════════════════════════════════════════════════════

    # Получаем текущую дату
    today = date.today()

    # Сохраняем копию шаблона в которой было произведено заполнение полей
    name_file = f'{template_type}_subject_{office_type_tuple[0]}_{today.strftime("%d_%m_%Y")}.xls'

    try:
        source_workbook_copy.save(
            f'{FILES_DIR}/{name_file}')
        print_success(
            f"Файл успешно сохранён в папку \"{FILES_DIR}\" с именем {name_file}")
    except Exception as e:
        print_error(f"Ошибка при сохранении файла: {e}")


if __name__ == "__main__":
    main()

input("Нажмите Enter, чтобы выйти...")
