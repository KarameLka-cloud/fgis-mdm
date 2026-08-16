import re
from datetime import date
from pathlib import Path

import xlrd
from sqlalchemy import text
from xlutils.copy import copy
from xlwt import Alignment, Borders, XFStyle

from config import FILES_DIR, files_path, templates_path
from db.db_engine import engine
from db.db_get_codes_offices import db_get_codes_offices
from db.db_get_data_from_ais import db_get_data_from_ais
from utils.logger import print_error, print_info, print_success, print_warning


class ReportGenerationError(Exception):
    """Ошибка, из‑за которой формирование отчёта нужно остановить."""


def list_templates() -> list[Path]:
    return sorted(templates_path.glob('*.xls'), key=lambda path: path.name.lower())


def convert_to_number(value):
    """Преобразует значение в число, если это возможно"""
    if isinstance(value, (int, float)):
        return value

    if isinstance(value, str):
        value = value.strip().replace(',', '.')

        try:
            if '.' not in value and value.isdigit():
                return int(value)
        except Exception:
            pass

        try:
            return float(value)
        except Exception:
            return value

    return value


def get_formatted_style():
    """Создает стиль для ячеек с форматированием и границами"""
    style = XFStyle()

    alignment = Alignment()
    alignment.horz = Alignment.HORZ_CENTER
    alignment.vert = Alignment.VERT_TOP
    alignment.wrap = 1

    style.alignment = alignment

    borders = Borders()
    borders.left = Borders.THIN
    borders.right = Borders.THIN
    borders.top = Borders.THIN
    borders.bottom = Borders.THIN

    style.borders = borders

    return style


def write_to_sheet_cell(sheet, row, col, value):
    """Записывает значение в ячейку с автоматическим определением типа, форматированием и границами"""
    try:
        numeric_value = convert_to_number(value)
        style = get_formatted_style()

        if isinstance(numeric_value, (int, float)):
            sheet.write(row, col, numeric_value, style)
        else:
            text_value = str(value) if value is not None else ''
            sheet.write(row, col, text_value, style)
    except Exception as e:
        print_warning(f'Ошибка при записи в ячейку [{row}, {col}]: {e}')
        sheet.write(row, col, str(value) if value is not None else '')


def extract_type_department(excel_filename: str) -> tuple[str, str] | None:
    match = re.search(r'_([12])_', excel_filename)
    if not match:
        return None

    value = match.group(1)
    mapping = {'1': 'mfc', '2': 'urm'}
    office_type = mapping.get(value)
    if office_type is None:
        return None
    return (value, office_type)


def extract_type_template(excel_filename: str) -> str | None:
    match = re.search(r'(federal|municipal|otherServices|regional)', excel_filename)
    return match.group(1) if match else None


def compare_mixed_lists(list_from_excel, list_from_ais) -> None:
    set_excel = set([str(x) for x in list_from_excel])
    set_ais = set([str(x) for x in list_from_ais])

    only_in_excel = set_excel - set_ais
    only_in_ais = set_ais - set_excel

    if not only_in_excel and not only_in_ais:
        print_success('Списки содержат одинаковые коды отделов')
        return

    if only_in_excel:
        print_warning(f'Только в списке шаблона ({len(only_in_excel)}):')
        for item in sorted(only_in_excel, key=int):
            print_info(f'   • {item}')
        raise ReportGenerationError('Коды отделов в шаблоне не совпадают с АИС')

    if only_in_ais:
        print_warning(f'Только в списке АИС ({len(only_in_ais)}):')
        for item in sorted(only_in_ais, key=int):
            print_info(f'   • {item}')
        raise ReportGenerationError('Коды отделов в шаблоне не совпадают с АИС')


def generate_report(excel_path: Path) -> Path:
    excel_path = Path(excel_path)
    excel_filename = excel_path.name

    list_department_codes_from_excel: list[str] = []
    list_department_codes_from_ais: list[str] = []
    dict_data_from_ais: dict[str, list] = {}

    print_success(f'Выбран шаблон: {excel_filename}')

    try:
        source_workbook = xlrd.open_workbook(str(excel_path), formatting_info=True)
        print_success(f'Файл успешно открыт: {excel_path}')
    except Exception as e:
        print_error(f'Ошибка при открытии файла {excel_path}: {e}')
        raise ReportGenerationError(str(e)) from e

    for sheet_name in source_workbook.sheet_names():
        if sheet_name == 'hidden' or sheet_name == 'Справочная информация':
            continue
        list_department_codes_from_excel.append(sheet_name)

    print_success(
        f'Найдено записей в excel шаблоне: {len(list_department_codes_from_excel)}'
    )

    office_type_tuple = extract_type_department(excel_filename)
    template_type = extract_type_template(excel_filename)

    if office_type_tuple is None or template_type is None:
        print_error('Не удалось определить тип шаблона или тип отдела из имени файла')
        raise ReportGenerationError('Некорректное имя шаблона')

    try:
        with engine.connect() as conn:
            query = db_get_codes_offices(office_type_tuple[1])
            result = conn.execute(query)
            rows = result.fetchall()

            for item in rows:
                list_department_codes_from_ais.append(str(item[0]))
    except Exception as e:
        print_error(
            f'Ошибка при выполнении запроса для получения кодов отделов: {e}'
        )
        raise ReportGenerationError(str(e)) from e

    print_success(
        f'Найдено записей в запросе АИС: {len(list_department_codes_from_ais)}'
    )

    compare_mixed_lists(list_department_codes_from_excel, list_department_codes_from_ais)

    try:
        with engine.connect() as conn:
            if template_type == 'municipal' and office_type_tuple[1] == 'mfc':
                query = text('SELECT * FROM "mes"."mdm_appeals_municipal"')
                result = conn.execute(query)
            else:
                query, params = db_get_data_from_ais(
                    template_type, office_type_tuple[1]
                )
                result = conn.execute(query, params)

            rows = result.fetchall()

            for row in rows:
                code = str(row[0])
                if code not in dict_data_from_ais:
                    dict_data_from_ais[code] = []
                dict_data_from_ais[code].append(row)

            print_success('Данных из АИС для заполнения шаблона получены')
    except Exception as e:
        print_error(
            f'Ошибка при выполнении запроса для получения данных для заполнения шаблона: {e}'
        )
        raise ReportGenerationError(str(e)) from e

    source_workbook = xlrd.open_workbook(str(excel_path), formatting_info=True)
    source_workbook_copy = copy(source_workbook)

    for code in list_department_codes_from_excel:
        sheet_index = list_department_codes_from_excel.index(code)
        sheet = source_workbook_copy.get_sheet(sheet_index)

        if code not in dict_data_from_ais:
            continue

        services = dict_data_from_ais[code]
        start_row = 6
        number_of_consultations = 0

        for service in services:
            start_row += 1
            start_col = 6

            consultations = service[-1]
            if isinstance(consultations, (int, float)):
                number_of_consultations += consultations
            elif isinstance(consultations, str):
                try:
                    number_of_consultations += float(consultations)
                except Exception:
                    pass

            for idx, item in enumerate(service[3:]):
                if idx < len(service[3:]) - 1:
                    write_to_sheet_cell(sheet, start_row, start_col, item)
                    start_col += 1

        total_row = start_row + 1
        write_to_sheet_cell(sheet, total_row, 18, number_of_consultations)

    print_success('Процесс заполнения завершён успешно')

    if files_path.is_dir():
        print_success(f'Найдена папка "{FILES_DIR}"')
    else:
        print_warning(f'Папка "{FILES_DIR}" не найдена')
        try:
            files_path.mkdir(parents=True, exist_ok=True)
            print_success(f'Создана папка "{FILES_DIR}"')
        except OSError as e:
            print_error(f'Не удалось создать папку {FILES_DIR}: {e}')
            raise ReportGenerationError(str(e)) from e

    today = date.today()
    name_file = (
        f'{template_type}_subject_{office_type_tuple[0]}_{today.strftime("%d_%m_%Y")}.xls'
    )
    output_path = files_path / name_file

    try:
        source_workbook_copy.save(str(output_path))
        print_success(
            f'Файл успешно сохранён в папку "{FILES_DIR}" с именем {name_file}'
        )
    except Exception as e:
        print_error(f'Ошибка при сохранении файла: {e}')
        raise ReportGenerationError(str(e)) from e

    return output_path
