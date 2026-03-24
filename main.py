import re
import sys
import shutil
import pandas as pd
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

    if files_path.is_dir():
        print(f"Найдена папка {FILES_DIR}")
    else:
        print(f"Папка не найдена {FILES_DIR}")
        try:
            files_path.mkdir(parents=True, exist_ok=True)
            print(f"Создана папка {FILES_DIR}")
        except OSError as e:
            print(f"Не удалось создать папку: {e}")
            sys.exit(1)
    
    try:
        if excel_path.exists():
            shutil.copy(str(excel_path), str(files_path))
        else:
            print("Excel-файл уже был перемещён или не найден")
    except (shutil.Error, OSError) as e:
        print(f"Не удалось переместить Excel-файл: {e}")

    # copied_file_path = files_path / excel_filename
    # if copied_file_path.exists():
    #     overwrite = input(f"Файл {excel_filename} уже существует. Перезаписать? (y/n): ")
    #     if overwrite.lower() != 'y':
    #         sys.exit(0)
    # shutil.copy2(str(excel_path), str(copied_file_path))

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

            # for code, data in data_dict.items():
            #     print(f"{code}: {data}")

            print(f'Данных из АИС: {len(data_dict)}')
    except Exception as e:
        print(
            f"❌ Ошибка при выполнении запроса для получения данных для заполнения шаблона: {e}")

    # ═══════════════════════════════════════════════════════════════
    #  9. Запись полученных данных из АИС в шаблон
    # ═══════════════════════════════════════════════════════════════

    codes_mfc = list(data_dict.keys())

    # Получаем объект ExcelFile один раз
    # xls = pd.ExcelFile(excel_path)

    # Получаем список имен листов (уже в том формате, как их видит pandas)
    available_sheets = xls.sheet_names
    print(f"Доступные листы: {available_sheets[:10]}")  # Первые 10 для проверки

    # Преобразуем имена листов в множество строк для быстрого поиска
    # available_sheets_set = set(str(sheet) for sheet in available_sheets)

    # Обрабатываем каждый код
    for code_mfc in codes_mfc:
        sn = str(code_mfc)
        print(f'\nОбработка: {sn} (тип: {type(sn)})')
        
        # Проверяем существование листа
        if sn in available_sheets:
            try:
                df = pd.read_excel(xls, sheet_name=sn, header=None)
                # print(f"  ✅ Лист загружен, форма: {df.shape}")
                # print(df.head())  # Показываем первые строки
                services = df.iloc[EXCEL_DATA_START_ROW:EXCEL_DATA_END_ROW, EXCEL_DATA_START_COL:EXCEL_DATA_END_COL]
                print(services)

                df.iloc[7, 6] = "0"
                df.iloc[7, 7] = "0"
                df.iloc[7, 8] = "0"
                df.iloc[7, 9] = "0"
                # df.iloc[7, 10] = ""
                # df.iloc[7, 11] = 0
                # df.iloc[7, 12] = 0
                # df.iloc[7, 13] = ""
                # df.iloc[7, 14] = ""
                # df.iloc[7, 15] = ""
                # df.iloc[7, 16] = ""
                # df.iloc[7, 17] = ""
                # df.iloc[7, 18] = 0
                # df.iloc[7, 19] = 0
                # df.iloc[7, 20] = 0
                # df.iloc[7, 21] = 0

                df.to_excel(xls, sheet_name=sheet_name, index=False, header=False)
            except Exception as e:
                print(f"  ❌ Ошибка при чтении: {e}")
        else:
            print(f"  ⚠️  Лист '{sn}' не найден в Excel")
            print(f"  Проверьте, есть ли среди доступных листов что-то похожее:")
            
            # Ищем похожие имена
            for sheet in available_sheets[:20]:  # Проверяем первые 20
                if str(sheet).strip() == sn:
                    print(f"    Найден точный совпадающий: '{sheet}'")
                elif sn in str(sheet):
                    print(f"    Найдено частичное совпадение: '{sheet}' содержит '{sn}'")

    # codes_mfc = list(data_dict.keys())

    # print(codes_mfc)

    # for code_mfc in codes_mfc:

    #     sn = str(code_mfc)
        
    #     print(f'{sn}: {type(sn)}')

    #     df = pd.read_excel(xls, sheet_name=sn, header=None)

    #     print(df)

        # services = df.iloc[EXCEL_DATA_START_ROW:EXCEL_DATA_END_ROW, EXCEL_DATA_START_COL:EXCEL_DATA_END_COL]
        # print(services)
        
        # print(data_dict['5071'])

        

        # df.iloc[7, 6] = "New data"
        # df.iloc[7, 7] = "New data"
        # df.iloc[7, 8] = "New data"
        # df.iloc[7, 9] = "New data"
        # df.iloc[7, 10] = "New data"
        # df.iloc[7, 11] = "New data"
        # df.iloc[7, 12] = "New data"
        # df.iloc[7, 13] = "New data"
        # df.iloc[7, 14] = "New data"
        # df.iloc[7, 15] = "New data"
        # df.iloc[7, 16] = "New data"
        # df.iloc[7, 17] = "New data"
        # df.iloc[7, 18] = "New data"
        # df.iloc[7, 19] = "New data"
        # df.iloc[7, 20] = "New data"
        # df.iloc[7, 21] = "New data"

        # df.to_excel(xls, sheet_name=sheet_name, index=False, header=False)

        # services = df.iloc[EXCEL_DATA_START_ROW:EXCEL_DATA_END_ROW, EXCEL_DATA_START_COL:EXCEL_DATA_END_COL]
        # print(services)
        # print('-' * 20)

    # for code_mfc in codes_mfc:
    #     sheet_name = code_mfc
    #     print(data_dict[code_mfc])

    # try:
        # xls = pd.ExcelFile(excel_path)
        
        # df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
        
        # codes = data_dict.keys()
        # for code_mfc in codes_mfc:
            # sheet_name = code_mfc
            # print(data_dict[code_mfc])

        
        # services = df.iloc[EXCEL_DATA_START_ROW:EXCEL_DATA_END_ROW, EXCEL_DATA_START_COL:EXCEL_DATA_END_COL]

        # print(f'{"-" * 50}\nПолучение матрицы из шаблона:')
        # print(services)

        # df.iloc[7, 6] = "New data"

        # df.to_excel(xls, sheet_name=sheet_name, index=False, header=False)



    # except FileNotFoundError:
    #     print(f"Файл не найден: {excel_filename}")
    #     sys.exit(1)
    # except Exception as e:
    #     print(f"Ошибка чтения Excel: {e}")
    #     sys.exit(1)

    # ═══════════════════════════════════════════════════════════════
    #  10. !!!
    # ═══════════════════════════════════════════════════════════════


if __name__ == "__main__":
    main()
