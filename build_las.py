import lasio
import pandas as pd
import numpy as np
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re
import sys
from datetime import datetime

# ===================== ИНФОРМАЦИЯ О ПРОГРАММЕ =====================
PROGRAM_NAME = "LAS Builder"
PROGRAM_VERSION = "0.1.0"
PROGRAM_DESCRIPTION = "СБОРКА LAS-ФАЙЛА ИЗ EXCEL"
COPYRIGHT = "© 2026 Budnikov R.A. Budnikov.R.A@Gmail.com"
# ================================================================

# ===================== НАСТРОЙКИ =====================
ENCODING = "cp866"
NULL_VALUE = -9999.0
DEFAULT_FONT = 10
DEFAULT_COLOR = 16777215
# =====================================================

def print_header(text):
    print(f"\n{'='*70}")
    print(f"  {text}")
    print(f"{'='*70}")

def print_warning(text):
    print(f"  ⚠️  {text}")

def print_ok(text):
    print(f"  ✅ {text}")

def print_err(text):
    print(f"  ❌ {text}")

def print_info(text):
    print(f"  📝 {text}")

# ===================== ПРОВЕРКИ =====================

def check_excel_structure(wb):
    print_header("ПРОВЕРКА СТРУКТУРЫ EXCEL")
    
    required_sheets = ['Данные']
    
    result = {'valid': True, 'warnings': [], 'sheets': {}}
    
    for sheet_name in required_sheets:
        if sheet_name not in wb.sheetnames:
            print_err(f"Лист '{sheet_name}' отсутствует!")
            result['valid'] = False
        else:
            print_ok(f"Лист '{sheet_name}' найден")
            result['sheets'][sheet_name] = wb[sheet_name]
    
    for sheet_name in ['ЛБА', 'Стратиграфия', 'Описание пород', 'Комментарии', 'Коды пород', 'Коды характеристик']:
        if sheet_name in wb.sheetnames:
            print_ok(f"Лист '{sheet_name}' найден")
            result['sheets'][sheet_name] = wb[sheet_name]
    
    if 'Данные' in result['sheets']:
        ws = result['sheets']['Данные']
        headers = [str(ws.cell(row=1, column=c).value) for c in range(1, ws.max_column+1) if ws.cell(row=1, column=c).value]
        
        has_rocks = any('ROCK1' in h for h in headers)
        has_percents = any('PERCENT1' in h for h in headers)
        has_characteristic = 'CHARACTERISTIC' in headers
        
        print_info(f"ROCK1-5: {'да' if has_rocks else 'нет'}")
        print_info(f"PERCENT1-5: {'да' if has_percents else 'нет'}")
        print_info(f"CHARACTERISTIC: {'да' if has_characteristic else 'нет'}")
        
        result['has_shl'] = has_rocks and has_percents
        result['has_characteristic'] = has_characteristic
        
        data_rows = 0
        for row in range(2, ws.max_row + 1):
            if ws.cell(row=row, column=1).value is not None:
                data_rows += 1
        print_info(f"Строк данных: {data_rows}")
        result['data_rows'] = data_rows
    
    geo_found = []
    for sn in ['ЛБА', 'Стратиграфия', 'Описание пород', 'Комментарии']:
        if sn in result['sheets']:
            ws = result['sheets'][sn]
            rows = sum(1 for r in range(4, ws.max_row+1) if ws.cell(row=r, column=1).value is not None)
            if rows > 0:
                geo_found.append(f"{sn} ({rows} зап.)")
    if geo_found:
        print_info(f"Геология: {', '.join(geo_found)}")
    
    return result

def read_data_sheet(ws):
    headers = []
    for c in range(1, ws.max_column + 1):
        h = ws.cell(row=1, column=c).value
        if h:
            headers.append(str(h).strip())
    
    data = []
    for row in range(2, ws.max_row + 1):
        row_data = {}
        has_data = False
        for c, h in enumerate(headers, 1):
            val = ws.cell(row=row, column=c).value
            row_data[h] = val
            if val is not None:
                has_data = True
        if has_data:
            data.append(row_data)
    
    return pd.DataFrame(data), headers

def read_geo_sheet(ws):
    headers = []
    for c in range(1, ws.max_column + 1):
        h = ws.cell(row=3, column=c).value
        if h:
            headers.append(str(h).strip())
    
    data = []
    for row in range(4, ws.max_row + 1):
        row_data = {}
        for c, h in enumerate(headers, 1):
            val = ws.cell(row=row, column=c).value
            row_data[h] = val
        if any(v is not None for v in row_data.values()):
            data.append(row_data)
    
    return data, headers

# ===================== СБОРКА LAS =====================

def build_shl_value(characteristic, rock, percent):
    if pd.isna(rock) or rock == 0 or rock is None:
        return NULL_VALUE
    rock = int(rock)
    percent = float(percent) if not pd.isna(percent) and percent is not None else 0.0
    
    if characteristic and not pd.isna(characteristic) and int(characteristic) > 0:
        char = int(characteristic)
        return char * 100 + rock + percent / 100.0
    else:
        return rock + percent / 100.0

def build_las(excel_path, original_las_path=None, output_path=None):
    print_header("СБОРКА LAS-ФАЙЛА")
    
    wb = load_workbook(excel_path, data_only=True)
    
    check = check_excel_structure(wb)
    if not check['valid']:
        print_err("Структура Excel некорректна.")
        return None
    
    mode = "МОДИФИКАЦИЯ" if original_las_path else "ГЕНЕРАЦИЯ"
    print_info(f"Режим: {mode}")
    
    # Чтение исходного LAS
    original_las = None
    if original_las_path:
        original_las = lasio.read(str(original_las_path), encoding=ENCODING)
        df_new, _ = read_data_sheet(check['sheets']['Данные'])
        depths_new = df_new['DEPTH'].dropna().values
        depths_orig = original_las.df().index.values
        
        if len(depths_new) != len(depths_orig):
            print_warning(f"Строк: Excel={len(depths_new)}, LAS={len(depths_orig)}")
        
        if not np.allclose(depths_new[:min(len(depths_new), len(depths_orig))], 
                          depths_orig[:min(len(depths_new), len(depths_orig))], atol=0.01):
            print_warning("Глубины не совпадают!")
            if input("  Продолжить? (y/n): ").lower() != 'y':
                return None
    
    # Чтение данных
    df_data, headers = read_data_sheet(check['sheets']['Данные'])
    print_ok(f"Прочитано {len(df_data)} строк данных")
    
    # Создание LAS
    if original_las:
        las = original_las
    else:
        las = lasio.LASFile()
    
    # Сборка SHL1-5
    if check['has_shl']:
        print_info("Сборка SHL1-5...")
        for idx, (_, row) in enumerate(df_data.iterrows()):
            char = row.get('CHARACTERISTIC', 0)
            for i in range(1, 6):
                rock_col = f'ROCK{i}'
                pct_col = f'PERCENT{i}'
                rock = row.get(rock_col, 0)
                pct = row.get(pct_col, 0)
                shl_val = build_shl_value(char, rock, pct)
                col_name = f'SHL{i}'
                if col_name in df_data.columns:
                    df_data.at[idx, col_name] = shl_val
    
    # Сборка ~A
    print_info("Сборка секции ~A...")
    
    if original_las:
        curve_order = [c.mnemonic for c in original_las.curves]
    else:
        exclude = ['DEPTH', 'CHARACTERISTIC'] + [f'ROCK{i}' for i in range(1,6)] + [f'PERCENT{i}' for i in range(1,6)]
        curve_order = [h for h in headers if h not in exclude]
    
    data_arrays = []
    for curve_name in curve_order:
        if curve_name in df_data.columns:
            arr = df_data[curve_name].values
            arr = np.where(pd.isna(arr), NULL_VALUE, arr)
            data_arrays.append(arr)
        else:
            data_arrays.append(np.full(len(df_data), NULL_VALUE))
    
    las.data = list(zip(*data_arrays))
    print_ok(f"Записано {len(curve_order)} кривых × {len(df_data)} строк")
    
    # Сборка ~Other
    print_info("Сборка секции ~Other...")
    other_lines = ["# --------------------- ТЕКСТОВЫЕ ДАННЫЕ --------------------- #"]
    
    # ЛБА
    if 'ЛБА' in check['sheets']:
        geo_data, _ = read_geo_sheet(check['sheets']['ЛБА'])
        for item in geo_data:
            df = item.get('Глубина ОТ', 0) or 0
            dt = item.get('Глубина ДО', 0) or 0
            val = item.get('Значение', '')
            if val and str(val).strip():
                other_lines.append(f'"лба" {float(df):.2f} {float(dt):.2f} 0 0 "{val}" 0 0 11 {DEFAULT_COLOR}')
        print_ok(f"  ЛБА: {len(geo_data)} зап.")
    
    # Описание пород
    if 'Описание пород' in check['sheets']:
        geo_data, _ = read_geo_sheet(check['sheets']['Описание пород'])
        for item in geo_data:
            df = item.get('Глубина ОТ', 0) or 0
            dt = item.get('Глубина ДО', 0) or 0
            val = item.get('Описание', '')
            if val and str(val).strip():
                other_lines.append(f'"порода" {float(df):.2f} {float(dt):.2f} 0 0 "{val}" 0 0 12 {DEFAULT_COLOR}')
        print_ok(f"  Описание пород: {len(geo_data)} зап.")
    
    # Комментарии
    if 'Комментарии' in check['sheets']:
        geo_data, _ = read_geo_sheet(check['sheets']['Комментарии'])
        for item in geo_data:
            param = item.get('Параметр', 'комментарии') or 'комментарии'
            df = item.get('Глубина ОТ', 0) or 0
            dt = item.get('Глубина ДО', 0) or 0
            val = item.get('Комментарий', '')
            if val and str(val).strip():
                other_lines.append(f'"{param}" {float(df):.2f} {float(dt):.2f} 0 0 "{val}" 0 0 9 {DEFAULT_COLOR}')
        print_ok(f"  Комментарии: {len(geo_data)} зап.")
    
    # Стратиграфия
    if 'Стратиграфия' in check['sheets']:
        geo_data, _ = read_geo_sheet(check['sheets']['Стратиграфия'])
        for item in geo_data:
            stype = str(item.get('Тип', '')).strip()
            name = str(item.get('Название', '')).strip()
            index = str(item.get('Индекс', '')).strip()
            df = item.get('Глубина ОТ', 0) or 0
            dt = item.get('Глубина ДО', 0) or 0
            
            if name:
                full_name = f"{name} ({index})" if index else name
                if stype == 'Свита':
                    other_lines.append(f'"свита" {float(df):.2f} {float(dt):.2f} 0 0 "{full_name}" 1 0 10 {DEFAULT_COLOR}')
                else:
                    other_lines.append(f'"период_ система" {float(df):.2f} {float(dt):.2f} 0 0 "{full_name}" 1 0 12 {DEFAULT_COLOR}')
        print_ok(f"  Стратиграфия: {len(geo_data)} зап.")
    
    las.other = '\n'.join(other_lines)
    
    # Сохранение
    if output_path:
        output_path = Path(output_path)
    elif original_las_path:
        output_path = Path(original_las_path).with_name(Path(original_las_path).stem + "_modified.las")
    else:
        output_path = Path(excel_path).with_name(Path(excel_path).stem + "_output.las")
    
    with open(output_path, 'w', encoding=ENCODING) as f:
        las.write(f)
    
    print_header("ГОТОВО")
    print_ok(f"LAS сохранён: {output_path}")
    return output_path


# ===================== ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ =====================

def input_with_cancel(prompt):
    """
    Запрашивает ввод. Если пусто или 0 — возвращает None (отмена).
    Иначе возвращает введённую строку.
    """
    user_input = input(prompt).strip()
    if not user_input or user_input == '0':
        return None
    return user_input


def check_excel_for_las(wb):
    """
    Проверяет, пригоден ли Excel для сборки LAS.
    Возвращает словарь с результатами проверок.
    """
    result = {
        'valid': False,          # Итоговая пригодность
        'has_data': False,       # Есть лист Данные с DEPTH
        'has_well': False,       # Есть лист Скважина
        'well_params': {},       # Найденные параметры скважины
        'missing_well': [],      # Отсутствующие параметры
        'warnings': [],          # Предупреждения
        'data_rows': 0,          # Количество строк данных
    }
    
    # Проверка листа "Данные"
    if 'Данные' not in wb.sheetnames:
        result['warnings'].append("Лист 'Данные' не найден")
        return result
    
    ws_data = wb['Данные']
    
    # Проверка колонки DEPTH (строка 1)
    headers = []
    for c in range(1, ws_data.max_column + 1):
        h = ws_data.cell(row=1, column=c).value
        if h:
            headers.append(str(h).strip())
    
    if 'DEPTH' not in headers:
        result['warnings'].append("Колонка DEPTH не найдена в листе 'Данные'")
        return result
    
    # Подсчёт строк данных
    data_rows = 0
    for row in range(2, ws_data.max_row + 1):
        if ws_data.cell(row=row, column=1).value is not None:
            data_rows += 1
    
    if data_rows < 2:
        result['warnings'].append("Недостаточно строк данных (минимум 2)")
        return result
    
    result['has_data'] = True
    result['data_rows'] = data_rows
    
    # Проверка листа "Скважина"
    required_well_params = ['STRT', 'STOP', 'STEP', 'NULL', 'WELL', 'COMP']
    
    if 'Скважина' in wb.sheetnames:
        ws_well = wb['Скважина']
        
        # Собираем параметры (колонка B = мнемоника, колонка C = значение)
        well_params = {}
        for row in range(4, ws_well.max_row + 1):
            mnemo = ws_well.cell(row=row, column=2).value
            value = ws_well.cell(row=row, column=3).value
            if mnemo:
                well_params[str(mnemo).strip()] = value
        
        result['well_params'] = well_params
        
        # Проверяем обязательные параметры
        for param in required_well_params:
            if param not in well_params or well_params[param] is None:
                result['missing_well'].append(param)
        
        if result['missing_well']:
            result['warnings'].append(
                f"В листе 'Скважина' отсутствуют параметры: {', '.join(result['missing_well'])}"
            )
        
        result['has_well'] = True
    else:
        result['missing_well'] = required_well_params.copy()
        result['warnings'].append("Лист 'Скважина' не найден")
    
    result['valid'] = result['has_data']
    return result


def prompt_file_path(file_type, search_dir=None):
    """
    Запрашивает путь к файлу с проверками.
    - Enter + search_dir указана → авто-поиск в search_dir
    - Enter + search_dir не указана → отмена
    - Введён путь к папке → поиск файлов в ней
    - Введён путь к файлу → проверка и возврат
    
    file_type: 'excel' или 'las'
    search_dir: папка для авто-поиска при пустом вводе (обычно папка запуска)
    
    Возвращает Path или None (отмена).
    """
    extensions = {
        'excel': ['.xlsx', '.xlsm'],
        'las': ['.las', '.LAS'],
    }
    exts = extensions[file_type]
    
    def find_files_in_dir(directory):
        """Ищет подходящие файлы в папке, возвращает отсортированный список"""
        files = []
        for ext in exts:
            files.extend(directory.glob(f"*{ext}"))
        return sorted(files)
    
    def choose_from_list(files, directory):
        """Показывает список файлов и предлагает выбрать номер"""
        print_info(f"Найдено {len(files)} файлов в {directory}:")
        for i, f in enumerate(files, 1):
            print(f"    {i}. {f.name}")
        
        while True:
            choice = input_with_cancel(f"  Выберите номер (0 = выход): ")
            if choice is None:
                return None
            try:
                idx = int(choice) - 1
                if 0 <= idx < len(files):
                    return files[idx]
                print_err("Неверный номер!")
            except ValueError:
                print_err("Введите число!")
    
    while True:
        # Формируем подсказку
        if search_dir:
            hint = f"Enter = поиск в {search_dir}, 0 = выход"
        else:
            hint = "0 = выход"
        
        user_input = input_with_cancel(f"  Путь к {file_type.upper()}-файлу или папке ({hint}): ")
        
        # Пустой ввод
        if user_input is None:
            if search_dir:
                files = find_files_in_dir(search_dir)
                if len(files) == 1:
                    print_ok(f"Найден файл: {files[0].name}")
                    return files[0]
                elif len(files) > 1:
                    result = choose_from_list(files, search_dir)
                    if result:
                        return result
                    continue  # Отмена выбора — возвращаемся к вводу
                else:
                    print_err(f"Файлы не найдены в {search_dir}")
                    search_dir = None  # Дальше без авто-поиска
                    continue
            else:
                return None
        
        # Очищаем путь (убираем обратные слеши, если есть)
        user_input = user_input.replace('\\', '/').rstrip('/')
        path = Path(user_input)
        
        # Введена папка
        if path.is_dir():
            files = find_files_in_dir(path)
            if len(files) == 1:
                print_ok(f"Найден файл: {files[0].name}")
                return files[0]
            elif len(files) > 1:
                result = choose_from_list(files, path)
                if result:
                    return result
                continue
            else:
                print_err(f"Подходящие файлы не найдены в {path}")
                print_info(f"Ожидаются: {', '.join(exts)}")
                continue
        
        # Введён файл — проверяем существование и расширение
        if path.exists():
            if path.suffix.lower() in exts:
                return path
            else:
                print_err(f"Неподдерживаемый формат: {path.suffix}")
                print_info(f"Ожидается: {', '.join(exts)}")
                continue
        
        # Файл не существует
        print_err(f"Файл не найден: {path}")
        print_info("Проверьте путь или введите 0 для выхода")

def get_save_path(excel_path, user_input):
    """
    Определяет путь для сохранения LAS.
    Если user_input пуст — сохраняет рядом с Excel с суффиксом _output.
    Если указан — проверяет, что папка существует.
    """
    excel_path = Path(excel_path)
    excel_dir = excel_path.parent
    
    if not user_input:
        # Авто: рядом с Excel, имя = ИмяExcel_output.las
        save_path = excel_dir / (excel_path.stem + "_output.las")
        return save_path
    
    save_path = Path(user_input)
    
    # Если указано только имя — сохраняем в папку с Excel
    if not save_path.is_absolute() and not save_path.parent.name:
        save_path = excel_dir / save_path
    
    # Добавляем расширение .las если нет
    if not save_path.suffix:
        save_path = save_path.with_suffix('.las')
    
    # Проверяем, что папка существует
    if not save_path.parent.exists():
        print_err(f"Папка не существует: {save_path.parent}")
        return None
    
    return save_path


# ===================== ГЛАВНОЕ МЕНЮ (обновлённое) =====================

def main_menu():
    print("  1. Генерация нового LAS из Excel")
    print("  2. Интеграция данных в существующий LAS")
    print("  3. Выход")
    
    choice = input("\n  Ваш выбор (1/2/3): ").strip()
    
    if choice == '1':
        # --- РЕЖИМ ГЕНЕРАЦИИ ---
        print_header("ГЕНЕРАЦИЯ НОВОГО LAS")
        
        # Папка запуска скрипта (для авто-поиска Excel)
        search_dir = Path(__file__).parent.resolve()
        
        excel_path = prompt_file_path('excel', search_dir)
        
        if excel_path is None:
            print_info("Ввод отменён.")
            return main_menu()
                
        # Шаг 3: Проверка структуры Excel
        print_info(f"Проверка файла: {excel_path.name}")
        wb = load_workbook(excel_path, data_only=True)
        check = check_excel_for_las(wb)
        
        if not check['valid']:
            print_err("Файл не подходит для сборки LAS:")
            for w in check['warnings']:
                print_err(f"  • {w}")
            input("\n  Нажмите Enter для возврата в меню...")
            return main_menu()
        
        # Шаг 4: Предупреждения
        if check['warnings']:
            print_warning("Обнаружены замечания:")
            for w in check['warnings']:
                print_warning(f"  • {w}")
            
            if check['missing_well']:
                print_info("Параметры скважины будут заполнены значениями по умолчанию.")
            
            confirm = input("  Продолжить сборку? (y/n): ").strip().lower()
            if confirm != 'y':
                return main_menu()
        
        print_ok(f"Файл подходит: {check['data_rows']} строк данных")
        
        # Шаг 5: Путь сохранения
        while True:
            save_input = input("  Путь для сохранения LAS (Enter = авто): ").strip()
            save_path = get_save_path(excel_path, save_input)
            if save_path:
                break
            print_info("Папка не существует. Введите другой путь или Enter для авто.")
        
        # Шаг 6: Сборка LAS
        result = build_las(str(excel_path), None, str(save_path))
        
        if result:
            print_info(f"Готово! Файл сохранён: {result}")
        
        input("\n  Нажмите Enter для возврата в меню...")
        return main_menu()

        
    elif choice == '2':
        # --- РЕЖИМ ИНТЕГРАЦИИ ---
        print_header("ИНТЕГРАЦИЯ В СУЩЕСТВУЮЩИЙ LAS")
        
        # Папка запуска скрипта (для авто-поиска Excel)
        search_dir = Path(__file__).parent.resolve()
        
        # Запрос Excel
        excel_path = prompt_file_path('excel', search_dir)
        if excel_path is None:
            print_info("Ввод отменён.")
            return main_menu()
        
        # Проверка Excel
        wb = load_workbook(excel_path, data_only=True)
        check = check_excel_for_las(wb)
        
        if not check['valid']:
            print_err("Excel-файл не подходит для интеграции")
            input("\n  Нажмите Enter для возврата в меню...")
            return main_menu()
        
        print_ok(f"Excel подходит: {check['data_rows']} строк")
        
        # Запрос LAS (ищем в папке с Excel)
        excel_dir = excel_path.parent
        las_path = prompt_file_path('las', excel_dir)
        if las_path is None:
            print_info("Ввод отменён.")
            return main_menu()
        
        # TODO: проверка LAS (будет добавлена отдельно)
        
        # Путь сохранения
        while True:
            save_input = input("  Путь для сохранения (Enter = авто): ").strip()
            save_path = get_save_path(excel_path, save_input)
            if save_path:
                break
        
        build_las(str(excel_path), str(las_path), str(save_path))
        
        input("\n  Нажмите Enter для возврата в меню...")
        return main_menu()
    
    elif choice == '3':
        print("  Выход.")
    
    else:
        print("  Неверный выбор!")

def print_copyright():
    """Выводит информацию о программе"""
    print("=" * 50)
    print(f"  {PROGRAM_NAME} v{PROGRAM_VERSION}")
    print(f"  {PROGRAM_DESCRIPTION}")
    print(f"  {COPYRIGHT}")
    print("=" * 50)
    print()

# ===================== ТОЧКА ВХОДА =====================
if __name__ == "__main__":
    print_copyright()
    main_menu()