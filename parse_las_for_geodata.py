import lasio
import pandas as pd
import numpy as np
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re

# ===================== ИНФОРМАЦИЯ О ПРОГРАММЕ =====================
PROGRAM_NAME = "LAS Parser"
PROGRAM_VERSION = "0.1.0"
PROGRAM_DESCRIPTION = "Преобразование LAS-файла в Excel"
COPYRIGHT = "© 2026 Budnikov R.A. Budnikov.R.A@Gmail.com"
# ================================================================

# ===================== НАСТРОЙКИ =====================
ENCODING = "cp866"
NULL_VALUE = -9999.0

ROCK_NAMES = {
    10: "Песок", 11: "Песчаник", 14: "Глина", 15: "Алевролит",
    16: "Аргиллит", 17: "Алевролит", 24: "Уголь",
    30: "Алевролит_глинистый", 40: "Песчаник_глинистый",
}

CHAR_CODES = {
    10: "Газопроявление", 8: "Брекчия", 1: "Битуминозность", 15: "Ангидритизация",
}
# =====================================================

def parse_shl(value):
    if pd.isna(value) or value == NULL_VALUE or value == 0.0:
        return 0, 0, 0.0
    s = f"{abs(value):.2f}"
    int_part, frac_part = s.split('.')
    int_str = str(int(int_part))
    frac_val = int(frac_part)
    if len(int_str) >= 3:
        rock = int(int_str[-2:])
        char = int(int_str[:-2]) if len(int_str) > 2 else 0
    else:
        char = 0
        rock = int(int_str)
    return char, rock, float(frac_val)

def parse_other_section(filepath, encoding):
    with open(filepath, 'r', encoding=encoding, errors='replace') as f:
        content = f.read()
    other_match = re.search(r'~Other[^\n]*\n(.*?)(?=\n~[A-Za-z]|\Z)', content, re.DOTALL | re.IGNORECASE)
    if not other_match:
        return {'lba': [], 'stratigraphy': [], 'rocks': [], 'comments': []}
    result = {'lba': [], 'stratigraphy': [], 'rocks': [], 'comments': []}
    for line in other_match.group(1).split('\n'):
        line = line.strip()
        if not line or line.startswith('#') or line.startswith('@'):
            continue
        match = re.match(r'"([^"]*)"\s+([\d.,]+)\s+([\d.,]+)\s+\d+\s+\d+\s+"([^"]*)"', line)
        if not match:
            continue
        dtype = match.group(1).strip()
        depth_from = float(match.group(2).replace(',', '.'))
        depth_to = float(match.group(3).replace(',', '.'))
        value = match.group(4).strip()
        thickness = round(depth_to - depth_from, 2)
        if 'лба' in dtype.lower():
            result['lba'].append({'depth_from': depth_from, 'depth_to': depth_to, 'thickness': thickness, 'value': value})
        elif 'период' in dtype.lower() or 'систем' in dtype.lower():
            index_match = re.search(r'\(([^)]+)\)', value)
            result['stratigraphy'].append({'depth_from': depth_from, 'depth_to': depth_to, 'thickness': thickness, 'name': re.sub(r'\s*\([^)]*\)', '', value).strip(), 'index': index_match.group(1) if index_match else '', 'type': 'Система/Отдел'})
        elif 'свита' in dtype.lower():
            index_match = re.search(r'\(([^)]+)\)', value)
            result['stratigraphy'].append({'depth_from': depth_from, 'depth_to': depth_to, 'thickness': thickness, 'name': re.sub(r'\s*\([^)]*\)', '', value).strip(), 'index': index_match.group(1) if index_match else '', 'type': 'Свита'})
        elif 'пород' in dtype.lower():
            result['rocks'].append({'depth_from': depth_from, 'depth_to': depth_to, 'thickness': thickness, 'value': value})
        else:
            result['comments'].append({'parameter': dtype, 'depth_from': depth_from, 'depth_to': depth_to, 'comment': value})
    return result

def print_copyright():
    """Выводит информацию о программе"""
    print("=" * 50)
    print(f"  {PROGRAM_NAME} v{PROGRAM_VERSION}")
    print(f"  {PROGRAM_DESCRIPTION}")
    print(f"  {COPYRIGHT}")
    print("=" * 50)
    print()

def print_err(text):
    print(f"  ❌ {text}")

def print_ok(text):
    print(f"  ✅ {text}")

def print_info(text):
    print(f"  📝 {text}")

def print_warning(text):
    print(f"  ⚠️  {text}")    

def input_with_cancel(prompt):
    """
    Запрашивает ввод. Если пусто или 0 — возвращает None (отмена).
    Иначе возвращает введённую строку.
    """
    user_input = input(prompt).strip()
    if not user_input or user_input == '0':
        return None
    return user_input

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

def get_save_path(source_path, user_input):
    """
    Определяет путь для сохранения Excel.
    Если user_input пуст — сохраняет рядом с исходным файлом.
    """
    source_path = Path(source_path)
    source_dir = source_path.parent
    
    if not user_input:
        # Авто: рядом с LAS, имя = ИмяLAS.xlsx
        save_path = source_dir / (source_path.stem + ".xlsx")
        return save_path
    
    save_path = Path(user_input)
    
    # Если указано только имя — сохраняем в папку с LAS
    if not save_path.is_absolute() and not save_path.parent.name:
        save_path = source_dir / save_path
    
    # Добавляем расширение .xlsx если нет
    if not save_path.suffix:
        save_path = save_path.with_suffix('.xlsx')
    
    # Проверяем, что папка существует
    if not save_path.parent.exists():
        print_err(f"Папка не существует: {save_path.parent}")
        return None
    
    return save_path

# ===================== ЗАПУСК =====================
def parse_las_file(las_path, save_path):
    """
    Основная функция парсинга LAS → Excel.
    las_path: путь к LAS-файлу
    save_path: путь для сохранения Excel
    """
    print(f"\n  📖 Чтение LAS...")
    las = lasio.read(str(las_path), encoding=ENCODING)
    df = las.df()

    df_full = df.copy()
    df_full.insert(0, 'DEPTH', df_full.index)

    # 2. SHL
    print(f"  🔧 Разбор SHL1-5...")
    shl_cols = ['SHL1', 'SHL2', 'SHL3', 'SHL4', 'SHL5']
    parsed = []
    all_rock_codes = set()
    for _, row in df_full.iterrows():
        p = {'CHARACTERISTIC': 0}
        for i, c in enumerate(shl_cols, 1):
            char, rock, pct = parse_shl(row[c])
            if char > 0: p['CHARACTERISTIC'] = char
            p[f'ROCK{i}'] = rock
            p[f'PERCENT{i}'] = pct
            if rock > 0: all_rock_codes.add(rock)
        parsed.append(p)
    df_parsed = pd.DataFrame(parsed)
    df_final = pd.concat([df_full.reset_index(drop=True), df_parsed], axis=1)

    # 3. Геология
    print(f"  📝 Парсинг ~Other...")
    geo = parse_other_section(las_path, ENCODING)

    # 4. Формируем полный словарь: известные + неизвестные коды
    known = set(ROCK_NAMES.keys())
    unknown = sorted(all_rock_codes - known)
    full_dict = {code: ROCK_NAMES.get(code, "") for code in sorted(all_rock_codes)}

    print(f"  📊 Кодов пород всего: {len(all_rock_codes)} (известно: {len(known)}, новых: {len(unknown)})")

    # ===================== EXCEL =====================
    print(f"\n  📝 Создание Excel...")
    out = Path(save_path)
    wb = Workbook()

    # Стили
    hdr_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True, size=10, name='Calibri')
    rock_fill = PatternFill(start_color="4ECDC4", end_color="4ECDC4", fill_type="solid")
    pct_fill = PatternFill(start_color="FFE66D", end_color="FFE66D", fill_type="solid")
    char_fill = PatternFill(start_color="FF6B6B", end_color="FF6B6B", fill_type="solid")
    geo_fill = PatternFill(start_color="C55A11", end_color="C55A11", fill_type="solid")
    new_code_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")  # жёлтый для новых
    formula_fill = PatternFill(start_color="E0F7FA", end_color="E0F7FA", fill_type="solid")
    border = Border(left=Side('thin','D9D9D9'), right=Side('thin','D9D9D9'), top=Side('thin','D9D9D9'), bottom=Side('thin','D9D9D9'))

    # ===== ЛИСТ 1: КОДЫ ПОРОД =====
    print("  • Коды пород")
    ws_rock = wb.active
    ws_rock.title = "Коды пород"
    ws_rock['A1'] = "КОДЫ ПОРОД"
    ws_rock['A1'].font = Font(bold=True, size=13)
    ws_rock['A2'] = "Жёлтым — новые коды без расшифровки"
    ws_rock['A2'].font = Font(italic=True, size=9, color="999999")
    for i, h in enumerate(["Код", "Название"], 1):
        c = ws_rock.cell(row=3, column=i, value=h)
        c.fill = rock_fill; c.font = Font(bold=True); c.border = border

    for i, code in enumerate(sorted(full_dict.keys()), 4):
        name = full_dict[code]
        cell_code = ws_rock.cell(row=i, column=1, value=code)
        cell_code.border = border
        cell_name = ws_rock.cell(row=i, column=2, value=name)
        cell_name.border = border
        if code in unknown:
            cell_code.fill = new_code_fill
            cell_name.fill = new_code_fill

    ROCK_LAST_ROW = 3 + len(full_dict)
    ws_rock.column_dimensions['A'].width = 10
    ws_rock.column_dimensions['B'].width = 30

    # ===== ЛИСТ 2: ДАННЫЕ =====
    print("  • Данные")
    ws_d = wb.create_sheet("Данные")
    non_shl = [c for c in df_full.columns if c != 'DEPTH' and c not in shl_cols]
    all_cols = ['DEPTH'] + non_shl + ['CHARACTERISTIC'] + [f'ROCK{i}' for i in range(1,6)] + [f'PERCENT{i}' for i in range(1,6)]

    for ci, cn in enumerate(all_cols, 1):
        c = ws_d.cell(row=1, column=ci, value=cn)
        c.fill = hdr_fill; c.font = hdr_font; c.border = border
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    shl_start = len(non_shl) + 2
    for ci in range(shl_start, len(all_cols)+1):
        cn = all_cols[ci-1]
        if cn == 'CHARACTERISTIC': ws_d.cell(row=1, column=ci).fill = char_fill
        elif 'ROCK' in cn: ws_d.cell(row=1, column=ci).fill = rock_fill
        elif 'PERCENT' in cn: ws_d.cell(row=1, column=ci).fill = pct_fill

    for ri, (_, row) in enumerate(df_final.iterrows(), 2):
        for ci, cn in enumerate(all_cols, 1):
            v = row['DEPTH'] if cn == 'DEPTH' else row.get(cn)
            if pd.isna(v) or v == NULL_VALUE: v = None
            elif isinstance(v, (float, np.floating)): v = round(float(v), 2)
            cell = ws_d.cell(row=ri, column=ci, value=v)
            cell.border = border; cell.font = Font(name='Calibri', size=9)

    ws_d.column_dimensions['A'].width = 10
    for ci in range(2, shl_start): ws_d.column_dimensions[get_column_letter(ci)].width = 14
    for ci in range(shl_start, len(all_cols)+1):
        w = 14 if all_cols[ci-1] == 'CHARACTERISTIC' else 10 if 'ROCK' in all_cols[ci-1] else 9
        ws_d.column_dimensions[get_column_letter(ci)].width = w
    ws_d.freeze_panes = 'B2'

    ROCK_COLS_DATA = {}
    for ci, cn in enumerate(all_cols, 1):
        if cn.startswith('ROCK'):
            ROCK_COLS_DATA[cn] = get_column_letter(ci)

    # ===== ЛИСТ 3: ПЛАНШЕТ =====
    print("  • Планшет")
    ws_t = wb.create_sheet("Планшет")

    tablet_cols = [
        'DEPTH', 'СКОРОСТЬ МЕХАНИЧЕСКАЯ', 'ПЛОТНОСТЬ ОБЪЕМНАЯ', 'ПЛОТНОСТЬ МИНЕРАЛОГИЧЕСКАЯ',
        'ПОРИСТОСТЬ', 'ДОЛОМИТ', 'КАЛЬЦИТ', 'НЕРАСТВОРИМЫЙ ОСТАТОК', 'СУММАРНЫЙ ГАЗОАНАЛИЗАТОР',
        'ЭТАН АБС_', 'МЕТАН АБС_', 'ПРОПАН АБС_', 'БУТАН АБС_', 'ПЕНТАН АБС_', 'ВОДОРОД',
        'Ф1', 'Ф2', 'Ф3', 'Ф4', 'Ф5',
        'ROCK1_NAME', 'ROCK2_NAME', 'ROCK3_NAME', 'ROCK4_NAME', 'ROCK5_NAME',
        'PERCENT1', 'PERCENT2', 'PERCENT3', 'PERCENT4', 'PERCENT5',
    ]

    for ci, cn in enumerate(tablet_cols, 1):
        c = ws_t.cell(row=1, column=ci, value=cn)
        c.fill = hdr_fill; c.font = hdr_font; c.border = border
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for ci in range(tablet_cols.index('ROCK1_NAME')+1, tablet_cols.index('PERCENT1')+1):
        ws_t.cell(row=1, column=ci).fill = rock_fill
    for ci in range(tablet_cols.index('PERCENT1')+1, len(tablet_cols)+1):
        ws_t.cell(row=1, column=ci).fill = pct_fill

    for ri, (_, row) in enumerate(df_final.iterrows(), 2):
        for ci, cn in enumerate(tablet_cols, 1):
            if cn.startswith('ROCK') and '_NAME' in cn:
                rock_num = cn.replace('ROCK', '').replace('_NAME', '')
                data_col = ROCK_COLS_DATA[f'ROCK{rock_num}']
                formula = f'=IF(\'Данные\'!{data_col}{ri}=0,"",IFERROR(VLOOKUP(\'Данные\'!{data_col}{ri},\'Коды пород\'!$A$4:$B${ROCK_LAST_ROW},2,FALSE),\'\Данные\'!{data_col}{ri}))'
                cell = ws_t.cell(row=ri, column=ci, value=formula)
                cell.fill = formula_fill
            elif cn == 'DEPTH':
                cell = ws_t.cell(row=ri, column=ci, value=row['DEPTH'])
            elif cn in df_final.columns:
                v = row[cn]
                if pd.isna(v) or v == NULL_VALUE: v = None
                elif isinstance(v, (float, np.floating)): v = round(float(v), 2)
                cell = ws_t.cell(row=ri, column=ci, value=v)
            else:
                cell = ws_t.cell(row=ri, column=ci)
            cell.border = border; cell.font = Font(name='Calibri', size=9)
            if isinstance(cell.value, (int, float)): cell.number_format = '0.00'

    for ci in range(1, len(tablet_cols)+1):
        cn = tablet_cols[ci-1]
        w = 25 if 'NAME' in cn else 9 if 'PERCENT' in cn else 13
        ws_t.column_dimensions[get_column_letter(ci)].width = w
    ws_t.column_dimensions['A'].width = 10
    ws_t.freeze_panes = 'A2'

    # ===== ЛИСТЫ ГЕОЛОГИИ =====
    def write_geo_sheet(wb, title, headers, data, fill, widths):
        ws = wb.create_sheet(title)
        ws.merge_cells(f'A1:{get_column_letter(len(headers))}1')
        ws['A1'] = title.upper()
        ws['A1'].font = Font(bold=True, size=13, color="C55A11")
        for i, h in enumerate(headers, 1):
            c = ws.cell(row=3, column=i, value=h)
            c.fill = geo_fill; c.font = Font(color="FFFFFF", bold=True); c.border = border
        for ri, item in enumerate(data, 4):
            for ci, val in enumerate(item, 1):
                cell = ws.cell(row=ri, column=ci, value=val)
                cell.fill = fill; cell.border = border; cell.font = Font(name='Calibri', size=9)
                if ci == len(headers):
                    cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = 'A4'

    if geo['lba']:
        print("  • ЛБА")
        write_geo_sheet(wb, "ЛБА", ["Глубина ОТ", "Глубина ДО", "Мощность", "Значение"],
                        [[it['depth_from'], it['depth_to'], it['thickness'], it['value']] for it in geo['lba']],
                        PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"), [14,14,12,20])

    if geo['stratigraphy']:
        print("  • Стратиграфия")
        write_geo_sheet(wb, "Стратиграфия", ["Глубина ОТ", "Глубина ДО", "Мощность", "Тип", "Название", "Индекс"],
                        [[it['depth_from'], it['depth_to'], it['thickness'], it['type'], it['name'], it['index']] for it in geo['stratigraphy']],
                        PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid"), [14,14,12,14,35,10])

    if geo['rocks']:
        print("  • Описание пород")
        write_geo_sheet(wb, "Описание пород", ["Глубина ОТ", "Глубина ДО", "Мощность", "Описание"],
                        [[it['depth_from'], it['depth_to'], it['thickness'], it['value']] for it in geo['rocks']],
                        PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"), [14,14,12,80])

    if geo['comments']:
        print("  • Комментарии")
        write_geo_sheet(wb, "Комментарии", ["Параметр", "Глубина ОТ", "Глубина ДО", "Комментарий"],
                        [[it['parameter'], it['depth_from'], it['depth_to'], it['comment']] for it in geo['comments']],
                        PatternFill(start_color="E6E6FA", end_color="E6E6FA", fill_type="solid"), [20,14,14,60])

    # ===== КОДЫ ХАРАКТЕРИСТИК =====
    print("  • Коды характеристик")
    ws_ch = wb.create_sheet("Коды характеристик")
    ws_ch['A1'] = "КОДЫ ХАРАКТЕРИСТИК"
    ws_ch['A1'].font = Font(bold=True, size=13)
    for i, h in enumerate(["Код", "Характеристика"], 1):
        c = ws_ch.cell(row=3, column=i, value=h)
        c.fill = char_fill; c.font = Font(color="FFFFFF", bold=True); c.border = border
    for i, (code, name) in enumerate(sorted(CHAR_CODES.items()), 4):
        ws_ch.cell(row=i, column=1, value=code).border = border
        ws_ch.cell(row=i, column=2, value=name).border = border
    ws_ch.column_dimensions['A'].width = 10
    ws_ch.column_dimensions['B'].width = 30

    # ===== СКВАЖИНА =====
    print("  • Скважина")
    ws_w = wb.create_sheet("Скважина")
    ws_w['A1'] = "СКВАЖИНА"
    ws_w['A1'].font = Font(bold=True, size=14)
    for i, h in enumerate(["Параметр", "Мнемоника", "Значение"], 1):
        c = ws_w.cell(row=3, column=i, value=h)
        c.fill = hdr_fill; c.font = hdr_font; c.border = border
    for ri, item in enumerate(las.well, 4):
        ws_w.cell(row=ri, column=1, value=str(item.descr)[:60] if item.descr else item.mnemonic).border = border
        ws_w.cell(row=ri, column=2, value=item.mnemonic).border = border
        ws_w.cell(row=ri, column=3, value=str(item.value)[:60] if item.value is not None else "").border = border
    ws_w.column_dimensions['A'].width = 40
    ws_w.column_dimensions['B'].width = 15
    ws_w.column_dimensions['C'].width = 55

    # ===== ИНСТРУКЦИЯ =====
    print("  • Инструкция")
    ws_i = wb.create_sheet("Инструкция")
    for i, (text, bold, size) in enumerate([
        ("📋 СТРУКТУРА", True, 14), ("", False, 10),
        ("1. Коды пород — словарь. Жёлтые = новые, без расшифровки", True, 12),
        ("2. Данные — все кривые + коды пород (числа)", True, 12),
        ("3. Планшет — формулы ВПР к листу Данные", True, 12),
        ("4-7. ЛБА, Стратиграфия, Описание пород, Комментарии", True, 12),
        ("8-9. Коды характеристик, Скважина", True, 12),
    ], 1):
        ws_i.cell(row=i, column=1, value=text).font = Font(bold=bold, size=size)
    ws_i.column_dimensions['A'].width = 70

    # ===== СОХРАНЕНИЕ =====
    print(f"\n  💾 Сохранение...")
    wb.save(out)

    print("=" * 70)
    print(f"  ✅ {out.name}")
    print(f"  📊 Листы: {wb.sheetnames}")
    if unknown:
        print(f"  🟡 Новых кодов (жёлтым): {unknown}")


if __name__ == "__main__":
    print_copyright()
    
    search_dir = Path(__file__).parent.resolve()
    
    las_path = prompt_file_path('las', search_dir)
    if las_path is None:
        print_info("Ввод отменён.")
        exit()
    
    while True:
        save_input = input("  Путь для сохранения Excel (Enter = авто): ").strip()
        save_path = get_save_path(las_path, save_input)
        if save_path:
            break
        print_info("Введите другой путь или Enter для авто.")
    
    parse_las_file(las_path, save_path)