import pandas as pd
import numpy as np
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ===================== НАСТРОЙКИ =====================
EXCEL_FILE = Path("/Users/romanbudnikov/Downloads/Test+LAS2.xlsx")
ROCK_NAMES = {
    10: "Песок",
    11: "Песчаник",
    14: "Глина",
    15: "Алевролит",
    16: "Аргиллит",
    17: "Алевролит",
    24: "Уголь",
    30: "Алевролит_глинистый",
    40: "Песчаник_глинистый",
}
# =====================================================

print("=" * 70)
print("  🔧 ОБНОВЛЕНИЕ СЛОВАРЯ ПОРОД")
print("=" * 70)

wb = load_workbook(EXCEL_FILE)
ws_rock = wb['Коды пород']

thin_border = Border(
    left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
    top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9')
)

# Очищаем старые названия
for row in range(4, ws_rock.max_row + 1):
    ws_rock.cell(row=row, column=2).value = ""

# Заполняем
for code in sorted(ROCK_NAMES.keys()):
    name = ROCK_NAMES[code]
    found = False
    for r in range(4, ws_rock.max_row + 1):
        if ws_rock.cell(row=r, column=1).value == code:
            ws_rock.cell(row=r, column=2).value = name
            found = True
            break
    
    if not found:
        # Добавляем новую строку
        new_row = ws_rock.max_row + 1
        ws_rock.cell(row=new_row, column=1).value = code
        ws_rock.cell(row=new_row, column=1).border = thin_border
        ws_rock.cell(row=new_row, column=2).value = name
        ws_rock.cell(row=new_row, column=2).border = thin_border

wb.save(EXCEL_FILE)

print(f"  ✅ Словарь обновлён: {len(ROCK_NAMES)} пород")
print(f"  💾 Сохранено: {EXCEL_FILE.name}")
print(f"\n  Откройте лист «Планшет» — колонки ROCK1-5 должны показывать названия!")