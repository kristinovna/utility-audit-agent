
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


ROOT = Path(__file__).resolve().parents[1]

headers = [
    "Исходная строка",
    "Статус",
    "Номер правила",
    "Версия норматива",
    "Отклонение, кВт·ч",
    "Отклонение, % (кВт·ч)",
    "Отклонение, руб.",
    "Отклонение, % (руб.)",
]

rows = [
    [2, "В норме", 8, "v2", 0, 0, 0, 0],
    [3, "Превышение", 8, "v2", 200, 20, 0, 0],
    [4, "Превышение", 8, "v2", 0, 0, 1000, 20],
    [5, "Исключение: дубль", 3],
    [6, "Исключение: перерасчёт", 4],
    [7, "Исключение: неполный месяц", 5],
    [8, "Требуется уточнение", 6],
    [9, "Требуется уточнение", 7],
    [10, "Требуется уточнение", 2],
    [11, "Требуется уточнение", 1],
    [12, "В норме", 8, "v2", 100, 10, 500, 10],
    [13, "Требуется уточнение", 1],
    [14, "Требуется уточнение", 1],
    [15, "В норме", 8, "v1", -100, -5, -500, -5],
]

workbook = Workbook()
sheet = workbook.active
sheet.title = "Эталон"

sheet.append(headers)

for row in rows:
    sheet.append(row)

for cell in sheet[1]:
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="17365D")

for column in "ABCDEFGH":
    sheet.column_dimensions[column].width = 30

sheet.freeze_panes = "A2"
sheet.auto_filter.ref = sheet.dimensions

path = ROOT / "tests" / "expected_results.xlsx"

workbook.save(path)

print(f"Expected results saved: {path}")
