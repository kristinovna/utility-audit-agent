
from pathlib import Path
from decimal import Decimal

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment
)
from openpyxl.utils import get_column_letter


COLUMNS = [
    ("ID магазина", "store_id"),
    ("Период", "period"),
    ("Потребление, кВт·ч", "consumption"),
    ("Начислено без НДС, руб.", "amount"),
    ("Норматив, кВт·ч", "standard_consumption"),
    ("Норматив, руб.", "standard_amount"),
    ("Версия норматива", "standard_version"),
    ("Отклонение, кВт·ч", "consumption_deviation"),
    ("Отклонение, % (кВт·ч)", "consumption_percent"),
    ("Отклонение, руб.", "amount_deviation"),
    ("Отклонение, % (руб.)", "amount_percent"),
    ("Статус", "status"),
    ("Обоснование", "reason"),
]


STATUS_COLORS = {
    "В норме": "E2F0D9",
    "Превышение": "FCE4D6",
    "Требуется уточнение": "FFF2CC",
}


def excel_value(value):
    if isinstance(value, Decimal):
        return float(value)

    return value


def append_row(sheet, values):
    sheet.append([
        excel_value(value)
        for value in values
    ])

    for cell in sheet[sheet.max_row]:
        if cell.data_type == "f":
            cell.data_type = "s"


def format_sheet(sheet):
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for cell in sheet[1]:
        cell.fill = PatternFill(
            "solid", fgColor="17365D"
        )
        cell.font = Font(
            color="FFFFFF", bold=True
        )
        cell.alignment = Alignment(
            vertical="center",
            wrap_text=True
        )

    sheet.row_dimensions[1].height = 32

    for column in sheet.columns:
        max_length = max(
            len(str(cell.value or ""))
            for cell in column
        )

        letter = get_column_letter(
            column[0].column
        )

        sheet.column_dimensions[letter].width = min(
            max(max_length + 3, 14), 65
        )

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True
            )

            if isinstance(cell.value, (int, float)):
                cell.number_format = "0.##"


def write_report(results, output_path):
    output_path = Path(output_path)
    output_path.parent.mkdir(
        parents=True, exist_ok=True
    )

    workbook = Workbook()

    # Лист 1. Все проверенные начисления
    deviations = workbook.active
    deviations.title = "Отклонения"

    append_row(
        deviations,
        [header for header, key in COLUMNS]
    )

    for result in results:
        append_row(
            deviations,
            [
                result.get(key)
                for header, key in COLUMNS
            ]
        )

        status_cell = deviations.cell(
            row=deviations.max_row,
            column=12
        )

        color = STATUS_COLORS.get(
            result["status"], "E7E6E6"
        )

        status_cell.fill = PatternFill(
            "solid", fgColor=color
        )

    # Лист 2. Исключения и уточнения
    exceptions = workbook.create_sheet(
        "Реестр исключений"
    )

    append_row(exceptions, [
        "Исходная строка",
        "ID магазина",
        "Период",
        "Номер документа",
        "Статус",
        "Причина",
        "Действие сотрудника",
    ])

    for result in results:
        if result["status"] not in (
            "В норме", "Превышение"
        ):
            append_row(exceptions, [
                result["source_row"],
                result["store_id"],
                result["period"],
                result["document"],
                result["status"],
                result["reason"],
                result["action"],
            ])

    # Лист 3. Журнал решений
    journal = workbook.create_sheet(
        "Журнал решений"
    )

    append_row(journal, [
        "Исходная строка",
        "ID магазина",
        "Период",
        "Номер документа",
        "Номер правила",
        "Статус",
        "Основание",
    ])

    for result in results:
        append_row(journal, [
            result["source_row"],
            result["store_id"],
            result["period"],
            result["document"],
            result["rule"],
            result["status"],
            result["reason"],
        ])

    for sheet in workbook.worksheets:
        format_sheet(sheet)

    workbook.save(output_path)

    return output_path
