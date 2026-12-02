
from pathlib import Path

from openpyxl import load_workbook
import xlrd


def read_excel(path, required_columns):
    path = Path(path)

    if not path.is_file():
        raise FileNotFoundError(f"Файл не найден: {path.name}")

    if path.suffix.lower() == ".xlsx":
        workbook = load_workbook(
            path, read_only=True, data_only=True
        )

        try:
            rows = list(
                workbook.active.iter_rows(values_only=True)
            )
        finally:
            workbook.close()

    elif path.suffix.lower() == ".xls":
        workbook = xlrd.open_workbook(str(path))
        sheet = workbook.sheet_by_index(0)
        rows = [
            sheet.row_values(i)
            for i in range(sheet.nrows)
        ]

    else:
        raise ValueError(
            f"Неподдерживаемый формат: {path.suffix}"
        )

    if not rows:
        raise ValueError(f"Пустой файл: {path.name}")

    headers = [
        str(value).strip() if value is not None else ""
        for value in rows[0]
    ]

    named_headers = [header for header in headers if header]

    if len(named_headers) != len(set(named_headers)):
        raise ValueError(
            f"Повторяющиеся заголовки: {path.name}"
        )

    missing = set(required_columns) - set(headers)

    if missing:
        raise ValueError(
            f"{path.name}: отсутствуют колонки: "
            + ", ".join(sorted(missing))
        )

    result = []

    for row_number, row in enumerate(rows[1:], start=2):
        if all(
            value is None or value == ""
            for value in row
        ):
            continue

        record = {
            header: value
            for header, value in zip(headers, row)
            if header
        }

        record["_row_number"] = row_number
        result.append(record)

    return result


def normalize_store_id(value):
    if value is None:
        return None

    if isinstance(value, float) and value.is_integer():
        value = int(value)

    value = str(value).strip().upper()

    if not value:
        return None

    if value.isascii() and value.isdigit():
        return str(int(value))

    return value
