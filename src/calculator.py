
from decimal import Decimal, InvalidOperation


def parse_number(value):
    if value is None or isinstance(value, bool):
        raise ValueError("Отсутствует числовое значение")

    text = str(value).strip()
    text = text.replace(" ", "")
    text = text.replace("\u00a0", "")
    text = text.replace(",", ".")

    try:
        number = Decimal(text)
    except InvalidOperation:
        raise ValueError(
            f"Некорректное число: {value}"
        ) from None

    if not number.is_finite():
        raise ValueError(
            f"Некорректное число: {value}"
        )

    return number


def calculate_deviation(actual, standard):
    actual = parse_number(actual)
    standard = parse_number(standard)

    if standard <= 0:
        raise ValueError(
            "Норматив должен быть больше нуля"
        )

    absolute = actual - standard
    percent = absolute / standard * Decimal("100")

    return absolute, percent


def is_exceeded(percent, threshold):
    return percent > parse_number(threshold)
