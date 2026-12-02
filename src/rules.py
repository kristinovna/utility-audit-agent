
from calendar import monthrange
from datetime import date, datetime, timedelta

from .excel_reader import normalize_store_id
from .calculator import (
    parse_number,
    calculate_deviation,
    is_exceeded,
)


NORMAL = "В норме"
EXCEEDED = "Превышение"
CLARIFICATION = "Требуется уточнение"


def is_missing(value):
    return value is None or str(value).strip() == ""


def parse_date(value):
    if isinstance(value, datetime):
        return value.date()

    if isinstance(value, date):
        return value

    for fmt in ("%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(
                str(value).strip(), fmt
            ).date()
        except ValueError:
            continue

    raise ValueError(f"Некорректная дата: {value}")


def parse_period(value):
    if isinstance(value, (date, datetime)):
        return value.strftime("%Y-%m")

    for fmt in ("%Y-%m", "%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(
                str(value).strip(), fmt
            ).strftime("%Y-%m")
        except ValueError:
            continue

    raise ValueError(f"Некорректный период: {value}")


def normalize_unit(value):
    if is_missing(value):
        return ""

    return str(value).strip().lower().replace(" ", "")


def select_standard(standards, store_id, period):
    first_day = date.fromisoformat(period + "-01")
    candidates = []

    for standard in standards:
        if normalize_store_id(
            standard.get("ID магазина")
        ) != store_id:
            continue

        if parse_period(
            standard.get("Период")
        ) != period:
            continue

        effective_date = parse_date(
            standard.get("Дата начала действия")
        )

        if effective_date <= first_day:
            candidates.append(
                (effective_date, standard)
            )

    if not candidates:
        return None

    latest_date = max(
        item[0] for item in candidates
    )

    latest = [
        standard
        for effective_date, standard in candidates
        if effective_date == latest_date
    ]

    if len(latest) != 1:
        raise ValueError(
            "Несколько действующих нормативов "
            "с одинаковой датой начала"
        )

    return latest[0]


def check_charge(row, stores, standards, seen, config):
    store_id = normalize_store_id(
        row.get("ID магазина")
    )

    result = {
        "source_row": row["_row_number"],
        "store_id": store_id,
        "period": row.get("Период"),
        "document": row.get("Номер документа"),
        "consumption": row.get("Потребление"),
        "amount": row.get("Сумма без НДС"),
        "standard_consumption": None,
        "standard_amount": None,
        "standard_version": None,
        "consumption_deviation": None,
        "consumption_percent": None,
        "amount_deviation": None,
        "amount_percent": None,
        "status": None,
        "reason": None,
        "rule": None,
        "action": None,
    }

    def finish(rule, status, reason, action=""):
        result.update({
            "rule": rule,
            "status": status,
            "reason": reason,
            "action": action,
        })
        return result

    # Правило 1. Обязательные данные
    required = [
        "ID магазина",
        "Период",
        "Потребление",
    ]

    missing = [
        field for field in required
        if is_missing(row.get(field))
    ]

    if missing:
        return finish(
            1, CLARIFICATION,
            "Нет данных: " + ", ".join(missing),
            "Заполнить обязательные поля"
        )

    try:
        period = parse_period(row["Период"])
        result["period"] = period

        consumption = parse_number(
            row["Потребление"]
        )

        result["consumption"] = consumption

    except ValueError as error:
        return finish(
            1, CLARIFICATION, str(error),
            "Проверить исходные данные"
        )

    # Правило 2. Проверка магазина
    if store_id not in stores:
        return finish(
            2, CLARIFICATION,
            "Магазин не найден",
            "Проверить справочник магазинов"
        )

    # Правило 3. Проверка дублей
    document = row.get("Номер документа")
    charge_type = row.get("Тип начисления")

    if is_missing(document) or is_missing(charge_type):
        return finish(
            3, CLARIFICATION,
            "Нет номера документа или типа начисления",
            "Уточнить реквизиты документа"
        )

    charge_type = str(charge_type).strip().casefold()
    charge_type = charge_type.replace("ё", "е")

    duplicate_key = (
        store_id,
        period,
        str(document).strip(),
        charge_type,
    )

    if duplicate_key in seen:
        return finish(
            3, "Исключение: дубль",
            "Повтор начисления по тому же документу",
            "Проверить повторное начисление"
        )

    seen.add(duplicate_key)

    # Правило 4. Перерасчёт
    if charge_type == "перерасчет":
        return finish(
            4, "Исключение: перерасчёт",
            "Тип начисления — перерасчёт",
            "Проверить перерасчёт вручную"
        )

    if charge_type != "основное":
        return finish(
            4, CLARIFICATION,
            "Неизвестный тип начисления",
            "Уточнить тип начисления"
        )

    # Правило 5. Полнота календарного месяца
    try:
        start = parse_date(
            row.get("Дата начала периода")
        )
        end = parse_date(
            row.get("Дата конца периода")
        )

        first_day = date.fromisoformat(
            period + "-01"
        )

        last_day = first_day.replace(
            day=monthrange(
                first_day.year,
                first_day.month
            )[1]
        )

    except ValueError as error:
        return finish(
            5, CLARIFICATION, str(error),
            "Уточнить даты периода"
        )

    if (
        end < start
        or start < first_day
        or end > last_day
    ):
        return finish(
            5, CLARIFICATION,
            "Даты не соответствуют периоду начисления",
            "Проверить границы периода"
        )

    if start != first_day or end != last_day:
        return finish(
            5, "Исключение: неполный месяц",
            "Период не покрывает календарный месяц",
            "Проверить начисление вручную"
        )

    # Правило 6. Выбор действующего норматива
    try:
        standard = select_standard(
            standards, store_id, period
        )
    except ValueError as error:
        return finish(
            6, CLARIFICATION, str(error),
            "Проверить таблицу нормативов"
        )

    if standard is None:
        return finish(
            6, CLARIFICATION,
            "Нет норматива",
            "Запросить действующий норматив"
        )

    # Правило 7. Единицы измерения
    actual_unit = normalize_unit(
        row.get("Единица измерения")
    )

    standard_unit = normalize_unit(
        standard.get("Единица измерения")
    )

    if (
        not actual_unit
        or actual_unit != standard_unit
        or actual_unit != "квт·ч"
    ):
        return finish(
            7, CLARIFICATION,
            "Несовпадение или неподдерживаемые "
            "единицы измерения: "
            f"{actual_unit or 'нет'} / "
            f"{standard_unit or 'нет'}",
            "Уточнить единицы измерения"
        )

    # Правило 8. Расчёт отклонений
    try:
        amount = parse_number(
            row.get("Сумма без НДС")
        )

        standard_consumption = parse_number(
            standard.get("Норматив потребления")
        )

        standard_amount = parse_number(
            standard.get("Норматив суммы")
        )

        if consumption < 0 or amount < 0:
            raise ValueError(
                "Отрицательное фактическое значение"
            )

        if is_missing(standard.get("Версия")):
            raise ValueError(
                "Не указана версия норматива"
            )

        consumption_delta, consumption_percent = (
            calculate_deviation(
                consumption,
                standard_consumption
            )
        )

        amount_delta, amount_percent = (
            calculate_deviation(
                amount,
                standard_amount
            )
        )

    except ValueError as error:
        return finish(
            8, CLARIFICATION, str(error),
            "Проверить числовые данные и норматив"
        )

    result.update({
        "amount": amount,
        "standard_consumption": standard_consumption,
        "standard_amount": standard_amount,
        "standard_version": standard["Версия"],
        "consumption_deviation": consumption_delta,
        "consumption_percent": consumption_percent,
        "amount_deviation": amount_delta,
        "amount_percent": amount_percent,
    })

    consumption_threshold = config[
        "consumption_threshold_percent"
    ]

    amount_threshold = config[
        "amount_threshold_percent"
    ]

    consumption_flag = is_exceeded(
        consumption_percent,
        consumption_threshold
    )

    amount_flag = is_exceeded(
        amount_percent,
        amount_threshold
    )

    reason = (
        f"Потребление: {consumption} / "
        f"{standard_consumption} кВт·ч "
        f"({consumption_percent:+.2f}%, "
        f"порог {consumption_threshold}%); "
        f"сумма без НДС: {amount} / "
        f"{standard_amount} руб. "
        f"({amount_percent:+.2f}%, "
        f"порог {amount_threshold}%); "
        f"версия: {standard['Версия']}"
    )

    if consumption_flag or amount_flag:
        return finish(
            8, EXCEEDED, reason,
            "Проверить обоснованность начисления"
        )

    return finish(8, NORMAL, reason)


def audit_charges(charges, stores, standards, config):
    store_ids = {
        normalize_store_id(row.get("ID магазина"))
        for row in stores
        if not is_missing(row.get("ID магазина"))
    }

    seen = set()

    return [
        check_charge(
            row, store_ids, standards, seen, config
        )
        for row in charges
    ]
