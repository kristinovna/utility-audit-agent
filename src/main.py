
import argparse
import json
import sys

from collections import Counter
from pathlib import Path

from .excel_reader import read_excel
from .rules import audit_charges
from .report_writer import write_report
from .calculator import parse_number


ROOT = Path(__file__).resolve().parents[1]


CHARGE_COLUMNS = [
    "ID магазина",
    "Период",
    "Дата начала периода",
    "Дата конца периода",
    "Номер документа",
    "Тип начисления",
    "Потребление",
    "Единица измерения",
    "Сумма без НДС",
]


STANDARD_COLUMNS = [
    "ID магазина",
    "Период",
    "Норматив потребления",
    "Единица измерения",
    "Норматив суммы",
    "Версия",
    "Дата начала действия",
]


STORE_COLUMNS = [
    "ID магазина",
]


def load_config(path):
    with open(path, encoding="utf-8") as file:
        config = json.load(file)

    for key in (
        "consumption_threshold_percent",
        "amount_threshold_percent"
    ):
        if key not in config:
            raise ValueError(
                f"Отсутствует параметр: {key}"
            )

        if parse_number(config[key]) < 0:
            raise ValueError(
                f"Некорректный порог: {key}"
            )

    return config


def build_summary(results):
    counts = Counter(
        result["status"]
        for result in results
    )

    exceptions = sum(
        count
        for status, count in counts.items()
        if status.startswith("Исключение:")
    )

    reasons = Counter(
        result["reason"]
        for result in results
        if result["status"] not in (
            "В норме", "Превышение"
        )
    )

    lines = [
        "РЕЗУЛЬТАТ ПРОВЕРКИ",
        f"Всего строк: {len(results)}",
        f"В норме: {counts['В норме']}",
        f"Превышений: {counts['Превышение']}",
        f"Исключений: {exceptions}",
        "Требуется уточнение: "
        f"{counts['Требуется уточнение']}",
        "",
        "Причины исключений и уточнений:",
    ]

    for reason, count in sorted(reasons.items()):
        lines.append(f"- {reason}: {count}")

    lines.extend([
        "",
        "УВЕДОМЛЕНИЕ ОТВЕТСТВЕННОМУ СОТРУДНИКУ",
        "",
        "Добрый день!",
        "По результатам проверки начислений "
        "за электроэнергию выявлено "
        f"{counts['Превышение']} строк "
        "с превышением норматива.",
        f"Исключений: {exceptions}.",
        "Строк, требующих уточнения: "
        f"{counts['Требуется уточнение']}.",
        "",
        "Начисления с превышением:",
    ])

    for result in results:
        if result["status"] == "Превышение":
            lines.append(
                f"- Магазин {result['store_id']}, "
                f"период {result['period']}, "
                f"документ {result['document']}: "
                f"{result['reason']}"
            )

    lines.extend([
        "",
        "Просьба проверить указанные начисления "
        "и обработать реестр исключений.",
        "Превышение норматива является сигналом "
        "к проверке, а не доказанной переплатой.",
    ])

    return "\n".join(lines)


def run_audit(
    charges_path,
    standards_path,
    stores_path,
    config_path,
    output_path
):
    config = load_config(config_path)

    charges = read_excel(
        charges_path, CHARGE_COLUMNS
    )

    standards = read_excel(
        standards_path, STANDARD_COLUMNS
    )

    stores = read_excel(
        stores_path, STORE_COLUMNS
    )

    results = audit_charges(
        charges, stores, standards, config
    )

    report_path = write_report(
        results, output_path
    )

    summary = build_summary(results)

    summary_path = report_path.with_suffix(".txt")

    summary_path.write_text(
        summary, encoding="utf-8"
    )

    return results, report_path, summary


def main():
    parser = argparse.ArgumentParser(
        description="Проверка начислений "
                    "за электроэнергию"
    )

    parser.add_argument(
        "--charges",
        type=Path,
        default=ROOT / "data" / "charges.xlsx"
    )

    parser.add_argument(
        "--standards",
        type=Path,
        default=ROOT / "data" / "standards.xlsx"
    )

    parser.add_argument(
        "--stores",
        type=Path,
        default=ROOT / "data" / "stores.xlsx"
    )

    parser.add_argument(
        "--config",
        type=Path,
        default=ROOT / "config" / "rules.json"
    )

    parser.add_argument(
        "--output",
        type=Path,
        default=ROOT / "output" / "report.xlsx"
    )

    args = parser.parse_args()

    try:
        results, report_path, summary = run_audit(
            args.charges,
            args.standards,
            args.stores,
            args.config,
            args.output
        )

    except Exception as error:
        print(
            f"Ошибка: {error}",
            file=sys.stderr
        )
        return 1

    print(summary)
    print(f"\nОтчёт сохранён: {report_path}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
