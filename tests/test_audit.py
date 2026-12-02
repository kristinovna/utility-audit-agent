
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook

from src.main import run_audit
from src.calculator import calculate_deviation
from src.calculator import is_exceeded


ROOT = Path(__file__).resolve().parents[1]


EXPECTED = [
    ("В норме", 8),
    ("Превышение", 8),
    ("Превышение", 8),
    ("Исключение: дубль", 3),
    ("Исключение: перерасчёт", 4),
    ("Исключение: неполный месяц", 5),
    ("Требуется уточнение", 6),
    ("Требуется уточнение", 7),
    ("Требуется уточнение", 2),
    ("Требуется уточнение", 1),
    ("В норме", 8),
    ("Требуется уточнение", 1),
    ("Требуется уточнение", 1),
    ("В норме", 8),
]


def run_test_audit(output):
    return run_audit(
        ROOT / "data" / "charges.xlsx",
        ROOT / "data" / "standards.xlsx",
        ROOT / "data" / "stores.xlsx",
        ROOT / "config" / "rules.json",
        output,
    )


def test_calculation():
    absolute, percent = calculate_deviation(
        1200, 1000
    )

    assert absolute == 200
    assert percent == 20


def test_threshold_boundary():
    assert not is_exceeded(10, 10)
    assert is_exceeded(10.01, 10)


def test_all_business_rules(tmp_path):
    results, _, _ = run_test_audit(
        tmp_path / "report.xlsx"
    )

    actual = [
        (row["status"], row["rule"])
        for row in results
    ]

    assert actual == EXPECTED


def test_status_counts(tmp_path):
    results, _, _ = run_test_audit(
        tmp_path / "report.xlsx"
    )

    counts = Counter(
        row["status"] for row in results
    )

    assert len(results) == 14
    assert counts["В норме"] == 3
    assert counts["Превышение"] == 2
    assert counts["Требуется уточнение"] == 6

    exceptions = sum(
        count for status, count in counts.items()
        if status.startswith("Исключение:")
    )

    assert exceptions == 3


def test_standard_version(tmp_path):
    results, _, _ = run_test_audit(
        tmp_path / "report.xlsx"
    )

    assert results[0]["standard_version"] == "v2"
    assert results[0]["standard_consumption"] == 1000
    assert results[13]["standard_version"] == "v1"


def test_no_invented_values(tmp_path):
    results, _, _ = run_test_audit(
        tmp_path / "report.xlsx"
    )

    for index in (6, 7, 9, 11, 12):
        row = results[index]

        assert row["standard_consumption"] is None
        assert row["standard_amount"] is None
        assert row["consumption_percent"] is None
        assert row["amount_percent"] is None


def test_report_structure(tmp_path):
    _, path, _ = run_test_audit(
        tmp_path / "report.xlsx"
    )

    workbook = load_workbook(path)

    try:
        assert workbook.sheetnames == [
            "Отклонения",
            "Реестр исключений",
            "Журнал решений",
        ]

        assert workbook["Отклонения"].max_column == 13
        assert workbook["Отклонения"].max_row == 15
        assert workbook["Реестр исключений"].max_row == 10
        assert workbook["Журнал решений"].max_row == 15

    finally:
        workbook.close()


def test_explanations(tmp_path):
    results, _, _ = run_test_audit(
        tmp_path / "report.xlsx"
    )

    assert all(row["reason"] for row in results)

    assert results[1]["consumption_deviation"] == 200
    assert results[1]["consumption_percent"] == 20

    assert results[2]["amount_deviation"] == 1000
    assert results[2]["amount_percent"] == 20


def test_reproducibility(tmp_path):
    snapshots = []

    for index in range(3):
        results, path, summary = run_test_audit(
            tmp_path / f"report_{index}.xlsx"
        )

        workbook = load_workbook(
            path, data_only=True
        )

        try:
            sheets = [
                (sheet.title, list(sheet.values))
                for sheet in workbook.worksheets
            ]

            snapshots.append(
                (results, sheets, summary)
            )

        finally:
            workbook.close()

    assert snapshots[0] == snapshots[1]
    assert snapshots[1] == snapshots[2]


def test_against_expected_workbook(tmp_path):
    results, _, _ = run_test_audit(
        tmp_path / "report.xlsx"
    )

    workbook = load_workbook(
        ROOT / "tests" / "expected_results.xlsx",
        data_only=True
    )

    try:
        expected = list(
            workbook.active.values
        )[1:]
    finally:
        workbook.close()

    actual = [
        (
            row["source_row"],
            row["status"],
            row["rule"],
            row["standard_version"],
            row["consumption_deviation"],
            row["consumption_percent"],
            row["amount_deviation"],
            row["amount_percent"],
        )
        for row in results
    ]

    assert actual == expected
