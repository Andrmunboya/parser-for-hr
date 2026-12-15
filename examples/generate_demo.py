"""Generate and validate the portfolio workbook without contacting external services."""

import sys
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import parser


def main():
    rows = [
        ["Демо", "Аналитик", "Аналитик 1С ERP", "Компания A", "Удалённо",
         140000, 180000, "RUB", "месяц", "на руки", "2026-12-01", "Мидл",
         "https://example.com/vacancies/1"],
        ["Демо", "Бизнес-аналитик", "Аналитик 1С (документооборот)", "Компания B", "Москва",
         160000, 200000, "RUB", "месяц", "до налогов", "2026-12-01", "Мидл",
         "https://example.com/vacancies/2"],
        ["Демо", "Аналитик", "Аналитик 1С (производство)", "Компания C", "Казань",
         155000, None, "RUB", "месяц", "на руки", "2026-12-01", "Мидл",
         "https://example.com/vacancies/3"],
    ]
    calculator = [["Аналитик 1С", "Мидл", 18, 180000, 165000, 15000,
                   "Вымышленные данные", "https://example.com/calculator"]]
    status = [["Демо", 0, len(rows), "Вымышленные данные", "2026-12-01"]]
    output = Path(__file__).with_name("report-demo.xlsx")
    with patch.object(parser, "calculator_rows", return_value=calculator):
        parser.save_report(output, rows, status)
    with output.open("rb") as stream:
        workbook = load_workbook(stream)
        try:
            analytics = list(workbook["Аналитика"].values)
            assert analytics[1:] == [("Аналитик 1С", 3, 3, 1, 160000, 1, 180000, 0, None)]
            vacancies = list(workbook["Вакансии"].values)[1:]
            assert [list(row[:13]) for row in vacancies] == rows
            assert [row[13] for row in vacancies] == ["Аналитик 1С"] * 3
            summary = {row[5]: row for row in list(workbook["Сводка"].values)[1:]}
            assert summary["на руки"][6:] == (2, 2, 147500, 1, 180000)
            assert list(workbook["Калькулятор Хабра"].values)[1][2:6] == (18, 180000, 165000, 15000)
        finally:
            workbook.close()
    print(output)


if __name__ == "__main__":
    main()
