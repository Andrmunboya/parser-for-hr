"""Generate and validate the portfolio workbook with synthetic inputs."""

import argparse
import sys
from pathlib import Path
from unittest.mock import Mock, patch

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import parser


def vacancy(id_, source, category, title, low, high, tax, grade, currency="RUB"):
    return [
        source, category, title, f"Демо-компания {id_}", "Удалённо",
        low, high, currency, "месяц", tax, "2026-12-01", grade,
        f"https://example.com/vacancies/{id_}", "", False,
    ]


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--output", type=Path, default=ROOT / "Отчёты" / "Демо Parser for HR.xlsx")
    output = cli.parse_args().output
    hh, habr = "Демо hh.ru", "Демо Хабр"
    net, gross = "на руки", "до налогов"
    rows = [
        vacancy(1, hh, "Аналитик", "Аналитик 1С ERP", 140000, 180000, net, "Мидл"),
        vacancy(2, hh, "Бизнес-аналитик", "Аналитик 1С (документооборот)", 160000, 200000, gross, "Мидл"),
        vacancy(3, hh, "Аналитик", "Аналитик 1С (производство)", 155000, None, net, "Мидл"),
        vacancy(4, habr, "Программист, разработчик", "Backend-разработчик (Python)",
                220000, 280000, gross, "Не указан"),
        vacancy(5, hh, "Программист, разработчик", "Бэкенд-разработчик (Java)",
                200000, 250000, net, "Сеньор"),
        vacancy(6, habr, "Бэкенд-разработчик", "Backend Developer (Go)",
                240000, 300000, gross, "Сеньор"),
        vacancy(7, hh, "Тестировщик", "Тестировщик ПО", 120000, 160000, gross, "Не указан"),
        vacancy(8, hh, "Тестировщик", "QA Engineer", 2000, 2500, gross, "Мидл", "USD"),
    ]
    cards = {rows[3][12]: ("Разработка серверной части.\nГрейд: Senior", "3 года", "OK")}
    calculator = [
        ["Аналитик 1С", "Мидл", 18, 180000, 165000, 15000,
         "Вымышленные данные", "https://example.com/calculator/1"],
        ["Бэкенд-разработчик", "Сеньор", 24, 270000, 250000, 20000,
         "Вымышленные данные", "https://example.com/calculator/2"],
    ]
    status = [[site, 0, 0, "Вымышленные данные", "2026-12-01"] for site in (hh, habr)]
    rate = Mock(content=b'<ValCurs Date="01.12.2026"><Valute><CharCode>USD</CharCode>'
                        b'<Nominal>2</Nominal><Value>200,00</Value></Valute></ValCurs>')
    with (
        patch.object(parser.cards, "collect", return_value=cards),
        patch.object(parser, "calculator_rows", return_value=calculator),
        patch.object(parser.requests, "get", return_value=rate),
    ):
        parser.save_report(output, rows, status)

    with output.open("rb") as stream:
        workbook = load_workbook(stream)
        try:
            assert workbook.active.title == "Аналитика"
            analytics = {row[0]: row[1:] for row in list(workbook.active.values)[1:]}
            assert analytics["Аналитик 1С"][:8] == (3, 3, 1, 160000, 1, 180000, 0, None)
            assert analytics["Бэкенд-разработчик"][:8] == (3, 3, 1, 225000, 2, 260000, 0, None)
            assert analytics["Тестировщик"][:8] == (2, 2, 0, None, 2, 182500, 0, None)
            sheet = workbook["Вакансии"]
            vacancies = list(sheet.values)[1:]
            assert [row[12] for row in vacancies] == [row[12] for row in rows]
            assert sheet["M2"].hyperlink.target == rows[0][12]
            assert [row[1] for row in vacancies[:3]] == ["Аналитик 1С"] * 3
            assert vacancies[3][11] == "Сеньор" and vacancies[3][15] == "Описание"
            assert vacancies[6][11] == "Не указан" and vacancies[6][15] == "Нет данных"
            assert vacancies[7][5:8] == (2000, 2500, "USD")
            summary = next(row for row in workbook["Сводка"].values
                           if row[1] == "Аналитик 1С" and row[5] == net)
            assert summary[6:11] == (2, 2, 147500, 1, 180000)
            assert list(workbook["Калькулятор Хабра"].values)[1][2:6] == (18, 180000, 165000, 15000)
        finally:
            workbook.close()
    print(output)


if __name__ == "__main__":
    main()
