import tempfile
import unittest
from unittest.mock import Mock, patch
from pathlib import Path
from openpyxl import load_workbook
import parser as p
import taxonomy as t
import grading as g


class ReportTests(unittest.TestCase):
    def test_collection(self):
        titles = ["HR-менеджер", "HRBP", "Менеджер по подбору персонала", "HR-аналитик",
                  "Специалист по HR-системам", "Офис-менеджер", "Ассистент руководителя",
                  "Интернет-маркетолог", "Руководитель направления", *t.EXECUTIVES]
        expected = t.RESTRICTED | set(t.EXECUTIVES.values())
        session = Mock()
        response = session.get.return_value
        items = [dict(id=i, name=title, salary={"from":100000,"currency":"RUB"},
                      employer={"name":"Test"}, professional_roles=[{"id":69,"name":"Менеджер по персоналу"}],
                      published_at="2026-12-15") for i,title in enumerate(titles)]
        response.json.return_value = {"items":items, "pages":1}
        with patch.dict("os.environ",{"HH_TOKEN":"test"}):
            batch,_ = next(p.hh_search(session,["69"],1))
            self.assertEqual(session.get.call_args.kwargs["params"]["industry"],"7")
            tech,_ = next(p.hh_search(session,["96"],1))
            self.assertFalse(any(p.specialty(*r[1:3]) in t.RESTRICTED for r in tech))
        response.json.return_value = {"list":[dict(id=i,title=title,salary={"from":100000,"currency":"RUB"},
                company={"title":"Test","href":"/companies/test"},publishedDate={"date":"2026-12-15"},
                divisions=[{"title":"HR","href":"/a/b/hr/hr"}]) for i,title in enumerate(titles)],
                "meta":{"totalPages":1}}
        response.content = b'{"industry":"IT-services"}'
        self.assertEqual(len(next(p.habr_pages(session,1))[0]),2)
        response.content = '{"industry":"Информационные технологии"}'.encode()
        batch += next(p.habr_pages(session,1))[0]
        self.assertEqual(len(batch),2*len(expected))
        with tempfile.TemporaryDirectory() as folder, patch.object(p.cards,"collect",return_value={}), patch.object(p,"calculator_rows",return_value=[]):
            path = Path(folder)/"test.xlsx"
            p.save_report(path,batch,[])
            book = load_workbook(path)
            for sheet,column in [("Вакансии",1),("Сводка",1),("Аналитика",0)]:
                data = list(book[sheet].values)[1:]
                self.assertEqual({r[column] for r in data},expected)
                if column==0:
                    self.assertTrue(all(r[1]==2 for r in data))

    def test_rules(self):
        self.assertEqual(p.specialty("Менеджер продукта", "Менеджер интернет-проектов (Web-разработка и Битрикс24)"), "Менеджер продукта")
        self.assertEqual(p.specialty("Программист, разработчик", "Тестировщик-автоматизатор (Python)"), "Тестировщик")
        self.assertEqual(p.specialty("Бизнес-аналитик", "Fullstack-аналитика по Битрикс24"), "Бизнес-аналитик")
        self.assertEqual(p.specialty("Фулстек разработчик", "Fullstack-разработчик (PHP / Laravel + React)",
                                     "Доработка существующего backend и frontend. Опыт разработки REST API."),
                         "Фулстек-разработчик")
        self.assertEqual(p.specialty("HR","Разработчик HR-платформы","Разработка серверной части"),"Бэкенд-разработчик")
        self.assertEqual(p.specialty("HR","HR Tech","Настройка HRIS"),"Специалист по HR-системам")
        self.assertEqual(p.specialty("","Backend-разработчик (Python)"),"Бэкенд-разработчик")
        self.assertEqual(p.specialty("","Fullstack-разработчик (Python + React)"),"Фулстек-разработчик")
        self.assertEqual(p.specialty("","Разработчик Python"),"Python-разработчик")
        for role in ["Специалист по no-code и AI-автоматизации","Программист, разработчик"]:
            self.assertEqual(p.specialty(role,"Разработчик Битрикс24 — автоматизация и ИИ"),"Разработчик Битрикс24")
        self.assertEqual(t.canonical("Аналитик по персоналу"),"HR-аналитик")
        self.assertEqual(t.canonical("Фулстек разработчик"),"Фулстек-разработчик")

    def test_cross_publications(self):
        first = p.hh_row(1, "OSINT-аналитик", "Test", "B", "Аналитика / Другое", {"from": 1}, "RUB", None, "") + ["", False]
        first[0] = "Хабр Карьера"
        second = first.copy()
        second[0], second[1], second[12] = "hh.ru", "Аналитик по данным", "https://hh.ru/vacancy/2"
        with patch.object(p.cards, "collect", return_value={}):
            result = p.enrich([first, second], None, 0)
        self.assertEqual(len(result), 2)
        self.assertEqual({r[1] for r in result}, {"Аналитик по данным"})
        self.assertEqual({r[14] for r in result}, {t.IDS["Аналитик по данным"]})

    def test_grades(self):
        row = p.hh_row(1,"Python Developer","A","B","Аналитик",{"from":1},"RUB",None,"")+["",False]
        with patch.object(p.cards,"collect",return_value={row[12]:("описание","","OK")}), \
             patch.object(p.grading,"predict",return_value=("Лид",.92)):
            for approved in (False, True):
                with patch.object(p.grading,"load",return_value=({},approved)):
                    self.assertEqual(p.enrich([row],None,0)[0][11],g.UNKNOWN)
                    p.grading.predict.assert_not_called()
                    explicit = row.copy()
                    explicit[11] = "Мидл / Сеньор"
                    self.assertEqual(p.enrich([explicit],None,0)[0][11],explicit[11])
        self.assertEqual(g.predict({},"Python","", "3 года"),(None,None))
        result = {site:dict(macro_f1=.75,accuracy=.85,support=dict.fromkeys(g.LEVELS,1)) for site in g.SITES}
        result["coverage"] = .2
        self.assertTrue(g.passed(result))
        result[g.SITES[1]]["accuracy"] = .84
        self.assertFalse(g.passed(result))


if __name__ == "__main__":
    unittest.main()
