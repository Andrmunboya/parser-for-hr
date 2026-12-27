from itertools import count
import argparse
import xml.etree.ElementTree as ET
from decimal import Decimal, ROUND_HALF_UP
import html
import json
import os
import re
import sys
import time
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from statistics import median
from tempfile import NamedTemporaryFile

# Direct launches use the dependencies installed alongside this script.
if __name__ == "__main__" and not getattr(sys, "frozen", False):
    project_python = Path(__file__).resolve().parent / ".venv" / "Scripts" / "python.exe"
    if project_python.is_file() and Path(sys.executable).resolve() != project_python.resolve():
        import subprocess
        sys.exit(subprocess.call([str(project_python), str(Path(__file__).resolve()), *sys.argv[1:]]))

import requests
import taxonomy as taxo
import cards
import grading
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


BASE = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent
ROLES = {str(row["id"]): row["name"] for row in json.loads(
    Path(__file__).with_name("roles.json").read_text(encoding="utf-8-sig"))}
IT_ONLY = {str(r["id"]) for r in json.loads(Path(__file__).with_name("roles.json").read_text(encoding="utf-8-sig")) if r.get("it_only")}
TECH = {"development", "administration", "analytics", "testing", "qa", "ai",
        "design", "security", "support", "data_science", "information_security"}
MODES = {"MONTH": "месяц", "HOUR": "час", "SHIFT": "смена", "DAY": "день",
         "FLY_IN_FLY_OUT": "вахта", "PROJECT": "проект", "SERVICE": "услуга"}
HEADERS = ["Источник", "Специализация", "Вакансия", "Работодатель", "Локация",
           "От", "До", "Валюта", "За период", "Налоги", "Дата публикации", "Грейд", "Ссылка"]


GRADE_PATTERNS = [
    ("Стажёр", r"стаж[её]р\w*|intern(?:ship)?|trainee"),
    ("Джуниор", r"джун(?:иор)?|младший|junior|jr"),
    ("Мидл", r"мидд?л|middle|mid(?:-level)?"),
    ("Сеньор", r"сеньор|синьор|старший|senior|sr"),
    ("Лид", r"лид|ведущий|тимлид|техлид|lead|teamlead|techlead"),
    ("Staff", r"staff"), ("Principal", r"principal"),
]


def grade(title, qualification=None):
    for value in (qualification, title):
        matches = [label for label, pattern in GRADE_PATTERNS
                   if value and re.search(r"\b(?:" + pattern + r")\b", value, re.I)]
        if matches:
            return " / ".join(matches)
    return qualification or "Не указан"


def titles(items):
    return ", ".join(x["title"] for x in items or [] if x.get("title"))


def hh_pages(session, limit):
    if limit is not None:
        yield from hh_search(session, [i for i in ROLES if i not in IT_ONLY], limit)
        yield from hh_search(session, sorted(IT_ONLY), limit)
        yield from hh_search(session, [i for i in ROLES if i not in IT_ONLY], limit, True)
        return
    for role, title in ROLES.items():
        print(f"hh.ru — {title}", flush=True)
        yield from hh_search(session, [role], None)
        time.sleep(0.75)


    yield from hh_search(session, [i for i in ROLES if i not in IT_ONLY], None, True)


def hh_search(session, role_ids, limit, cross=False):
    token = os.getenv("HH_TOKEN")
    for page in (count() if limit is None else range(limit)):
        params = {"professional_role": role_ids, "only_with_salary": "true",
                  "order_by": "publication_time", "page": page}
        office = cross or set(role_ids) <= IT_ONLY
        if office:
            params["industry"] = "7"
        rows = []
        if token:
            res = session.get("https://api.hh.ru/vacancies", params={**params, "per_page": 50},
                              headers={"Authorization": "Bearer " + token}, timeout=30)
            res.raise_for_status()
            data = res.json()
            more = page + 1 < data["pages"]
            for v in data["items"]:
                pay = v.get("salary_range") or v.get("salary") or {}
                rows.append(hh_row(v["id"], v.get("name", ""), v["employer"]["name"], (v.get("area") or {}).get("name", ""),
                                   ", ".join(r["name"] for r in v["professional_roles"]
                                             if str(r["id"]) in ROLES), pay, pay.get("currency"),
                                   (pay.get("mode") or {}).get("id"), v["published_at"]))
        else:
            res = session.get("https://hh.ru/search/vacancy", params=params, timeout=30)
            res.raise_for_status()
            match = re.search(r'<template\b[^>]*\bid="HH-Lux-InitialState"[^>]*>(.*?)</template>',
                              res.content.decode("utf-8"), re.S)
            if not match:
                raise ValueError("Публичная выдача недоступна. Можно указать токен API в HH_TOKEN.")
            data = json.loads(html.unescape(match[1]))["vacancySearchResult"]
            if office and (data.get("criteria") or {}).get("industry") != ["7"]:
                raise ValueError("hh.ru не подтвердил отрасль IT, офисная выдача пропущена")
            more = not ((data.get("paging") or {}).get("next") or {"disabled": True})["disabled"]
            for v in data["vacancies"]:
                roles = [ROLES[str(i)] for group in v.get("professionalRoleIds", [])
                         for i in group["professionalRoleId"] if str(i) in ROLES]
                pay = v.get("compensation") or {}
                rows.append(hh_row(v["vacancyId"], v.get("name", ""), (v.get("company") or {}).get("name", ""),
                                   (v.get("area") or {}).get("name", ""), ", ".join(roles), pay, pay.get("currencyCode"),
                                   pay.get("mode"), (v.get("publicationTime") or {}).get("$", "")))
        # A separate industry-filtered search also covers office titles under technical roles.
        yield [r + ["", office] for r in rows
               if (specialty(r[1], r[2]) in taxo.RESTRICTED) == cross or (office and not cross)], more
        if not more:
            break
        time.sleep(0.75)


def hh_row(vid, name, employer, area, role, pay, currency, mode, date):
    lower = pay.get("perModeFrom", pay.get("from"))
    upper = pay.get("perModeTo", pay.get("to"))
    tax = {True: "до налогов", False: "на руки"}.get(pay.get("gross"), "не указано")
    return ["hh.ru", role, name, employer, area, lower, upper, currency,
            MODES.get(mode, mode or "не указан"), tax, date[:10], grade(name), f"https://hh.ru/vacancy/{vid}"]


def habr_pages(session, limit):
    profiles = {}
    for page in (count(1) if limit is None else range(1, limit + 1)):
        res = session.get("https://career.habr.com/api/frontend/vacancies",
                          params={"with_salary": "true", "page": page}, timeout=30)
        res.raise_for_status()
        data = res.json()
        rows = []
        for v in data["list"]:
            divisions = []
            for d in v.get("divisions") or []:
                path = d["href"].strip("/").split("/")
                if len(path) >= 4 and (path[2] in TECH or path[-1] in {"cto", "cio", "teamlead"}):
                    divisions.append(d)
            raw = titles(v.get("divisions"))
            label = specialty(raw, v["title"])
            confirmed = False
            if label in taxo.RESTRICTED:
                company = v["company"]
                key = company.get("href") or company["title"]
                if key not in profiles:
                    profiles[key] = taxo.it_company(session, company)
                confirmed = profiles[key]
                if not confirmed:
                    continue
            elif not divisions and label not in taxo.EXECUTIVES.values() and not re.search(taxo.HR_TECH,v["title"],re.I):
                continue
            pay = v.get("salary") or {}
            area = titles(v.get("locations"))
            if v.get("remoteWork"):
                area = (area + ", " if area else "") + "можно удалённо"
            rows.append(["Хабр Карьера", raw or label, v["title"], v["company"]["title"],
                         area, pay.get("from"), pay.get("to"), pay.get("currency"),
                         "месяц", "не указано", v["publishedDate"]["date"][:10],
                         grade(v["title"], v.get("qualification")), f"https://career.habr.com/vacancies/{v['id']}",
                         "Площадка" if v.get("qualification") else "", confirmed])
        more = page < data["meta"]["totalPages"]
        yield rows, more
        if not more:
            break
        time.sleep(0.75)


def add_sheet(book, name, header, rows, widths):
    ws = book.create_sheet(name)
    ws.append(header)
    for idx, row in enumerate(rows, 2):
        ws.append(row)
        for col in range(1, len(row) + 1):
            cell = ws.cell(idx, col)
            if isinstance(cell.value, str):
                cell.data_type = "s"
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="184D59")
        cell.font = Font(color="FFFFFF", bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = max(width, len(header[idx-1]) + 6)
    ws.row_dimensions[1].height = 25
    return ws


CALCULATOR_URL = "https://career.habr.com/salaries?qualification=Intern&spec_aliases%5B%5D=data_analyst"


def open_habr_login(channel, profile):
    import subprocess
    app = "Google/Chrome/Application/chrome.exe" if channel == "chrome" else "Microsoft/Edge/Application/msedge.exe"
    for location in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        if not os.getenv(location):
            continue
        executable = Path(os.environ[location]) / app
        if executable.is_file():
            print("Войдите на Хабре, вернитесь к калькулятору и закройте окно браузера, открытое программой.", flush=True)
            process = subprocess.Popen([str(executable), f"--user-data-dir={profile}",
                                        "--no-first-run", "--no-default-browser-check", CALCULATOR_URL])
            input("После закрытия окна нажмите Enter для проверки доступа: ")
            try:
                process.wait(timeout=5)
            except subprocess.TimeoutExpired:
                input("Закройте все окна профиля парсера и нажмите Enter: ")
            return
    raise FileNotFoundError(app)


def prepare_habr_login(interactive):
    if os.getenv("HABR_CALCULATOR_COOKIE"):
        return
    root = Path(os.environ["LOCALAPPDATA"]) / "ITSalaryParser"
    preference = root / "browser.txt"
    channel = preference.read_text(encoding="utf-8").strip() if preference.is_file() else ""
    if channel not in ("chrome", "msedge"):
        channel = "msedge" if (root / "Edge").is_dir() else "chrome"
    names = {"chrome": "Chrome", "msedge": "Edge"}
    login = False
    if interactive:
        action = "собрать отчёт" if (root / names[channel]).is_dir() else "войти"
        choice = input(f"Enter — {action} через {names[channel]}. 1 — вход через Chrome, 2 — гостевой отчёт, 3 — вход через Edge: ").strip()
        if choice == "2":
            return
        if choice in ("1", "3"):
            channel = "chrome" if choice == "1" else "msedge"
            login = True
        else:
            login = not (root / names[channel]).is_dir()
    profile = root / names[channel]
    if not login and not profile.exists():
        return
    from playwright.sync_api import Error, sync_playwright
    try:
        if login:
            open_habr_login(channel, profile)
        with sync_playwright() as runtime:
            browser = runtime.chromium.launch_persistent_context(str(profile), channel=channel, headless=True)
            try:
                cookies = browser.cookies([CALCULATOR_URL])
                # Only send cookies scoped to the calculator URL, in this process.
                os.environ["HABR_CALCULATOR_COOKIE"] = "; ".join(c["name"] + "=" + c["value"] for c in cookies)
            finally:
                browser.close()
        if interactive:
            check = calculator_rows(("Intern",))[0]
            if check[3] is None:
                print("Сумма стажёра недоступна. Проверьте вход и доступ к зарплатам на сайте.")
                if input("Enter — продолжить сбор, 0 — выйти: ").strip() == "0":
                    raise SystemExit(0)
            elif login:
                preference.write_text(channel, encoding="utf-8")
    except (Error, OSError):
        print(f"Не удалось открыть профиль {names[channel]}. Закройте окно парсера в браузере. Сбор продолжится в гостевом режиме.")


LEVELS = ("All", "Intern", "Junior", "Middle", "Senior", "Lead")


def calculator_url(alias, level):
    from urllib.parse import urlencode
    return "https://career.habr.com/salaries?" + urlencode({
        "qualification": level, "spec_aliases[]": alias})


def calculator_data(session, alias, level):
    url = calculator_url(alias, level)
    response = session.get(url, timeout=20, allow_redirects=False)
    response.raise_for_status()
    page = response.content.decode("utf-8")
    match = re.search(r'<script[^>]+data-nuxt-data[^>]*>(.*?)</script>', page, re.S)
    if not match:
        raise ValueError("Нет данных калькулятора")
    data = json.loads(match[1])
    visible = re.search(r'class="general-graph__main-salary">(.*?)</div>', page, re.S)
    allowed = bool(visible and re.search(r"\d", re.sub("<[^>]+>", "", visible[1])))
    return data, allowed


def read_groups(data, allowed):
    def field(obj, key):
        index = obj.get(key)
        return data[index] if isinstance(index, int) and 0 <= index < len(data) else None

    graph = next((field(x, "generalGraph") for x in data if isinstance(x, dict) and "generalGraph" in x), None)
    groups = {}
    for index in field(graph or {}, "groups") or []:
        group = data[index]
        level = field(group, "name")
        pay = field(group, "salary") or {}
        amounts = [field(pay, k) for k in ("total", "value", "bonus")] if allowed else [None]*3
        state = "Опубликованные показатели" if amounts[0] is not None else "Суммы скрыты или недостаточно анкет"
        groups[level] = [field(group, "total"), *amounts, state]
    return groups


def calculator_rows(levels=LEVELS):
    result = []
    with requests.Session() as session:
        if os.getenv("HABR_CALCULATOR_COOKIE"):
            session.headers["Cookie"] = os.environ["HABR_CALCULATOR_COOKIE"]
        try:
            data, allowed = calculator_data(session, "data_analyst", "Intern")
            catalog = {"data_analyst": "Аналитик по данным"}
            if levels == LEVELS:
                for item in data:
                    if isinstance(item, dict) and {"alias","title","groupTitle"} <= item.keys():
                        title = data[item["title"]]
                        if title == "Другое":
                            title = data[item["groupTitle"]] + " / Другое"
                        catalog[data[item["alias"]]] = title
                if len(catalog) == 1:
                    raise ValueError("Каталог недоступен")
        except (requests.RequestException, ValueError, TypeError, IndexError) as err:
            print("Калькулятор недоступен:", type(err).__name__)
            return [["Аналитик по данным", "Стажёр", None, None, None, None, "Ошибка каталога", CALCULATOR_URL]]
        from concurrent.futures import ThreadPoolExecutor

        def fetch_specialty(alias):
            reason = "Недостаточно данных"
            try:
                if alias == "data_analyst":
                    return read_groups(data, allowed), reason
                with requests.Session() as client:
                    client.headers.update(session.headers)
                    client.mount("https://", HTTPAdapter(max_retries=Retry(total=2, backoff_factor=1,
                                 status_forcelist=(502, 503, 504))))
                    payload, access = calculator_data(client, alias, "All")
                    return read_groups(payload, access), reason
            except (requests.RequestException, ValueError, TypeError, IndexError, KeyError, AttributeError) as err:
                return {}, "Ошибка получения: " + type(err).__name__

        with ThreadPoolExecutor(max_workers=4) as pool:
            results = pool.map(fetch_specialty, catalog)
            for number, (alias, (groups, reason)) in enumerate(zip(catalog, results), 1):
                title = catalog[alias]
                print(f"Калькулятор {number}/{len(catalog)} — {title}", flush=True)
                for level in levels:
                    label = "Все грейды" if level == "All" else grade("", level)
                    values = groups.get(level, [None, None, None, None, reason])
                    result.append([title, label, *values, calculator_url(alias, level)])
    return result


def specialty(role, title, body=""):
    return taxo.resolve(role or "", title, body, fallback)


def fallback(role, title):
    text = (title or "").casefold().replace("ё", "е")
    if re.search(r"(?<!\d)1\s*[сc]", text):
        for keyword, name in [("аналит|analyst", "Аналитик"), ("архитект", "Архитектор"),
                              ("программист|разработ|developer", "Программист"), ("консультант", "Консультант")]:
            if re.search(keyword, text):
                return name + " 1С"
    patterns = [
        (r"системн\w*[- ]+аналит|systems? analyst", "Системный аналитик"),
        (r"бизнес[- ]аналит|business analyst", "Бизнес-аналитик"),
        (r"аналитик (?:по )?данны|data analyst|bi[- ]аналит", "Аналитик по данным"),
        (r"продуктов\w+ аналит|product analyst", "Продуктовый аналитик"),
        (r"devops|девопс", "DevOps-инженер"),
        (r"full[- ]?stack|фулл?ст[еэ]к", "Фулстек-разработчик"),
        (r"front[- ]?end|фронтенд", "Фронтенд-разработчик"),
        (r"back[- ]?end|б[эе]кенд", "Бэкенд-разработчик"),
        (r"data scientist|дата-сайентист", "Дата-сайентист"),
        (r"data engineer|инженер данных", "Инженер по данным"),
        (r"тестировщик|\bqa\b", "Тестировщик"),
        (r"системн\w+ администратор|сисадмин|system administrator", "Системный администратор"),
        (r"техподдержк|технической поддержки|technical support", "Специалист технической поддержки"),
        (r"ux/ui|ui/ux", "UI/UX дизайнер"),
    ]
    for pattern, name in patterns:
        if re.search(pattern, text):
            return name
    if role == "Программист, разработчик":
        for lang in ("Python", "JavaScript", "Java", "PHP", "Golang", "Android", "iOS", "C#", "C++", ".NET"):
            if re.search(r"(?<!\w)" + re.escape(lang.lower()) + r"(?!\w)", text):
                return lang + "-разработчик"
    return {"BI-аналитик, аналитик данных": "Аналитик по данным",
            "Фулстек разработчик": "Фулстек-разработчик"}.get(role, role)


def rebuild(path, output, limit):
    wb = load_workbook(path, read_only=True, data_only=True)
    header, *data = wb["Вакансии"].values
    rows = []
    for r in data:
        row = list(r[:13])
        origin = "Архив" if row[0] != "hh.ru" else "Заголовок"
        if "Категория площадки" in header:
            row[1] = r[header.index("Категория площадки")] or row[1]
        if "Источник грейда" in header:
            origin = r[header.index("Источник грейда")]
            if origin == "Модель":
                row[11] = grading.UNKNOWN
        rows.append(row + [origin])
    calc = [list(r[:8]) for r in list(wb["Калькулятор Хабра"].values)[1:] if r[7]]
    if wb["Калькулятор Хабра"].max_column >= 10:
        calc = [[r[9] or r[0], *r[1:8]] for r in list(wb["Калькулятор Хабра"].values)[1:] if r[7]]
    rates = list(wb["Конвертер"].values)[1:]
    status = list(wb["Сбор"].values)[1:]
    wb.close()
    if output.resolve() == path.resolve():
        raise ValueError("Укажите другой путь для пересборки")
    save_report(output, rows, status, (calc,rates), limit)


def enrich(rows, archive, limit):
    cache = cards.collect(rows, BASE/"cache/cards.sqlite",limit)
    result = []
    publications = defaultdict(list)
    for original in rows:
        row = list(original[:13])
        body, exp, state = cache.get(row[12], ("","","Не загружена"))
        label = specialty(row[1],row[2],body)
        if not archive and label in taxo.RESTRICTED and not original[14]:
            continue
        origin = original[13] or "Заголовок"
        if row[11] == grading.UNKNOWN:
            marker = re.search(r"(?im)^\s*(?:грейд|уровень позиции|уровень специалиста|seniority)\s*[:—-]\s*([^\n.;]{1,60})", body)
            if marker:
                row[11] = grade(marker[1])
                origin = "Описание"
            if row[11] == grading.UNKNOWN:
                origin = "Нет данных"
        raw,row[1] = row[1],label
        result.append(row + [raw, taxo.IDS[label], origin, state, exp])
        if row[2] and row[3] and label not in taxo.RESTRICTED:
            identity = tuple(" ".join(value.casefold().split()) for value in (row[2], row[3]))
            # Prefer a specialization supported by duties, then a specific category.
            specific = label != "Другая специализация" and not label.endswith(" / Другое")
            from_body = bool(body) and label != specialty(raw, row[2])
            publications[identity].append((from_body, specific, result[-1]))
    for matches in publications.values():
        if len({item[2][0] for item in matches}) < 2:
            continue
        preferred = max(matches, key=lambda item: item[:2])[2]
        for _, _, publication in matches:
            publication[1], publication[14] = preferred[1], preferred[14]
    print("Описания:", sum(r[16] == "OK" for r in result), "/", len(result), flush=True)
    return result


def save_report(path, rows, status, archive=None, limit=None):
    rows = enrich(rows,archive,limit)
    if not archive:
        for item in status:
            item[2] = sum(r[0] == item[0] for r in rows)
    catalog = []
    names = set()
    for r in archive[0] if archive else calculator_rows():
        name = taxo.canonical(r[0])
        names.add(name)
        catalog.append([name,*r[1:],taxo.IDS[name],r[0]])
    missing = "Нет сопоставимых данных"
    for name in sorted({r[1] for r in rows} - names):
        catalog.append([name,None,None,None,None,None,missing,None,taxo.IDS[name],None])
    book = Workbook()
    book.remove(book.active)
    calc = add_sheet(book, "Калькулятор Хабра", ["Специализация", "Грейд", "Анкет", "Итого, ₽",
                     "Зарплата, ₽", "Премия, ₽", "Статус", "Источник", "ID специализации", "Категория калькулятора"], catalog,
                     [48, 16, 12, 18, 18, 18, 38, 64, 20, 45])
    for cell in calc["H"][1:]:
        if not cell.value:
            continue
        cell.hyperlink = cell.value
        cell.style = "Hyperlink"
    source = "https://www.cbr.ru/scripts/XML_daily.asp"
    rates = {"RUB": Decimal(1)}
    date = datetime.now().strftime("%d.%m.%Y")
    currencies = {r[7] for r in rows}
    if archive:
        for code,rate,date,*_ in archive[1]:
            rates[code] = Decimal(str(rate))
    elif currencies - {"RUB"}:
        response = requests.get(source, params={"date_req": datetime.now().strftime("%d/%m/%Y")}, timeout=30)
        response.raise_for_status()
        root = ET.fromstring(response.content)
        date = root.attrib["Date"]
        for item in root.findall("Valute"):
            rates[item.findtext("CharCode")] = Decimal(item.findtext("Value").replace(",", ".")) / Decimal(item.findtext("Nominal"))
        if "BYN" in rates:
            rates["BYR"] = rates["BYN"]  # hh.ru uses BYR for current Belarusian salaries
    converted = []
    for original in rows:
        row = list(original[:13])
        currency = row[7]
        if currency not in rates:
            raise ValueError(f"Для валюты {currency} отсутствует курс ЦБ на {date}")
        for i in (5, 6):
            if row[i] is not None:
                row[i] = float((Decimal(str(row[i])) * rates[currency]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
        row[7] = "RUB"
        converted.append(row)
    vacancies = add_sheet(book, "Вакансии", HEADERS + ["Категория площадки", "ID специализации",
                          "Источник грейда", "Карточка", "Опыт"], rows,
                          [18, 45, 58, 36, 35, 15, 15, 12, 15, 16, 20, 20, 55, 42, 20, 23, 28, 25])
    groups = defaultdict(list)
    for idx, row in enumerate(converted, 2):
        link = vacancies.cell(idx, 13)
        link.hyperlink = row[-1]
        link.style = "Hyperlink"
        groups[(row[0], row[1], row[-2], *row[7:10])].append(row)
    summary = []
    for key, group in sorted(groups.items()):
        low = [r[5] for r in group if r[5] is not None]
        high = [r[6] for r in group if r[6] is not None]
        summary.append([*key, len(group), len(low), median(low) if low else None,
                        len(high), median(high) if high else None, taxo.IDS[key[1]]])
    add_sheet(book, "Сводка", ["Источник", "Специализация", "Грейд", "Валюта", "За период", "Налоги",
              "Вакансий", "С нижней границей", "Медиана от", "С верхней границей", "Медиана до", "ID специализации"],
              summary, [18, 42, 20, 13, 16, 16, 14, 25, 18, 25, 18, 20])
    samples = defaultdict(list)
    for row in converted:
        samples[row[1]].append(row)
    analytics = []
    taxes = ("на руки", "до налогов", "не указано")
    for name, offers in sorted(samples.items(), key=lambda pair: (-len(pair[1]), pair[0])):
        monthly = [r for r in offers if r[8] == "месяц"]
        line = [name, len(offers), len(monthly)]
        for tax in taxes:
            amounts = [(r[5] + r[6]) / 2 for r in monthly if r[9] == tax and None not in r[5:7]]
            line.extend([len(amounts), round(sum(amounts) / len(amounts), 2) if amounts else None])
        analytics.append(line + [taxo.IDS[name], "Есть категория" if name in names else missing])
    stats = add_sheet(book, "Аналитика", ["Специализация", "Всего вакансий", "С оплатой за месяц",
                      "Вилок на руки", "Средняя на руки, ₽/мес.", "Вилок до налогов", "Средняя до налогов, ₽/мес.",
                      "Вилок без отметки", "Средняя без отметки, ₽/мес.", "ID специализации", "Калькулятор Хабра"],
                      analytics, [52, 18, 23, 18, 28, 22, 32, 23, 34, 20, 32])
    for column in ("E", "G", "I"):
        for cell in stats[column][1:]:
            cell.number_format = '#,##0.00'
    add_sheet(book, "Сбор", ["Источник", "Страниц", "Вакансий с зарплатой", "Результат", "Время сбора"],
              status, [18, 14, 26, 85, 28])
    converter = add_sheet(book, "Конвертер", ["Валюта", "₽ за единицу", "Дата курса", "Введите сумму", "Сумма в рублях", "Источник"],
                          [[code, float(rates[code]), date, None, None, source] for code in sorted(currencies)],
                          [14, 20, 18, 22, 24, 50])
    for i in range(2, converter.max_row + 1):
        converter.cell(i, 5, f'=IF(D{i}="","",ROUND(D{i}*B{i},2))')
        converter.cell(i, 5).number_format = '#,##0.00 "₽"'
    book.move_sheet(vacancies, offset=-1)
    book.move_sheet(book["Сводка"], offset=-1)
    book.move_sheet(stats, offset=-1)
    book.move_sheet(converter, offset=-1)
    book.active = stats
    stats.sheet_properties.tabColor = "184D59"
    path.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=path.parent, suffix=".xlsx", delete=False) as temp:
        staging = Path(temp.name)
    try:
        book.save(staging)
        staging.replace(path)
    finally:
        staging.unlink(missing_ok=True)


def publish(path, config):
    from google_auth_oauthlib.flow import InstalledAppFlow
    from google.auth.transport.requests import AuthorizedSession
    flow = InstalledAppFlow.from_client_secrets_file(str(config), ["https://www.googleapis.com/auth/drive.file"])
    creds = flow.run_local_server(port=0, timeout_seconds=180, open_browser=True,
                                  authorization_prompt_message="Для входа откройте {url}",
                                  success_message="Доступ получен. Можно вернуться в программу.")
    metadata = {"name": path.stem, "mimeType": "application/vnd.google-apps.spreadsheet"}
    # Drive expects multipart/related for a file with conversion metadata.
    from uuid import uuid4
    boundary = uuid4().hex
    marker = ("--" + boundary).encode()
    body = b"\r\n".join([marker, b"Content-Type: application/json; charset=UTF-8", b"",
                         json.dumps(metadata, ensure_ascii=False).encode(), marker,
                         b"Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                         b"", path.read_bytes(), marker + b"--", b""])
    with AuthorizedSession(creds) as client:
        response = client.post("https://www.googleapis.com/upload/drive/v3/files",
                               params={"uploadType": "multipart", "fields": "id,webViewLink"},
                               headers={"Content-Type": "multipart/related; boundary=" + boundary}, data=body, timeout=90)
        response.raise_for_status()
        return response.json()["webViewLink"]


def main():
    parser = argparse.ArgumentParser(description="Зарплаты из IT-вакансий hh.ru и Хабр Карьеры")
    parser.add_argument("--pages", type=int, help="максимум страниц на поисковый запрос")
    parser.add_argument("--target", type=int, help="цель по числу уникальных вакансий")
    parser.add_argument("--output-dir", type=Path, default=BASE / "Отчёты")
    parser.add_argument("--no-pause", action="store_true")
    parser.add_argument("--rebuild", type=Path)
    parser.add_argument("--card-limit", type=int, help="Сколько новых карточек загрузить, 0 — только кэш")
    args = parser.parse_args()
    if args.card_limit is not None and args.card_limit < 0:
        parser.error("Лимит карточек не может быть отрицательным")
    if args.rebuild:
        out = args.output_dir / (args.rebuild.stem + "_пересчёт.xlsx")
        rebuild(args.rebuild,out,args.card_limit)
        print("Excel —",out)
        return 0
    if args.pages is not None and args.pages < 1:
        parser.error("--pages должен быть больше нуля")
    if args.target is not None and args.target < 1:
        parser.error("--target должен быть больше нуля")
    prepare_habr_login(sys.stdin.isatty() and not args.no_pause)
    rows, status, seen = [], [], set()
    partial = False
    with requests.Session() as session:
        session.headers["User-Agent"] = "ITSalaryParser/1.0"
        session.mount("https://", HTTPAdapter(max_retries=Retry(total=2, backoff_factor=1,
                      status_forcelist=(502, 503, 504), respect_retry_after_header=False)))
        for name, fetch in [("Хабр Карьера", habr_pages), ("hh.ru", hh_pages)]:
            limit = max(1, args.target // 2) if args.target and fetch is habr_pages else args.target
            if args.target and len(rows) >= args.target:
                break
            print(f"{name} — начинаю сбор", flush=True)
            start, pages = len(rows), 0
            result = "Все доступные страницы обработаны"
            try:
                for batch, more in fetch(session, args.pages):
                    pages += 1
                    for row in batch:
                        if specialty(row[1],row[2]) in taxo.RESTRICTED and not row[14]:
                            continue
                        if not row[1] or row[12] in seen or all(v is None for v in row[5:7]):
                            continue
                        row[7] = (row[7] or "не указана").upper().replace("RUR", "RUB")
                        seen.add(row[12])
                        rows.append(row)
                        if limit and len(rows) >= limit:
                            break
                    print(f"  Страница {pages} — всего {len(rows)}", flush=True)
                    if limit and len(rows) >= limit:
                        result = "Достигнута цель выборки" if limit == args.target else "Половина выборки отведена для hh.ru"
                        break
                    if more and args.pages and pages >= args.pages:
                        result = "Достигнут выбранный лимит страниц"
            except (requests.RequestException, ValueError, KeyError, TypeError) as err:
                result = f"Ошибка сбора: {err}"
                partial = True
                print(result, flush=True)
            status.append([name, pages, len(rows)-start, result, datetime.now().astimezone().isoformat(timespec="seconds")])
    path = args.output_dir.resolve() / f"IT-зарплаты_{datetime.now():%Y-%m-%d_%H-%M-%S_%f}.xlsx"
    save_report(path, rows, status, limit=args.card_limit)
    if args.target and len(rows) < args.target:
        print(f"Собрано меньше цели {args.target}. Причины по источникам — на листе «Сбор».")
    print(f"Excel — {path}\nВсего вакансий с зарплатой: {sum(item[2] for item in status)}", flush=True)
    config = BASE / "google-client.json"
    if config.exists():
        print("Google Таблицы — авторизация в браузере", flush=True)
        print("Google Таблица —", publish(path, config))
    else:
        print("Для автоматической загрузки в Google Таблицы положите google-client.json рядом с EXE.")
    return 2 if partial else 0


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        if stream and not stream.isatty():
            stream.reconfigure(encoding="utf-8")
    try:
        code = main()
    except Exception as exc:
        print(f"Ошибка: {exc}", file=sys.stderr)
        code = 1
    finally:
        if "--no-pause" not in sys.argv and sys.stdin.isatty():
            input("Нажмите Enter для выхода...")
    sys.exit(code)
