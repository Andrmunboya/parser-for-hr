import html
import json
import re
from pathlib import Path

import requests


def key(text):
    return re.sub(r"[\s\-–—/]+", "", text.casefold().replace("ё", "е"))


CATALOG = json.loads(Path(__file__).with_name("specialties.json").read_text(encoding="utf8"))
INDEX = {key(label): item["name"] for item in CATALOG.values()
         for label in [item["name"], *item["aliases"]]}
IDS = {item["name"]: code for code, item in CATALOG.items()}


def canonical(label):
    return INDEX.get(key(label), "Другая специализация")


EXECUTIVES = {
    "cto": "Технический директор (CTO)", "cio": "Директор по информационным технологиям (CIO)",
    "ceo": "Генеральный директор (CEO)", "coo": "Операционный директор (COO)",
    "cfo": "Финансовый директор (CFO)", "cmo": "Директор по маркетингу (CMO)",
    "hrd": "Директор по персоналу (HRD)"
}
OFFICE = [
    (r"директор по персоналу|директор по управлению персоналом", EXECUTIVES["hrd"]),
    (r"директор по маркетингу", EXECUTIVES["cmo"]),
    (r"генеральный директор|chief executive officer", EXECUTIVES["ceo"]),
    (r"финансовый директор|chief financial officer", EXECUTIVES["cfo"]),
    (r"операционный директор|chief operating officer", EXECUTIVES["coo"]),
    (r"руководитель (?:отдела|направления|департамента|филиала)|head of", "Руководитель направления"),
    (r"hr[- ]?bp|hr[- ]?бизнес|hr business partner|бизнес.партн[её]р по персоналу", "HR-бизнес-партнёр"),
    (r"(?:hr|people)[ -]?(?:аналитик|analyst|analytics)|аналитик (?:по персоналу|hr\b)|аналитик данных по персоналу", "HR-аналитик"),
    (r"рекрутер|recruiter|подбор[ау]? персонала|talent acquisition|специалист по найму", "Рекрутер"),
    (r"офис[ -]?менеджер|office manager|администратор офиса", "Офис-менеджер"),
    (r"^ассистент$|ассистент (?:руководителя|директора|ceo)|бизнес.ассистент|помощник руководителя|секретарь|executive assistant", "Ассистент"),
    (r"маркетолог|менеджер по маркетингу|marketing manager", "Маркетолог"),
    (r"\bhr[ -]?(?:менеджер|manager|generalist)|менеджер по персоналу|специалист по персоналу", "HR-менеджер"),
]
RESTRICTED = {name for _, name in OFFICE} | {"Специалист по HR-системам"}
HR_TECH = r"\bhr[ -]?(?:tech|систем|платформ|is\b|ms\b)|кадровых систем|автоматизац\w* (?:hr|подбора)"


def resolve(role, title, body, fallback):
    text = (title or "").casefold().replace("ё", "е")
    base = canonical(role)
    if base in (EXECUTIVES["cto"], EXECUTIVES["cio"]):
        return base
    for token, name in EXECUTIVES.items():
        if re.search(r"\b" + token + r"\b", text) and not re.search("ассистент|помощник|assistant", text):
            return name
    if re.search(r"(?:битрикс|bitrix)\s*24", text) and re.search("разработчик|developer|программист", text):
        return "Разработчик Битрикс24"
    if re.search(r"тестировщик", text) and not re.search("разработчик|developer", text):
        return "Тестировщик"
    if text == "методолог":
        return "Методолог"
    if re.search(r"специалист (?:по )?(?:технической )?поддержк[ие] пользователей", text):
        return "Специалист технической поддержки"
    if re.search(r"full[- ]?stack[- ]+(?:аналитик|analyst)", text):
        return base if "аналитик" in base.casefold() else "Аналитик"
    tech = re.search(HR_TECH, text)
    developer = re.search(r"разработчик|программист|developer|инженер по разработке|backend|frontend|fullstack|python engineer", text)
    if tech or developer or base in ("Программист, разработчик", "Специалист по HR-системам"):
        work = body.casefold()
        backend = re.search(r"(?:разрабат|разработ|доработ|созда|разви)[^\n.]{0,60}(?:б[эе]кенд|backend|серверн|rest api|api на )", work)
        frontend = re.search(r"(?:разработ|разрабат|доработ|созда|реализ)[^\n.]{0,75}(?:фронтенд|frontend|пользовательск\w+ интерфейс|клиентск\w+ част)", work)
        if backend and frontend or backend and re.search("опыт.{0,30}frontend-разработки", work):
            return "Фулстек-разработчик"
        if backend:
            return "Бэкенд-разработчик"
        if frontend:
            return "Фронтенд-разработчик"
        if tech and re.search(r"(?:настройк|настраива|администрир|внедр)[^\n.]{0,50}(?:hris|hrm|hr-систем|кадров)", work) and not backend:
            return "Специалист по HR-системам"
        if tech and re.search("разработка кода|писать код|разрабатывать сервисы|разработка (?:сервисов|приложений|на python)", work):
            developer = True
        if developer and not re.search(r"front.?end|back.?end|full.?stack|фулл?ст|б[эе]кенд|фронтенд",text):
            if re.search(r"(?:разработ\w*|писать код)[^\n.]{0,40}\bна python\b",work):
                return "Python-разработчик"
    if developer:
        return canonical(fallback("Программист, разработчик", title))
    if tech:
        return "Специалист по HR-системам"
    for pattern, label in OFFICE:
        if re.search(pattern, text):
            return label
    if re.search(r"\bpython\b",text) and "разработчик" in base.casefold():
        return "Python-разработчик"
    return canonical(fallback(role, title))


def it_company(session, company):
    # Only explicit industry labels count. Accreditation and a mention of IT in prose are insufficient.
    sectors = company.get("industries") or []
    if any(str(i.get("id", "")).split(".")[0] == "7" for i in sectors if isinstance(i, dict) and company.get("hh")):
        return True
    href = company.get("href", "")
    if not re.fullmatch(r"/companies/[\w-]+", href):
        return False
    try:
        response = session.get("https://career.habr.com" + href, timeout=12)
        response.raise_for_status()
        labels = re.findall(r'"(?:industry|industryName|industryTitle)"\s*:\s*"([^"]+)"', response.content.decode())
        labels.extend(x.get("title", "") for x in sectors if isinstance(x, dict))
        return any(re.match(r"^(?:информационные технологии|разработка (?:по\b|программного обеспечения)|системная интеграция|it-услуги)", html.unescape(x), re.I) for x in labels)
    except requests.RequestException:
        return False
