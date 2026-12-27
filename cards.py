import html
import json
import re
import sqlite3
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import requests


local = threading.local()


def fetch(url):
    if not re.fullmatch(r"https://(?:hh\.ru/vacancy|career\.habr\.com/vacancies)/\d+", url):
        return "", "", "Неверная ссылка"
    if not hasattr(local, "client"):
        local.client = requests.Session()
        local.client.headers["User-Agent"] = "ITSalaryParser/1.0"
    try:
        time.sleep(0.35)
        response = local.client.get(url, timeout=12)
        response.raise_for_status()
        page = response.content.decode("utf-8")
        exp = re.search(r'data-qa="vacancy-experience"[^>]*>([^<]+)', page)
        for raw in re.findall(r'<script[^>]+application/ld\+json[^>]*>(.*?)</script>', page, re.S):
            try:
                data = json.loads(raw)
            except ValueError:
                continue
            if not isinstance(data, dict) or data.get("@type") != "JobPosting":
                continue
            body = html.unescape(data.get("description") or "")
            body = re.sub(r"</(?:li|p|div)>|<br\s*/?>", "\n", body, flags=re.I)
            body = re.sub(r"<[^>]*>", " ", body)
            body = "\n".join(" ".join(line.split()) for line in body.splitlines() if line.strip())
            experience = exp[1] if exp else data.get("experienceRequirements")
            return body, experience if isinstance(experience, str) else "", "OK" if body else "Нет описания"
        fallback = re.search(r'(?:data-qa="vacancy-description"|class="vacancy-description__text")[^>]*>(.*?)</div>', page, re.S)
        if fallback:
            body = re.sub(r"</(?:li|p)>|<br\s*/?>", "\n", fallback[1], flags=re.I)
            body = html.unescape(re.sub("<[^>]+>", " ", body)).strip()
            return body, exp[1] if exp else "", "OK" if body else "Нет описания"
        return "", "", "Карточка недоступна"
    except (requests.RequestException, ValueError) as error:
        return "", "", str(getattr(getattr(error, "response", None), "status_code", type(error).__name__))


def collect(rows, path, limit=None):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(path)
    try:
        db.execute("CREATE TABLE IF NOT EXISTS cards(url TEXT PRIMARY KEY, body TEXT, exp TEXT, status TEXT, stamp REAL)")
        records = {url: (body, exp, status) for url, body, exp, status, stamp in db.execute("SELECT * FROM cards")
                   if time.time() - stamp < (604800 if status == "OK" else 3600)}
        urls = list(dict.fromkeys(r[12] for r in rows if r[12] not in records))[:limit]
        with ThreadPoolExecutor(max_workers=4) as pool:
            for start in range(0, len(urls), 24):
                batch = urls[start:start + 24]
                for url, card in zip(batch, pool.map(fetch, batch)):
                    records[url] = card
                    db.execute("INSERT OR REPLACE INTO cards VALUES(?,?,?,?,?)", (url, *card, time.time()))
                db.commit()
                print(f"Карточки {start + len(batch)}/{len(urls)}", flush=True)
                if any(records[u][2] == "429" for u in batch):
                    print("Источник ограничил запросы. Сохранены уже полученные карточки.")
                    break
        return records
    finally:
        db.close()
