import json
import math
import re
import hashlib
from pathlib import Path
from collections import Counter

LEVELS = ["Стажёр", "Джуниор", "Мидл", "Сеньор", "Лид"]
UNKNOWN = "Не указан"
MODEL = Path(__file__).with_name("grades.json")
SITES = ("hh.ru", "Хабр Карьера")
THRESHOLD = .85


def tokens(title, body, exp):
    return [word for word in re.findall(r"[\w+#]+", (title + " " + body + " " + exp).casefold())
            if not re.fullmatch(r"стаж[её]р\w*|intern\w*|trainee|джун\w*|младш\w*|junior|jr|мидд?л|middle|mid|сеньор|синьор|старш\w*|senior|sr|лид|ведущ\w*|тимлид|техлид|(?:team|tech)?lead", word)]


def predict(model, title, body, exp):
    if len(body.strip()) < 120:
        return None, None
    features = {w: (1 + math.log(n))*model["words"][w][0]
                for w,n in Counter(tokens(title, body, exp)).items() if w in model["words"]}
    if len(features) < 8:
        return None, None
    norm = math.sqrt(sum(x*x for x in features.values()))
    scores = list(model["bias"])
    for w, x in features.items():
        for i, weight in enumerate(model["words"][w][1:]):
            scores[i] += x * weight / norm
    best = max(scores)
    return model["classes"][scores.index(best)], 1/sum(math.exp(v-best) for v in scores)


def passed(results):
    return (results["coverage"] >= .2 and all(
        results[s]["macro_f1"] >= .75 and results[s]["accuracy"] >= THRESHOLD
        and all(results[s]["support"].get(g,0) for g in LEVELS) for s in SITES))


def load(base):
    raw = MODEL.read_bytes()
    model = json.loads(raw)
    try:
        info = json.loads((base/"validation.json").read_text(encoding="utf8"))
        return model, info["model"] == hashlib.sha256(raw).hexdigest() and passed(info)
    except (OSError, ValueError, KeyError, TypeError):
        return model, False
