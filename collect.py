# -*- coding: utf-8 -*-
"""Сбор отчётов из чата MAX -> база data.xlsx (GitHub Actions).
Каждый прогон пересобирает данные из всей доступной истории чата заново.
Из накопленной базы сохраняются только записи старше самой ранней даты,
которую отдал API (за пределами его памяти).

Два слоя данных:
- «Детально» / «Фамилия x Контроль» — зачёт каждому участнику (совместная
  работа засчитывается каждому);
- «Факт детально» / «Факт по видам контроля» — сколько контроля проведено
  фактически (совместная запись считается один раз).

Отдельный слой «Норма выработка» — чел·час по фамилиям:
количество объектов контроля × норма на измерение 1 специалистом ЭКСПЕРТНО
(чел·час) × итоговый корректирующий коэффициент. Учитываются все методы.
"""

import os
import re
import difflib
from datetime import datetime, timezone, timedelta

import requests
import pandas as pd
from openpyxl.chart import BarChart, Reference

API = "https://platform-api2.max.ru"
TOKEN = os.environ.get("MAX_TOKEN", "")
CHAT_ID = os.environ.get("MAX_CHAT_ID", "")
H = {"Authorization": TOKEN}

XLSX_FILE = "data.xlsx"

DEBUG_RAW = False    # True — печатать текст каждого сообщения (для сверки)
DEBUG_CONCL = False  # True — печатать, сколько заключений найдено

# Параметры периода (задаются в workflow_dispatch или env)
REPORT_PERIOD = os.environ.get("REPORT_PERIOD", "month")   # month / prev / all
DATE_FROM_ARG = os.environ.get("DATE_FROM", "")            # ДД.ММ.ГГГГ
DATE_TO_ARG = os.environ.get("DATE_TO", "")                # ДД.ММ.ГГГГ

DETAIL_COLS = ["Фамилия", "Вид контроля", "Дата", "Время",
               "Количество", "Участников", "Текст"]
FACT_COLS = ["Вид контроля", "Дата", "Время",
             "Количество", "Участников", "Текст"]

# ---------------- БАЗА ФАМИЛИЙ ----------------
SURNAMES = [
    "Салахов", "Абдуллин", "Арифуллин", "Аскаров", "Ахметзянова",
    "Евстафьев", "Зарипова", "Зименкова", "Калачев", "Кедров",
    "Косенков", "Мазитов", "Миронов", "Мухамедзянова", "Петров",
    "Сафин", "Степанов", "Хадеева", "Хаметсафина", "Шустов",
]

FUZZY_THRESHOLD = 0.8

MSK = timezone(timedelta(hours=3))

# ---------------- МЕТОДЫ КОНТРОЛЯ ----------------
METHODS = ["ВИК", "ПВК", "МПД", "ПМД", "УЗК", "УЗД", "УЗТ", "МПК", "МИ", "МКК",
           "СА", "ЦАН", "ПЦА", "ВД", "РК", "УФК", "ЦД", "ТВ", "МГ"]

methods_alt = "|".join(METHODS)
METHOD_PAT = r"(?<![А-Яа-яA-Za-z])(" + methods_alt + r")(?![а-яё])"
METHOD_STRIP_RE = re.compile(METHOD_PAT, re.IGNORECASE)

CONCL_RE = re.compile(
    r"заключ[а-яё]*\s*(?:выдан[а-яё]*|оформлен[а-яё]*)?\s*[:\-–—]?\s*(\d+(?:[.,]\d+)?)",
    re.IGNORECASE
)

# Строка заключения: «Заключение выдано: Сафин М.Ф.: 1»
# Хвост после «заключение ... выдано:» содержит фамилии и число в конце.
CONCL_LINE_RE = re.compile(
    r"^\s*заключ[а-яё]*\s*(?:выдан[а-яё]*|оформлен[а-яё]*)?\s*[:\-–—]?\s*(.*)$",
    re.IGNORECASE
)
CONCL_TAIL_NUM_RE = re.compile(r"(\d+(?:[.,]\d+)?)\s*$")

# ФИКС: отметкой результата считаются ✅ ✔ ❌ ✖ ➖ — – −
# («ТВ (замеров): 10 ➖» — десять замеров, дефектов не найдено).
# Обычный дефис «-» отметкой НЕ считается (иначе «Нож - 2 шт.» ломается).
NUM_RE = re.compile(
    r"(?<![\wА-Яа-яA-Za-z/№.])(\d+(?:[.,]\d+)?)"
    r"\s*(образцов|образца|образцы|обр\.?(?![а-яё])"
    r"|изделий|изделия|изделие|изд\.?(?![а-яё])"
    r"|штук|штуки|шт(?![а-яё])|стыков|стыка|стыки|стык(?![а-яё])|ст(?![а-яё])"
    r"|замеров|замера|замер(?![а-яё])|точек|точки|точка|тчк\.?"
    # ФИКС: добавлены «анализов/анализа/анализ» как единицы счёта
    r"|анализ(?:ов|а|ом|у)?|анал\.?(?![а-яё])"
    r"|погонных?\s*метров?|погонных?|п\.?\s*м\.?|(?<![а-яё])пм\b|метров?)?"
    r"(\s*(?:✅|✔|❌|✖|➖|—|–|−)\uFE0F?)?"
    r"(?![А-Яа-яA-Za-z\d/-])"
)

RAZ_RE = re.compile(r"(\d+(?:[.,]\d+)?)\s*раз(?:а|ов)?(?![а-яё])", re.IGNORECASE)

def inside_parens(s, pos):
    o, c = s.rfind("(", 0, pos), s.rfind(")", 0, pos)
    return o > c and s.find(")", pos) != -1

def is_stage_not_count(qty_str, unit_raw):
    """«2,3 ст» — ступень компрессора (дробный номер), а не 2,3 стыка."""
    if not unit_raw or not qty_str:
        return False
    if "," not in qty_str and "." not in qty_str:
        return False
    u2 = re.sub(r"[\s.]", "", unit_raw.lower())
    return u2.startswith("ст")

WORDCHECK_RE = re.compile(
    r"(?<![А-Яа-яЁё\d])([А-Яа-яЁё]{2,})(?=\s*(?:✅|✔|❌|✖)\uFE0F?)",
    re.IGNORECASE
)

# ФИКС: в «белые» слова добавлен анализ/анализов — иначе
# «СА (анализов): 20 ➖» отбрасывалась целиком (число не считалось).
WHITE_RE = re.compile(
    r"(исправлен\w*|исправн\w*|поры?|трещин\w*|шлак\w*|непровар\w*|подрез\w*"
    r"|свищ\w*|включени\w*|включен\w*|царапин\w*|ризантин\w*|нержав\w*"
    r"|стык\w*|(?<![а-яё])ст(?![а-яё])|издел\w*|изд\.(?![а-яё])"
    r"|обр\.(?![а-яё])|образц\w*|шт\.(?![а-яё])"
    r"|анализ\w*|анал\.?(?![а-яё])"
    r"|замер\w*|точек|точки|тчк|погонн\w*|п\.?\s*м\.?|\bпм\b|метров?\b)",
    re.IGNORECASE
)

CLEAN_PREFIX_RE = re.compile(r"^[\s:,.()\[\]{}«»\"'✅✔❌✖➖\uFE0F+\-–—−=;]*$")

UNIT_HINT_RE = re.compile(
    r"(стык\w*|(?<![а-яё])ст(?![а-яё])|издел\w*|изд\.(?![а-яё])"
    r"|обр\.(?![а-яё])|образц\w*|погонн\w*|п\.?\s*м\.?|\bпм\b)",
    re.IGNORECASE
)

LIST_BRACKET_RE = re.compile(r"^\s*\(([^()]*,[^()]*)\)")

ALIAS = {"ЦД": "ПВК", "УЗД": "УЗК", "ПМД": "МПК"}

# ---------------- НОРМЫ ВЫРАБОТКИ ----------------
# (норма на измерение 1 специалистом ЭКСПЕРТНО, чел·час; корр. коэффициент)
NORMS = {
    "УЗТ":        (0.020, 2.399),
    "ПВК":        (0.367, 2.329),
    "СА":         (0.110, 1.076),
    "УЗК":        (0.650, 2.399),
    "УЗК стыков": (0.650, 2.399),
    "МИ":         (1.020, 1.507),
    "ТВ":         (0.060, 1.076),
    "МГ":         (1.500, 1.076),
    "РК":         (1.000, 2.399),
    "ВИК":        (0.100, 2.329),
    "МПК":        (0.330, 2.189),
    "МПД":        (0.330, 2.189),
    "МКК":        (4.000, 1.076),
    "Заключений": (0.330, 1.100),
}

def classify_unit(u, method):
    if not u:
        return ""
    u2 = re.sub(r"[\s.]", "", u.lower())
    if u2.startswith("ст"):
        return "стыков"
    if u2.startswith("п") and "м" in u2:
        return "п.м."
    return "шт"

def hint_unit(prefix):
    m = UNIT_HINT_RE.search(prefix)
    if not m:
        return ""
    u2 = re.sub(r"[\s.]", "", m.group(1).lower())
    if u2.startswith("ст"):
        return "стыков"
    if u2.startswith("п") and "м" in u2:
        return "п.м."
    return "шт"

def prefix_is_clean(p):
    cleaned = METHOD_STRIP_RE.sub(" ", WHITE_RE.sub(" ", p))
    return CLEAN_PREFIX_RE.fullmatch(cleaned) is not None

def method_label(method, unit):
    method = ALIAS.get(method, method)
    if method == "УЗК" and unit == "стыков":
        return "УЗК стыков"
    return method

def apply_item(items, method, unit, qty):
    if unit == "п.м.":
        items.append((method_label(method, unit), 1.0))
    else:
        items.append((method_label(method, unit), qty))

COLUMN_ORDER = ["ВИК", "МПД", "РК", "УЗК", "УЗК стыков", "УЗТ", "МИ", "МКК",
                "ПВК", "МПК", "СА", "ТВ", "МГ", "Заключений"]

# ---------------- ПОИСК ФАМИЛИЙ ----------------
def norm(s):
    return s.lower().replace("ё", "е")

def stem_of(surname):
    n = norm(surname)
    if len(n) > 4 and n[-1] in "ая":
        return n[:-1]
    return n

SURNAME_STEMS = sorted([(s, stem_of(s)) for s in SURNAMES],
                       key=lambda x: -len(x[1]))

# ФИКС (калачи): слова-детали, похожие на фамилии, в фамилии не превращаем.
# «калач/калачи/калачей» — деталь змеевика, а не фамилия Калачев.
# Без этого фильтра «калачей» через нечёткое сравнение давало зачёт Калачеву.
SURNAME_STOP_RE = re.compile(r"^калач", re.IGNORECASE)

def find_surnames(line):
    words = re.findall(r"[а-яa-z]+", norm(line))
    found = []
    for canon, stem in SURNAME_STEMS:
        for w in words:
            if len(w) < 4:
                continue
            if SURNAME_STOP_RE.match(w):
                # калач/калачи/калачей и прочие формы — это деталь, не фамилия
                continue
            if w.startswith(stem) and (len(w) - len(stem)) <= 3:
                matched = True
            elif difflib.SequenceMatcher(None, w, stem).ratio() >= FUZZY_THRESHOLD:
                matched = True
            else:
                matched = False
            if matched:
                found.append(canon)
                break
    return found

# ---------------- РАЗБОР ТЕКСТА ----------------
def rest_is_eol(seg, pos):
    rest = seg[pos:].lstrip()
    return rest == "" or rest[0] in ".,;:)!?"

def extract_items(line, orphan_in=None, carry_pending=None):
    """Возвращает (items, orphans, pending_left)."""
    items, orphan_out = [], []
    has_compressor = "компрессор" in line.lower()

    matches = list(re.finditer(METHOD_PAT, line, re.IGNORECASE))

    if not matches:
        raz = [(float(m.group(1).replace(",", ".")), "шт")
               for m in RAZ_RE.finditer(line) if inside_parens(line, m.start())]
        if raz:
            orph = raz
        else:
            num_units = [classify_unit(n.group(2), "")
                         for n in NUM_RE.finditer(line) if n.group(2)]
            has_other = any(u != "п.м." for u in num_units)
            orph = []
            for n in NUM_RE.finditer(line):
                unit_raw = n.group(2)
                if not unit_raw:
                    continue
                if is_stage_not_count(n.group(1), unit_raw):
                    continue
                if has_compressor and classify_unit(unit_raw, "") == "стыков":
                    continue
                unit = classify_unit(unit_raw, "")
                qty = float(n.group(1).replace(",", "."))
                if unit == "п.м." and has_other and inside_parens(line, n.start()):
                    continue
                orph.append((qty, unit))
            for w in WORDCHECK_RE.finditer(line):
                token = w.group(1)
                if WHITE_RE.fullmatch(token) or token.isdigit():
                    continue
                orph.append((1.0, "шт"))
        if carry_pending:
            for method in carry_pending:
                for oq, ou in orph:
                    apply_item(items, method, ou, oq)
            return items, [], list(carry_pending)
        return items, orph, list(carry_pending or [])

    pending = []
    prev_end = 0

    for idx, m in enumerate(matches):
        gap = line[prev_end:m.start()]
        if pending and not prefix_is_clean(gap):
            pending = []
        prev_end = m.end()

        seg_end = matches[idx + 1].start() if idx + 1 < len(matches) else len(line)
        seg = line[m.end():seg_end]
        method_name = m.group(1).upper()
        seg_has_compressor = has_compressor or "компрессор" in seg.lower()

        entries = []
        entry_marks = []   # у каждого entry: была ли своя отметка (✅/❌/➖)
        last_ok = 0
        prev_unit = ""

        seg_num_units = [classify_unit(n.group(2), method_name)
                         for n in NUM_RE.finditer(seg) if n.group(2)
                         and not is_stage_not_count(n.group(1), n.group(2))
                         and not (seg_has_compressor
                                  and classify_unit(n.group(2), "") == "стыков")]
        has_other_num = any(u != "п.м." for u in seg_num_units)

        lb = LIST_BRACKET_RE.match(seg)
        if lb and "," in lb.group(1):
            parts = [p.strip() for p in lb.group(1).split(",") if p.strip()]
            inner = []
            inner_marks = []
            for p in parts:
                m2 = NUM_RE.search(p)
                if m2 and (m2.group(2) or re.search(r"[✅✔❌✖]", p[m2.end():])) \
                        and not is_stage_not_count(m2.group(1), m2.group(2)):
                    qty = float(m2.group(1).replace(",", "."))
                    unit = classify_unit(m2.group(2), method_name) or "шт"
                    inner.append((qty, unit))
                    inner_marks.append(bool(m2.group(3)))
            if inner:
                entries.extend(inner)
                entry_marks.extend(inner_marks)
                last_ok = lb.end()
            else:
                rest = seg[lb.end():]
                mn = NUM_RE.search(rest)
                if mn and (mn.group(2)
                           or re.search(r"[✅✔❌✖]", rest[mn.end():mn.end() + 3])
                           or rest_is_eol(rest, mn.end())) \
                        and not is_stage_not_count(mn.group(1), mn.group(2)):
                    qty = float(mn.group(1).replace(",", "."))
                    unit = classify_unit(mn.group(2), method_name)
                    entries.append((qty, unit))
                    entry_marks.append(bool(mn.group(3)))
                    prev_unit = unit
                    last_ok = lb.end() + mn.end()
                else:
                    entries.append((float(len(parts)), "шт"))
                    entry_marks.append(False)
                    last_ok = lb.end()

        raz_matches = [rm for rm in RAZ_RE.finditer(seg)
                       if inside_parens(seg, rm.start())]
        if raz_matches:
            entries = [(float(rm.group(1).replace(",", ".")), "шт")
                       for rm in raz_matches]
            entry_marks = [False] * len(entries)
            last_ok = raz_matches[-1].end()
        else:
            events = []
            for n in NUM_RE.finditer(seg):
                events.append((n.start(), "num", n))
            for w in WORDCHECK_RE.finditer(seg):
                events.append((w.start(), "word", w))
            events.sort(key=lambda e: e[0])

            for pos, kind, ev in events:
                if pos < last_ok:
                    continue
                if kind == "num":
                    unit_raw, check = ev.group(2), ev.group(3)
                    raw_prefix = seg[last_ok:ev.start()]
                    if unit_raw:
                        pass
                    else:
                        if not (check or rest_is_eol(seg, ev.end())):
                            continue
                        if not prefix_is_clean(raw_prefix):
                            continue
                    if is_stage_not_count(ev.group(1), unit_raw):
                        continue
                    if seg_has_compressor and unit_raw \
                            and classify_unit(unit_raw, "") == "стыков":
                        continue
                    qty = float(ev.group(1).replace(",", "."))
                    if unit_raw:
                        unit = classify_unit(unit_raw, method_name)
                    else:
                        unit = hint_unit(raw_prefix) or prev_unit
                    if (unit == "п.м." and has_other_num
                            and inside_parens(seg, ev.start())):
                        continue
                    entries.append((qty, unit))
                    entry_marks.append(bool(check))
                    prev_unit = unit
                    last_ok = ev.end()
                else:
                    token = ev.group(1)
                    if WHITE_RE.fullmatch(token) or token.isdigit():
                        continue
                    raw_prefix = seg[last_ok:ev.start()]
                    if not prefix_is_clean(raw_prefix):
                        continue
                    cm = re.search(r"[✅✔❌✖]\uFE0F?", seg[ev.end():ev.end() + 3])
                    entries.append((1.0, "шт"))
                    entry_marks.append(True)
                    last_ok = ev.end() + (cm.end() if cm else 0)

        # «Итог N ✅/❌/➖, дальше детализация (Нож - 2 шт., 2 образца)»:
        # если первая запись отмечена, а следующая — без отметки, то это
        # расшифровка итога, а не дополнительный объём — её не суммируем.
        if entry_marks and entry_marks[0] and len(entries) > 1:
            entries = [e for e, mk in zip(entries, entry_marks) if mk]

        pending.append(method_name)
        if entries:
            qty, unit = entries[0]
            for method in pending:
                apply_item(items, method, unit, qty)
            for extra_qty, extra_unit in entries[1:]:
                apply_item(items, method_name, extra_unit, extra_qty)
            pending = []
        elif pending and orphan_in:
            for method in pending:
                for oq, ou in orphan_in:
                    apply_item(items, method, ou, oq)
            pending = []

    return items, orphan_out, pending

def parse_text(full_text):
    """Разбор сообщения на блоки по фамилиям.

    Строки заключений («Заключение выдано: Сафин М.Ф.: 1») разбираются
    отдельно: фамилии берутся из самой строки, число — в конце строки.
    Разделитель «---» сбрасывает перенос методов на следующую строку.
    """
    lines = [l.strip() for l in (full_text or "").splitlines() if l.strip()]
    blocks = []
    concl_events = []
    cur_labels, cur_items, orphan, carry = None, [], [], None

    for l in lines:
        # Разделитель — сброс «висящих» методов и сирот
        if re.fullmatch(r"[-–—=_*\s]+", l):
            carry, orphan = None, []
            continue

        # Строка заключения
        mc = CONCL_LINE_RE.match(l)
        if mc:
            tail = mc.group(1)
            qm = CONCL_TAIL_NUM_RE.search(tail)
            if qm:
                qty = float(qm.group(1).replace(",", "."))
                labels = find_surnames(tail)
                if labels:
                    concl_events.append((labels, qty))
                else:
                    concl_events.append((None, qty))
                if DEBUG_CONCL:
                    who = ", ".join(labels) if labels else "все фамилии сообщения"
                    print(f"  [DEBUG] заключение: {who} +{qty:g}")
                continue
            # числа в строке нет — разбираем как обычную строку

        names = find_surnames(l)
        if names:
            if cur_labels is not None:
                blocks.append((cur_labels, cur_items))
            cur_labels, cur_items = names, []
            it, new_orph, carry = extract_items(l, [], None)
            cur_items.extend(it)
            orphan = new_orph
            continue

        it, new_orph, carry = extract_items(l, orphan, carry)
        cur_items.extend(it)
        if new_orph:
            orphan = new_orph
        elif re.search(METHOD_PAT, l, re.IGNORECASE):
            orphan = []

    if cur_labels is not None:
        blocks.append((cur_labels, cur_items))

    # Фолбэк: заключения без строки «заключение ... выдано» — по всему тексту
    if not concl_events:
        all_concl = CONCL_RE.findall(full_text)
        total_concl = sum(float(m.replace(",", ".")) for m in all_concl)
        if total_concl > 0:
            if blocks:
                all_labels = []
                for labels, _ in blocks:
                    for label in labels:
                        if label not in all_labels:
                            all_labels.append(label)
                concl_events.append((all_labels, total_concl))
            else:
                concl_events.append((None, total_concl))
            if DEBUG_CONCL:
                print(f"  [DEBUG] заключений (фолбэк): сумма {total_concl:g}")

    return blocks, concl_events

def collect_text(message):
    return (message.get("body", {}) or {}).get("text", "") or ""

# ---------------- ПЕРИОД ОТЧЁТА ----------------
def parse_date(s):
    """Понимает и ДД.ММ.ГГГГ, и ММ.ДД.ГГГГ: если одно из чисел больше 12,
    по нему однозначно определяется порядок."""
    s = s.strip().replace("-", ".").replace("/", ".")
    a, b, y = s.split(".")
    a, b, y = int(a), int(b), int(y)
    if a > 12:            # «17.12.2026» — день.месяц
        d, m = a, b
    elif b > 12:          # «12.17.2026» — месяц.день
        d, m = b, a
    else:                 # оба не больше 12 — считаем день.месяц
        d, m = a, b
    return datetime(y, m, d).replace(tzinfo=MSK)

def resolve_period():
    """Возвращает (date_from, date_to, подпись) в МСК."""
    now = datetime.now(MSK)
    if DATE_FROM_ARG and DATE_TO_ARG:
        return parse_date(DATE_FROM_ARG), \
               parse_date(DATE_TO_ARG).replace(hour=23, minute=59, second=59), \
               f"произвольный {DATE_FROM_ARG} — {DATE_TO_ARG}"
    if REPORT_PERIOD == "all":
        return datetime(2000, 1, 1, tzinfo=MSK), now, "весь накопленный период"
    if REPORT_PERIOD == "prev":
        first_this = now.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
        last_prev = first_this - timedelta(days=1)
        first_prev = last_prev.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
        return first_prev, last_prev.replace(hour=23, minute=59, second=59), \
               f"прошлый месяц {first_prev:%m.%Y}"
    first = now.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    return first, now, f"текущий месяц с {first:%d.%m.%Y}"

# ---------------- ИСТОРИЯ СООБЩЕНИЙ (рецепт из Colab) ----------------
def fetch_history(chat_id, max_pages=100, page_size=100):
    """Дедупликация по mid (защита от перекрытия страниц пагинации)."""
    all_msgs, seen_mids = [], set()
    oldest = None
    for _ in range(max_pages):
        url = f"{API}/messages?chat_id={chat_id}&count={page_size}"
        if oldest is not None:
            url += "&from=" + str(oldest)
        r = requests.get(url, headers=H, timeout=30).json()
        batch = r.get("messages", [])
        if not batch:
            break
        new = []
        for m in batch:
            mid = (m.get("body", {}) or {}).get("mid")
            if mid:
                if mid in seen_mids:
                    continue
                seen_mids.add(mid)
            new.append(m)
        if not new:
            break
        all_msgs.extend(new)
        oldest = min(m.get("timestamp", 0) for m in new)
        if len(batch) < page_size:
            break
    return all_msgs

# ---------------- НАКОПЛЕННАЯ БАЗА (старый хвост за пределами памяти API) ----------------
def load_old_store():
    """Читает старую базу. Возвращает (detail, fact, формат_ок)."""
    empty_detail = pd.DataFrame(columns=DETAIL_COLS)
    empty_fact = pd.DataFrame(columns=FACT_COLS)
    if not os.path.exists(XLSX_FILE):
        return empty_detail, empty_fact, False
    try:
        xls = pd.ExcelFile(XLSX_FILE)
        if "Детально" not in xls.sheet_names:
            print("В data.xlsx нет листа «Детально» (старый формат).",
                  "Старый файл сохранён как data_old.xlsx.")
            os.replace(XLSX_FILE, "data_old.xlsx")
            return empty_detail, empty_fact, False
        df = pd.read_excel(xls, sheet_name="Детально")
        fact = empty_fact
        if "Факт детально" in xls.sheet_names:
            fact = pd.read_excel(xls, sheet_name="Факт детально")
        print("Прочитана старая база:", len(df), "зачётных /", len(fact), "фактических")
        return df, fact, True
    except Exception as e:
        print("Не удалось прочитать старую базу:", e)
        return empty_detail, empty_fact, False

# ---------------- MAIN ----------------
def main():
    if not TOKEN or not CHAT_ID:
        print("Нет MAX_TOKEN или MAX_CHAT_ID — проверьте секреты репозитория.")
        return

    date_from, date_to, period_label = resolve_period()
    print("Период отчёта:", period_label)
    ts_from = int(date_from.timestamp() * 1000)
    ts_to = int(date_to.timestamp() * 1000)

    messages = fetch_history(CHAT_ID)
    print("Получено сообщений из истории:", len(messages))
    if messages:
        oldest_ts = min(m["timestamp"] for m in messages)
        print("Диапазон истории (что отдал API):",
              datetime.fromtimestamp(oldest_ts / 1000, MSK),
              "-",
              datetime.fromtimestamp(max(m["timestamp"] for m in messages) / 1000, MSK))

    new_rows = []
    fact_rows = []

    for m in messages:
        text = collect_text(m)
        if not text:
            continue

        ts = m.get("timestamp", 0)
        dt = datetime.fromtimestamp(ts / 1000, MSK)
        in_period = ts_from <= ts <= ts_to   # печать в лог — только за период

        if DEBUG_RAW:
            print("---- текст сообщения ----")
            print(text)

        blocks, concl_events = parse_text(text)

        for labels, items in blocks:
            # Зачёт каждому участнику
            for method, qty in items:
                for label in labels:
                    new_rows.append({"Фамилия": label,
                                     "Вид контроля": method,
                                     "Дата": dt.strftime("%d.%m.%Y"),
                                     "Время": dt.strftime("%H:%M"),
                                     "Количество": qty,
                                     "Участников": len(labels),
                                     "Текст": text[:150]})
                # Факт: совместная запись считается один раз
                fact_rows.append({"Вид контроля": method,
                                  "Дата": dt.strftime("%d.%m.%Y"),
                                  "Время": dt.strftime("%H:%M"),
                                  "Количество": qty,
                                  "Участников": len(labels),
                                  "Текст": text[:150]})
            if items and in_period:
                tag = f" ({len(labels)} чел., факт x1)" if len(labels) > 1 else ""
                print(f"  {dt.strftime('%d.%m %H:%M')} | {', '.join(labels)} | "
                      f"{items}{tag}")

        for labels, qty in concl_events:
            if labels:
                for label in labels:
                    new_rows.append({"Фамилия": label,
                                     "Вид контроля": "Заключений",
                                     "Дата": dt.strftime("%d.%m.%Y"),
                                     "Время": dt.strftime("%H:%M"),
                                     "Количество": qty,
                                     "Участников": len(labels),
                                     "Текст": text[:150]})
            else:
                new_rows.append({"Фамилия": "",
                                 "Вид контроля": "Заключений",
                                 "Дата": dt.strftime("%d.%m.%Y"),
                                 "Время": dt.strftime("%H:%M"),
                                 "Количество": qty,
                                 "Участников": 0,
                                 "Текст": text[:150]})
            # Факт: заключения по совместному блоку считаются один раз
            fact_rows.append({"Вид контроля": "Заключений",
                              "Дата": dt.strftime("%d.%m.%Y"),
                              "Время": dt.strftime("%H:%M"),
                              "Количество": qty,
                              "Участников": len(labels) if labels else 0,
                              "Текст": text[:150]})
            if DEBUG_CONCL and qty and in_period:
                print(f"  ЗАКЛЮЧЕНИЙ +{qty:g} ({dt:%d.%m %H:%M})")

    print("Разобрано строк (зачёт):", len(new_rows))
    print("Записей факта (совместные — один раз):", len(fact_rows))

    # --- Пересборка базы: старый хвост (до начала истории API) + свежий разбор ---
    store, fact_store, ok_format = load_old_store()
    cutoff = None
    if messages:
        oldest_ts = min(m["timestamp"] for m in messages)
        cutoff = datetime.fromtimestamp(oldest_ts / 1000, MSK).strftime("%d.%m.%Y")

    if cutoff is not None and ok_format and not store.empty:
        keep = pd.to_datetime(store["Дата"], format="%d.%m.%Y", errors="coerce") \
              < pd.Timestamp(cutoff)
        dropped = len(store) - int(keep.sum())
        store = store[keep]
        print("Из старой базы оставлено строк:", len(store),
              "| удалено (покрыто свежим разбором):", dropped)
    if cutoff is not None and ok_format and not fact_store.empty:
        keep_f = pd.to_datetime(fact_store["Дата"], format="%d.%m.%Y",
                                errors="coerce") < pd.Timestamp(cutoff)
        fact_store = fact_store[keep_f]

    df_new = pd.DataFrame(new_rows)
    if not df_new.empty:
        store = pd.concat([store, df_new], ignore_index=True)
    fact_new = pd.DataFrame(fact_rows)
    if not fact_new.empty:
        fact_store = pd.concat([fact_store, fact_new], ignore_index=True)
    if store.empty and fact_store.empty:
        print("База пуста — нечего сохранять.")
        return

    store = store.reindex(columns=DETAIL_COLS)
    fact_store = fact_store.reindex(columns=FACT_COLS)
    store = store.sort_values(["Дата", "Время"], ignore_index=True)
    fact_store = fact_store.sort_values(["Дата", "Время"], ignore_index=True)

    # --- Отбор за период ---
    store["_dt"] = pd.to_datetime(store["Дата"], format="%d.%m.%Y")
    mask = (store["_dt"] >= pd.Timestamp(date_from.replace(tzinfo=None))) \
         & (store["_dt"] <= pd.Timestamp(date_to.replace(tzinfo=None)))
    period_df = store[mask].drop(columns="_dt")
    print("Строк за выбранный период (зачёт):", len(period_df))

    fact_store["_dt"] = pd.to_datetime(fact_store["Дата"], format="%d.%m.%Y")
    fmask = (fact_store["_dt"] >= pd.Timestamp(date_from.replace(tzinfo=None))) \
          & (fact_store["_dt"] <= pd.Timestamp(date_to.replace(tzinfo=None)))
    fact_period = fact_store[fmask].drop(columns="_dt")

    # --- Сводки за период ---
    df = period_df[period_df["Вид контроля"] != "Заключений"]
    if not period_df.empty:
        pivot = period_df.pivot_table(index="Фамилия", columns="Вид контроля",
                                      values="Количество", aggfunc="sum",
                                      fill_value=0)
    else:
        pivot = pd.DataFrame()

    if not pivot.empty:
        cols = [c for c in COLUMN_ORDER if c in pivot.columns]
        cols += sorted(c for c in pivot.columns if c not in COLUMN_ORDER)
        pivot = pivot[cols]
        pivot["ИТОГО"] = pivot.sum(axis=1)   # включая столбец «Заключений»
        pivot.loc["ВСЕГО"] = pivot.sum(axis=0)

    # Факт по видам контроля: совместные записи считаются один раз
    if not fact_period.empty:
        fact_by_method = fact_period.groupby("Вид контроля")["Количество"].sum() \
                                    .sort_values(ascending=False)
    else:
        fact_by_method = pd.Series(dtype=float)

    if not df.empty:
        by_method = df.groupby("Вид контроля")["Количество"].sum() \
                      .sort_values(ascending=False)
    else:
        by_method = pd.Series(dtype=float)
    concl_sum = period_df[period_df["Вид контроля"] == "Заключений"]["Количество"].sum()
    if concl_sum:
        by_method["Заключений"] = concl_sum

    # По фамилиям: все методы контроля + заключения + общий итог,
    # сортировка по ИТОГО по убыванию
    if not pivot.empty:
        by_surname = pivot.drop(index="ВСЕГО").sort_values("ИТОГО",
                                                           ascending=False)
    else:
        by_surname = pd.DataFrame()

    # --- Норма выработка: чел·час = количество × норма × коэффициент ---
    if not period_df.empty:
        norm_missing = sorted(set(period_df["Вид контроля"]) - set(NORMS))
        if norm_missing:
            print("ВНИМАНИЕ: нет норм для методов (в чел·час не войдут):",
                  ", ".join(norm_missing))
        nr = period_df.copy()
        nr["Фамилия"] = nr["Фамилия"].replace("", "Без фамилии")
        nr["_норма"] = nr["Вид контроля"].map(
            lambda m: NORMS.get(m, (None, None))[0])
        nr = nr[nr["_норма"].notna()]
        nr["_коэфф"] = nr["Вид контроля"].map(lambda m: NORMS[m][1])
        nr["чел·час"] = (nr["Количество"] * nr["_норма"] * nr["_коэфф"]).round(3)
        if not nr.empty:
            norm_pivot = nr.pivot_table(index="Фамилия", columns="Вид контроля",
                                        values="чел·час", aggfunc="sum",
                                        fill_value=0.0)
        else:
            norm_pivot = pd.DataFrame()
    else:
        norm_pivot = pd.DataFrame()

    if not norm_pivot.empty:
        cols_n = [c for c in COLUMN_ORDER if c in norm_pivot.columns]
        cols_n += sorted(c for c in norm_pivot.columns if c not in COLUMN_ORDER)
        norm_pivot = norm_pivot[cols_n].round(3)
        norm_pivot["ИТОГО"] = norm_pivot.sum(axis=1).round(3)
        norm_pivot = norm_pivot.sort_values("ИТОГО", ascending=False)
        norm_pivot.loc["ВСЕГО"] = norm_pivot.sum(axis=0).round(3)
        norm_total = float(norm_pivot.loc["ВСЕГО", "ИТОГО"])
    else:
        norm_total = 0.0

    # --- Запись базы и дашборда ---
    with pd.ExcelWriter(XLSX_FILE, engine="openpyxl") as writer:
        store.to_excel(writer, sheet_name="Детально", index=False)
        fact_store.to_excel(writer, sheet_name="Факт детально", index=False)

        if not pivot.empty:
            pivot.reset_index().to_excel(writer, sheet_name="Фамилия x Контроль",
                                         index=False)
        if len(by_method):
            by_method.reset_index().to_excel(writer, sheet_name="По видам контроля",
                                             index=False)
        if len(fact_by_method):
            fact_by_method.reset_index().to_excel(
                writer, sheet_name="Факт по видам контроля", index=False)
        if not by_surname.empty:
            by_surname.reset_index().to_excel(writer, sheet_name="По фамилиям",
                                              index=False)
        if not norm_pivot.empty:
            norm_pivot.reset_index().to_excel(writer, sheet_name="Норма выработка",
                                              index=False)

        book = writer.book
        ws_d = book.create_sheet("Дашборд")
        ws_d["B1"] = f"Отчёт за период: {period_label}"
        ws_d["B2"] = f"Сформирован: {datetime.now(MSK):%d.%m.%Y %H:%M}"

        if len(fact_by_method):
            ws_f = writer.sheets["Факт по видам контроля"]
            ch = BarChart()
            ch.type = "bar"
            ch.title = f"Проведено фактически по видам контроля ({period_label})"
            ch.height, ch.width = 10, 18
            data = Reference(ws_f, min_col=2, min_row=1,
                             max_row=len(fact_by_method) + 1)
            cats = Reference(ws_f, min_col=1, min_row=2,
                             max_row=len(fact_by_method) + 1)
            ch.add_data(data, titles_from_data=True)
            ch.set_categories(cats)
            ch.legend = None
            ws_d.add_chart(ch, "B4")

        if not by_surname.empty:
            ws_s = writer.sheets["По фамилиям"]
            ch2 = BarChart()
            ch2.type = "col"
            ch2.title = f"ИТОГО по фамилиям, вкл. заключения ({period_label})"
            ch2.height, ch2.width = 10, 22
            data2 = Reference(ws_s, min_col=len(by_surname.columns) + 1,
                              min_row=1, max_row=len(by_surname) + 1)
            cats2 = Reference(ws_s, min_col=1, min_row=2,
                              max_row=len(by_surname) + 1)
            ch2.add_data(data2, titles_from_data=True)
            ch2.set_categories(cats2)
            ch2.legend = None
            ws_d.add_chart(ch2, "B26")

        if not norm_pivot.empty:
            ws_d["B47"] = f"Норма выработка всего: {norm_total:.2f} чел·час"
            ws_n = writer.sheets["Норма выработка"]
            ch3 = BarChart()
            ch3.type = "col"
            ch3.title = f"Норма выработка, чел·час по фамилиям ({period_label})"
            ch3.height, ch3.width = 10, 22
            # последняя строка листа — «ВСЕГО», в диаграмму не включаем
            data3 = Reference(ws_n, min_col=len(norm_pivot.columns) + 1,
                              min_row=1, max_row=len(norm_pivot))
            cats3 = Reference(ws_n, min_col=1, min_row=2,
                              max_row=len(norm_pivot))
            ch3.add_data(data3, titles_from_data=True)
            ch3.set_categories(cats3)
            ch3.legend = None
            ws_d.add_chart(ch3, "B49")

    print()
    print("ФАКТИЧЕСКИ ПРОВЕДЕНО по видам контроля (совместные — один раз):")
    if len(fact_by_method):
        print(fact_by_method.to_string())
    else:
        print("  нет данных за период")
    print()
    print("ЗАЧЁТ ПО ФАМИЛИЯМ за период (каждому — полный объём совместной работы):")
    if not by_surname.empty:
        print(by_surname.to_string())
        print()
    print("НОРМА ВЫРАБОТКА, чел·час (количество × норма × коэффициент):")
    if not norm_pivot.empty:
        print(norm_pivot.to_string())
        print(f"ИТОГО чел·час за период: {norm_total:.2f}")
        print()
    print("Всего строк в накопленной базе:", len(store),
          "| факт:", len(fact_store))
    print("Файл", XLSX_FILE, "готов. Период:", period_label)

if __name__ == "__main__":
    main()
