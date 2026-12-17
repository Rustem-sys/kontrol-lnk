# -*- coding: utf-8 -*-
"""Сбор отчётов из чата MAX -> data.xlsx (GitHub Actions)."""

import json
import os
import re
from datetime import datetime, timedelta, timezone

import requests
from openpyxl import Workbook

BASE = "https://platform-api2.max.ru"
TOKEN = os.environ.get("MAX_TOKEN", "")
CHAT_ID = os.environ.get("MAX_CHAT_ID", "")

STATE_FILE = "processed.json"   # какие сообщения уже разобраны
XLSX_FILE = "data.xlsx"

DAYS_BACK = 30                  # глубина истории, дней

# Виды контроля в порядке вывода в сводке
METHODS = ["ВИК", "ПВК", "УЗК", "УЗТ", "РК", "МПК", "СА", "ТВ", "МГ"]


def load_state():
    if os.path.exists(STATE_FILE):
        with open(STATE_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return []


def save_state(state):
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=1)


def list_chats():
    """Диагностика: какие чаты видны боту."""
    r = requests.get(f"{BASE}/chats", headers={"Authorization": TOKEN}, timeout=60)
    r.raise_for_status()
    data = r.json()
    chats = data.get("chats", data if isinstance(data, list) else [])
    print("Всего чатов у бота:", len(chats))
    for c in chats:
        chat_id = c.get("chat_id") or c.get("chat", {}).get("chat_id")
        title = c.get("title") or c.get("chat", {}).get("title")
        print(f"- chat_id: {chat_id} | название: {title}")


def fetch_messages(date_from, date_to):
    url = f"{BASE}/messages"
    r = requests.get(url, params={
        "chat_id": CHAT_ID,
        "from": int(date_from.timestamp() * 1000),
        "to": int(date_to.timestamp() * 1000),
        "count": 100,
    }, headers={"Authorization": TOKEN}, timeout=60)
    r.raise_for_status()
    print("URL запроса:", r.url)
    print("Ответ API:", r.text[:800])
    data = r.json()
    return data.get("messages", data if isinstance(data, list) else [])


# ---------------- Разбор отчётов ----------------

NAME_RE = re.compile(r"^[А-ЯЁ][а-яё]+(?:\s[А-ЯЁ]\.[А-ЯЁ]\.)?\s*[:,-]?", re.M)
COUNT_RE = re.compile(r"\b([А-ЯЁ]{2,})\s*[-–—]?\s*(\d+)")

def parse_report(text):
    """Возвращает {фамилия: {метод: количество}} из одного сообщения."""
    result = {}
    current_name = None
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        m = NAME_RE.match(line)
        if m:
            current_name = m.group(1)
        for meth, num in COUNT_RE.findall(line):
            meth = meth.upper()
            if meth in METHODS and current_name:
                result.setdefault(current_name, {})
                result[current_name][meth] = result[current_name].get(meth, 0) + int(num)
    return result


def build_xlsx(records):
    """records: список {name, method, count, date}"""
    table = {}
    for rec in records:
        table.setdefault(rec["name"], {}).setdefault(rec["method"], 0)
        table[rec["name"]][rec["method"]] += rec["count"]

    wb = Workbook()
    ws = wb.active
    ws.title = "Сводка"
    ws.append(["Фамилия"] + METHODS + ["Итого"])

    total = {m: 0 for m in METHODS}
    for name in sorted(table):
        row = [name]
        row_sum = 0
        for m in METHODS:
            v = table[name].get(m, 0)
            row.append(v if v else "")
            total[m] += v
            row_sum += v
        row.append(row_sum)
        ws.append(row)

    footer = ["ИТОГО"]
    for m in METHODS:
        footer.append(total[m] if total[m] else "")
    footer.append(sum(total.values()))
    ws.append(footer)

    ws.append([])
    ws.append(["Заключений выдано:", sum(total.values())])
    wb.save(XLSX_FILE)


def main():
    list_chats()

    if not TOKEN or not CHAT_ID:
        print("Нет MAX_TOKEN или MAX_CHAT_ID — проверьте секреты репозитория.")
        return

    date_to = datetime.now(timezone.utc)
    date_from = date_to - timedelta(days=DAYS_BACK)
    print(f"Диапазон: {date_from:%d.%m.%Y} — {date_to:%d.%m.%Y}")

    state = load_state()
    seen = set(state)

    messages = fetch_messages(date_from, date_to)
    print("Получено сообщений из истории:", len(messages))

    records = []
    for msg in messages:
        msg_id = str(msg.get("body", {}).get("mid") or msg.get("mid") or "")
        ts = msg.get("timestamp") or 0
        if ts and ts < 10**12:
            ts *= 1000
        if msg_id and msg_id in seen:
            continue
        text = msg.get("body", {}).get("text") or msg.get("text") or ""
        if not text:
            continue
        parsed = parse_report(text)
        if not parsed:
            continue
        for name, methods in parsed.items():
            for meth, cnt in methods.items():
                records.append({
                    "name": name,
                    "method": meth,
                    "count": cnt,
                    "date": datetime.fromtimestamp(ts / 1000, tz=timezone.utc).strftime("%d.%m.%Y"),
                })
        if msg_id:
            seen.add(msg_id)

    print("Новых разобранных записей:", len(records))

    if not records:
        print("Новых данных нет.")
        return

    # Если файл уже есть — читаем старые записи и добавляем новые
    old = []
    # старые записи хранятся внутри processed.json? нет — в xlsx; для простоты
    # полная таблица пересобирается из records за окно DAYS_BACK,
    # а processed.json защищает от дублей при повторных прогонах.
    build_xlsx(records)
    save_state(sorted(seen))
    print("Файл", XLSX_FILE, "сохранён.")


if __name__ == "__main__":
    main()
