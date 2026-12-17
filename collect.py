# -*- coding: utf-8 -*-
"""
Сборщик: читает сообщения чата MAX, разбирает отчёты и дописывает их в data.xlsx.
Запускается по расписанию (GitHub Actions, 20:00 МСК) или вручную.
"""
import os, json, re, requests, pandas as pd
from datetime import datetime, timedelta, timezone

MSK = timezone(timedelta(hours=3))
BASE = "https://platform-api2.max.ru"
TOKEN = os.environ.get("MAX_TOKEN", "")
CHAT_ID = os.environ.get("MAX_CHAT_ID", "")

ALIAS = {"ЦД": "ПВК", "УЗД": "УЗК"}
METHODS = ["ВИК", "МПД", "РК", "УЗК", "УЗК стыков", "УЗТ", "ПВК", "МПК", "СА", "ТВ", "МГ"]

# ============================================================
# 1. ЗАПРОС ИСТОРИИ СООБЩЕНИЙ
# >>> ЕСЛИ В ВАШЕМ kontrol_LNK_bot.py ЗАПРОС ДРУГОЙ —
#     скопируйте его сюда целиком (requests.get(...)) и поправьте. <<<
# ============================================================
def list_chats():
    r = requests.get(f"{BASE}/chats", headers={"Authorization": TOKEN}, timeout=60)
    r.raise_for_status()
    data = r.json()
    chats = data.get("chats", data if isinstance(data, list) else [])
    print("Всего чатов у бота:", len(chats))
    for c in chats:
        chat_id = c.get("chat_id") or c.get("chat", {}).get("chat_id")
        title = c.get("title") or c.get("chat", {}).get("title")
        print(f"- chat_id: {chat_id} | название: {title}")
# ============================================================
# 2. РАЗБОР ТЕКСТА ОТЧЁТА (та же логика, что в боте)
# ============================================================
NAME = r"[А-ЯЁ][\wа-яё\-]+"
LINE = re.compile(
    rf"^({NAME}(?:\s*,\s*{NAME})*)\s*/\s*(.+?)\s*-\s*(\d+)\s*(?:ст|стыков?)?\s*$",
    re.IGNORECASE,
)
CONCL = re.compile(r"заключений\s+выдано\s*[:\-]?\s*(\d+)", re.IGNORECASE)

def parse_text(text):
    rows = []
    if not text:
        return rows, 0
    concl = 0
    m = CONCL.search(text)
    if m:
        concl = int(m.group(1))
    for line in text.splitlines():
        line = line.strip().replace("ё", "ё")
        mm = LINE.match(line)
        if not mm:
            continue
        names = [n.strip() for n in mm.group(1).split(",")]
        meths = []
        for raw in mm.group(2).split(","):
            raw = raw.strip().upper()
            if raw.startswith("УЗК СТЫК"):
                raw = "УЗК стыков"
            meths.append(ALIAS.get(raw, raw))
        n = int(mm.group(3))
        for name in names:
            for meth in meths:
                rows.append({"фамилия": name, "метод": meth, "количество": n,
                             "заключений": 0})
    if rows and concl:
        # заключения считаем один раз на сообщение: добавляем отдельной записью
        rows.append({"фамилия": "", "метод": "Заключений", "количество": 0,
                     "заключений": concl})
    return rows, concl

# ============================================================
# 3. ГЛАВНАЯ ЧАСТЬ: копилка данных без задвоений
# ============================================================
def main():
    days_back = int(os.environ.get("DAYS_BACK", "30"))
    date_to = datetime.now(MSK)
    date_from = date_to - timedelta(days=days_back)

    msgs = fetch_messages(date_from, date_to)
    print(f"Получено сообщений из истории: {len(msgs)}")
    print(f"Диапазон: {date_from:%d.%m.%Y} — {date_to:%d.%m.%Y}")

    seen_path = "processed.json"
    seen = set()
    if os.path.exists(seen_path):
        with open(seen_path, "r", encoding="utf-8") as f:
            seen = set(json.load(f))

    new_rows = []
    for msg in msgs:
        mid = str(msg.get("body", {}).get("mid", msg.get("message_id", id(msg))))
        if mid in seen:
            continue
        text = msg.get("body", {}).get("text", "")
        rows, concl = parse_text(text)
        if rows:
            ts = datetime.fromtimestamp(msg.get("timestamp", int(date_to.timestamp())) / 1000,
                                        MSK) if msg.get("timestamp", 0) > 10**11 else \
                 datetime.fromtimestamp(msg.get("timestamp", int(date_to.timestamp())), MSK)
            for r in rows:
                r["дата"] = ts.date()
            new_rows.extend(rows)
        seen.add(mid)

    print(f"Новых разобранных записей: {len(new_rows)}")

    if new_rows:
        try:
            df = pd.read_excel("data.xlsx")
        except Exception:
            df = pd.DataFrame(columns=["дата", "фамилия", "метод", "количество", "заключений"])
        df = pd.concat([df, pd.DataFrame(new_rows)], ignore_index=True)
        df.to_excel("data.xlsx", index=False)

    with open(seen_path, "w", encoding="utf-8") as f:
        json.dump(sorted(seen)[-20000:], f, ensure_ascii=False)
    print("data.xlsx обновлён." if new_rows else "Новых данных нет.")

if __name__ == "__main__":
    main()
    list_chats()
