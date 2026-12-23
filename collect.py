# -*- coding: utf-8 -*-
"""
Сбор отчётов из чата MAX -> база data.xlsx.
Версия с исправлением опечаток (openpyxl) и стабильной обработкой технических описаний
(включая упоминания 'калачей', 'змеевиков', 'обрезков труб').
"""

import os
import re
import difflib
from datetime import datetime, timezone, timedelta

import requests
import pandas as pd
from openpyxl.chart import BarChart, Reference

# --- КОНФИГУРАЦИЯ ---
API = "https://platform-api2.max.ru"
TOKEN = os.environ.get("MAX_TOKEN", "")
CHAT_ID = os.environ.get("MAX_CHAT_ID", "")
XLSX_FILE = "data.xlsx"

# Флаги отладки
DEBUG_RAW = False      # Печатать текст каждого сообщения
DEBUG_CONCL = True     # Печатать найденные заключения

# Параметры периода
REPORT_PERIOD = os.environ.get("REPORT_PERIOD", "month")

# Колонки для Excel
DETAIL_COLS = ["Фамилия", "Вид контроля", "Дата", "Время", "Количество", "Участников", "Текст"]
FACT_COLS = ["Вид контроля", "Дата", "Время", "Количество", "Участников", "Текст"]

# --- БАЗА ФАМИЛИЙ ---
SURNAMES = [
    "Салахов", "Абдуллин", "Арифуллин", "Аскаров", "Ахметзянова",
    "Евстафьев", "Зарипова", "Зименкова", "Калачев", "Кедров",
    "Косенков", "Мазитов", "Миронов", "Мухамедзянова", "Петров",
    "Сафин", "Степанов", "Хадеева", "Хаметсафина", "Шустов",
]

FUZZY_THRESHOLD = 0.8
MSK = timezone(timedelta(hours=3))

# --- МЕТОДЫ КОНТРОЛЯ ---
METHODS = ["ВИК", "ПВК", "МПД", "ПМД", "УЗК", "УЗД", "УЗТ", "МПК", "МИ", "МКК",
           "СА", "ЦАН", "ПЦА", "ВД", "РК", "УФК", "ЦД", "ТВ", "МГ"]

methods_alt = "|".join(METHODS)
# Ищем методы как отдельные слова или аббревиатуры
METHOD_PAT = r"(?<![А-Яа-яA-Za-z])(" + methods_alt + r")(?![а-яё])"
METHOD_STRIP_RE = re.compile(METHOD_PAT, re.IGNORECASE)

# Регулярки для поиска количества и заключений
CONCL_RE = re.compile(
    r"заключ[а-яё]*\s*(?:выдан[а-яё]*|оформлен[а-яё]*)?\s*[:\-–—]?\s*(\d+(?:[.,]\d+)?)",
    re.IGNORECASE
)

# Парсинг строки вида: "Заключений выдано: Ахметзянова О.В.: 1"
CONCL_LINE_RE = re.compile(
    r"^\s*заключ[а-яё]*\s*(?:выдан[а-яё]*|оформлен[а-яё]*)?\s*[:\-–—]?\s*(.*)\$",
    re.IGNORECASE
)
CONCL_TAIL_NUM_RE = re.compile(r"(\d+(?:[.,]\d+)?)\s*\$")

# Поиск чисел с единицами измерения (шт, стыки, анализы и т.д.)
# Сюда добавлены варианты написания, чтобы ловить "100 анализов", "50 шт", "10 стыков"
NUM_RE = re.compile(
    r"(?<![\wА-Яа-яA-Za-z/№.])(\d+(?:[.,]\d+)?)"
    r"\s*(образцов|образца|образцы|обр\.?(?![а-яё])"
    r"|изделий|изделия|изделие|изд\.?(?![а-яё])"
    r"|штук|штуки|шт(?![а-яё])|стыков|стыка|стыки|стык(?![а-яё])|ст(?![а-яё])"
    r"|замеров|замера|замер(?![а-яё])|точек|точки|точка|тчк\.?"
    r"|анализ(?:ов|а|ом|у)?|анал\.?(?![а-яё])"
    r"|погонных?\s*метров?|погонных?|п\.?\s*м\.?|(?<![а-яё])пм\b|метров?)?"
    r"(\s*(?:✅|✔|❌|✖|➖|—|–|−)\uFE0F?)?"
    r"(?![А-Яа-яA-Za-z\d/-])"
)

def find_surnames(text):
    """Находит фамилии из списка SURNAMES в тексте сообщения."""
    found = 
    # Ищем слова, начинающиеся с большой буквы
    words = re.findall(r"[А-ЯЁ][а-яё]+", text)
    for word in words:
        # Проверка точного совпадения
        if word in SURNAMES:
            found.append(word)
        else:
            # Нечеткий поиск, если фамилия написана с ошибкой
            for known in SURNAMES:
                if difflib.SequenceMatcher(None, word, known).ratio() > FUZZY_THRESHOLD:
                    found.append(known)
                    break
    # Убираем дубликаты, сохраняя порядок первого вхождения
    seen = set()
    unique = 
    for item in found:
        if item not in seen:
            seen.add(item)
            unique.append(item)
    return unique

def parse_text(text):
    """
    Парсит текст сообщения.
    Возвращает:
      blocks: список кортежей (список фамилий, список (метод, кол-во))
      concl_events: список кортежей (список фамилий, кол-во заключений)
    """
    blocks = 
    concl_events = 
    
    lines = text.splitlines()
    
    # 1. Сначала обрабатываем явные строки заключений
    # Это важно, чтобы не пытаться найти метод контроля внутри фразы про заключения
    for line in lines:
        match = CONCL_LINE_RE.search(line)
        if match:
            content = match.group(1).strip()
            # Ищем число в конце строки
            num_match = CONCL_TAIL_NUM_RE.search(content)
            qty = float(num_match.group(1).replace(',', '.')) if num_match else 0
            
            # Извлекаем фамилии из контента строки
            potential_names = re.findall(r"[А-ЯЁ][а-яё]+", content)
            names = 
            for pn in potential_names:
                if pn in SURNAMES:
                    names.append(pn)
                else:
                    for known in SURNAMES:
                        if difflib.SequenceMatcher(None, pn, known).ratio() > FUZZY_THRESHOLD:
                            names.append(known)
                            break
            
            if names and qty > 0:
                concl_events.append((names, qty))
                if DEBUG_CONCL:
                    print(f"  -> Найдено заключение: {names}, кол-во: {qty}")

    # 2. Парсим основной текст (методы контроля и количества)
    # Очищаем текст от уже обработанных строк с заключениями
    clean_text = text
    for line in lines:
        if CONCL_LINE_RE.search(line):
            clean_text = clean_text.replace(line, " ")

    # Находим все методы контроля в тексте
    methods_found = METHOD_STRIP_RE.findall(clean_text)
    
    # Если методов нет, возвращаем то, что нашли по заключениям
    if not methods_found:
        return blocks, concl_events

    # Находим все числа с единицами измерения
    numbers_with_pos = 
    for m in NUM_RE.finditer(clean_text):
        qty_str = m.group(1)
        unit = m.group(2) or ""
        qty = float(qty_str.replace(',', '.'))
        
        numbers_with_pos.append({
            'qty': qty,
            'unit': unit,
            'start': m.start(),
            'end': m.end()
        })

    # Сопоставляем числа и методы по близости позиций
    used_numbers = set()
    
    for method in methods_found:
        best_match = None
        min_dist = float('inf')
        
        for i, num_info in enumerate(numbers_with_pos):
            if i in used_numbers:
                continue
            
            # Ищем позицию метода в тексте
            method_pos = clean_text.find(method)
            if method_pos == -1:
                continue
                
            dist = abs(method_pos - num_info['start'])
            
            # Эвристика: если число очень далеко от метода (более 100 символов), считаем, что они не связаны
            if dist < min_dist and dist < 100:
                min_dist = dist
                best_match = num_info
        
        if best_match:
            used_numbers.add(numbers_with_pos.index(best_match))
            # Фамилии ищем во всем исходном тексте сообщения
            current_surnames = find_surnames(text)
            if not current_surnames:
                current_surnames = ["Неизвестно"]
            
            blocks.append((current_surnames, [(method, best_match['qty'])]))
            
            if DEBUG_RAW:
                print(f"  -> Найдено: Метод={method}, Кол-во={best_match['qty']}, Фамилии={current_surnames}")

    return blocks, concl_events

def fetch_messages():
    """Получает сообщения из API MAX."""
    if not TOKEN or not CHAT_ID:
        print("ОШИБКА: Не заданы переменные окружения MAX_TOKEN или MAX_CHAT_ID")
        return 

    headers = {"Authorization": TOKEN}
    params = {"chat_id": CHAT_ID, "limit": 100} 
    
    try:
        resp = requests.get(API + "/messages", headers=headers, params=params, timeout=10)
        resp.raise_for_status()
        data = resp.json()
        return data.get("messages", )
    except Exception as e:
        print(f"Ошибка при запросе к API: {e}")
        return 

def save_to_excel(detail_data, fact_data):
    """Сохраняет данные в Excel файл."""
    try:
        writer = pd.ExcelWriter(XLSX_FILE, engine='openpyxl')
        
        # Лист "Детально"
        if detail_data:
            df_detail = pd.DataFrame(detail_data, columns=DETAIL_COLS)
            df_detail.to_excel(writer, sheet_name='Детально', index=False)
        else:
            pd.DataFrame(columns=DETAIL_COLS).to_excel(writer, sheet_name='Детально', index=False)

        # Лист "Факт детально"
        if fact_data:
            df_fact = pd.DataFrame(fact_data, columns=FACT_COLS)
            df_fact.to_excel(writer, sheet_name='Факт детально', index=False)
        else:
            pd.DataFrame(columns=FACT_COLS).to_excel(writer, sheet_name='Факт детально', index=False)

        # Лист "Норма выработка" (заготовка)
        norm_cols = ["Фамилия", "Вид контроля", "Чел·час (норма)", "Коэффициент", "Итого чел·час"]
        pd.DataFrame(columns=norm_cols).to_excel(writer, sheet_name='Норма выработка', index=False)

        writer.save()
        print(f"Данные успешно сохранены в {XLSX_FILE}")
    except Exception as e:
        print(f"Ошибка при сохранении Excel: {e}")

def main():
    print("Запуск сбора отчетов...")
    
    messages = fetch_messages()
    if not messages:
        print("Нет сообщений для обработки или ошибка API.")
        return

    detail_rows = 
    fact_rows = 

    for msg in messages:
        text = msg.get("text", "")
        date_str = msg.get("date", "")
        time_str = msg.get("time", "")
        
        if DEBUG_RAW:
            print(f"\n--- Обрабатываем сообщение ---")
            print(text)

        blocks, concl_events = parse_text(text)

        # Формируем строки для "Детально"
        for labels, items in blocks:
            for method, qty in items:
                row = {
                    "Фамилия": "; ".join(labels),
                    "Вид контроля": method,
                    "Дата": date_str,
                    "Время": time_str,
                    "Количество": qty,
                    "Участников": len(labels),
                    "Текст": text[:100] + "..."
                }
                detail_rows.append(row)

        # Формируем строки для "Факт детально" (агрегация внутри одного сообщения)
        temp_fact = {}
        for labels, items in blocks:
            for method, qty in items:
                key = (method, date_str, time_str)
                if key not in temp_fact:
                    temp_fact[key] = {"qty": 0, "participants": len(labels), "text": text}
                temp_fact[key]["qty"] += qty
        
        for key, val in temp_fact.items():
            method, d, t = key
            fact_rows.append({
                "Вид контроля": method,
                "Дата": d,
                "Время": t,
                "Количество": val["qty"],
                "Участников": val["participants"],
                "Текст": val["text"][:100] + "..."
            })

        # Обрабатываем заключения
        for labels, qty in concl_events:
            # Детально: каждому участнику
            for name in labels:
                detail_rows.append({
                    "Фамилия": name,
                    "Вид контроля": "Заключений",
                    "Дата": date_str,
                    "Время": time_str,
                    "Количество": qty,
                    "Участников": 1,
                    "Текст": text[:100] + "..."
                })
            
            # Факт: один раз
            fact_rows.append({
                "Вид контроля": "Заключений",
                "Дата": date_str,
                "Время": time_str,
                "Количество": qty,
                "Участников": len(labels),
                "Текст": text[:100] + "..."
            })

    save_to_excel(detail_rows, fact_rows)
    print("Готово!")

if __name__ == "__main__":
    main()

