# -*- coding: utf-8 -*-
# Мини-приложение "Контроль НК" (Streamlit)
import streamlit as st
import pandas as pd
import datetime as dt
import io

st.set_page_config(page_title="Контроль НК", page_icon="📋", layout="wide")

METHODS = ["ВИК", "МПД", "РК", "УЗК", "УЗК стыков", "УЗТ", "ПВК", "МПК", "СА", "ТВ", "МГ"]

# ---------- ВХОД ----------
if "user" not in st.session_state:
    st.session_state.user = None

if st.session_state.user is None:
    st.title("Контроль НК — вход")
    st.caption("Введите табельный номер и личный код")
    tab_num = st.text_input("Табельный номер")
    code = st.text_input("Код доступа", type="password")
    if st.button("Войти"):
        users = st.secrets["users"]
        if tab_num in users and users[tab_num]["kod"] == code:
            st.session_state.user = {"tab": tab_num, "level": users[tab_num]["level"]}
            st.rerun()
        else:
            st.error("Неверный табельный номер или код")
    st.stop()

user = st.session_state.user
st.sidebar.caption(f"Вы вошли как: {user['tab']} ({user['level']})")

# ---------- ДАННЫЕ ----------
@st.cache_data(ttl=300)
def load_data():
    try:
        df = pd.read_excel("data.xlsx")
        df["дата"] = pd.to_datetime(df["дата"], errors="coerce")
        return df
    except Exception:
        return pd.DataFrame(columns=["дата", "фамилия", "метод", "количество", "заключений"])

df_all = load_data()

# ---------- ФИЛЬТР ПЕРИОДА ----------
st.sidebar.subheader("Период")
period = st.sidebar.selectbox("Показать за", ["Месяц", "Полугодие", "Год", "Всё время"])
now = dt.datetime.now()
days = {"Месяц": 30, "Полугодие": 182, "Год": 365}.get(period, 20000)
if df_all.empty:
    df = df_all
else:
    df = df_all[df_all["дата"] >= pd.Timestamp(now - dt.timedelta(days=days))]

st.title("Сводка по видам контроля")
st.caption(f"Период: {period}")

if df.empty:
    st.info("Данных за период нет. Дождитесь прогона сборщика (20:00 МСК) "
            "или запустите его вручную: вкладка Actions -> Run workflow.")
    st.stop()

# ---------- КАРТОЧКИ ----------
totals = df.groupby("метод")["количество"].sum()
concl = df["заключений"].fillna(0).sum()
cards = ["ВИК", "УЗК", "РК", "ПВК", "УЗТ", "Заключений"]
row = st.columns(len(cards))
for i, name in enumerate(cards):
    val = int(totals.get(name, 0)) if name != "Заключений" else int(concl)
    row[i].metric(name, val)

# ---------- ГРАФИК ПО МЕСЯЦАМ ----------
st.subheader("Выработка по месяцам")
g = df.copy()
g["месяц"] = g["дата"].dt.strftime("%m.%Y")
pivot_m = g.pivot_table(index="месяц", columns="метод", values="количество",
                        aggfunc="sum", fill_value=0)
pivot_m = pivot_m.reindex(columns=[m for m in METHODS if m in pivot_m.columns])
st.bar_chart(pivot_m)

# ---------- СВОДКА ФАМИЛИЯ x КОНТРОЛЬ ----------
st.subheader("Сводка по фамилиям и видам контроля")
pivot = df.pivot_table(index="фамилия", columns="метод", values="количество",
                       aggfunc="sum", fill_value=0)
if "Заключений" not in pivot.columns:
    pivot["Заключений"] = 0
concl_by_fam = df.groupby("фамилия")["заключений"].sum(min_count=1).fillna(0)
pivot["Заключений"] = concl_by_fam
pivot = pivot.reindex(columns=[m for m in METHODS if m in pivot.columns] + ["Заключений"])
pivot["ИТОГО"] = pivot.sum(axis=1)
pivot = pivot.sort_index()

# ---------- УРОВНИ ДОСТУПА ----------
if user["level"] == "начальник":
    st.dataframe(pivot, use_container_width=True)
    st.markdown("---")
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        pivot.reset_index().to_excel(w, index=False, sheet_name="Сводка")
    st.download_button("Скачать таблицу (Excel)", data=buf.getvalue(),
                       file_name="kontrol_svodka.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
else:
    my_fam = st.secrets["users"].get(user["tab"], {}).get("familiya", "")
    if my_fam:
        st.dataframe(pivot[pivot.index == my_fam], use_container_width=True)
    else:
        st.info("Для этого входа не указана фамилия — показываю только общие цифры.")
    st.dataframe(pivot[["ИТОГО"]].rename(columns={"ИТОГО": "Общий итог"}), use_container_width=True)
