(function () {
"use strict";

// ===== Адреса данных: пробуются по очереди, пока один не ответит =====
const DATA_URLS = [
  "https://rustem-sys.github.io/kontrol-lnk/data.xlsx",
  "https://rustem-sys.github.io/data.xlsx",
  "https://raw.githubusercontent.com/rustem-sys/kontrol-lnk/main/data.xlsx"
];
// codes.json лежит в корне репозитория — ищем его там
const CODES_URLS = [
  "https://raw.githubusercontent.com/rustem-sys/kontrol-lnk/main/codes.json",
  "https://rustem-sys.github.io/kontrol-lnk/codes.json"
];
let DATA_DOWNLOAD_URL = DATA_URLS[0];

// ===== Роли: полные данные видят только эти фамилии (как в codes.json) =====
const MANAGERS = ["Салахов", "Мазитов", "Калачев", "Евстафьев"];

// ===== Справочник приветствий: имя и отчество вместо фамилии =====
const FULL_NAMES = {
  "Евстафьев":     "Сергей Александрович",
  "Сафин":         "Марат Фаритович",
  "Хаметсафина":   "Айгуль Газинуровна",
  "Мухамедзянова": "Лейсан Камилевна",
  "Хадеева":       "Гульнара Хазимулловна",
  "Ахметзянова":   "Ольга Валентиновна",
  "Зарипова":      "Фирдиса Магсумовна",
  "Петров":        "Василий Николаевич",
  "Миронов":       "Артем Александрович",
  "Зименкова":     "Евгения Анатольевна",
  "Абдуллин":      "Ильмир Рустемович",
  "Степанов":      "Николай Викторович",
  "Арифуллин":     "Илдар Минсагитович",
  "Шустов":        "Андрей Вадимович",
  "Мазитов":       "Руслан Маратович",
  "Аскаров":       "Альберт Ильдарович",
  "Калачев":       "Дмитрий Александрович",
  "Салахов":       "Рустем Рамилевич",
  "Косенков":      "Александр Анатольевич",
  "Кедров":        "Илья Сергеевич"
};
let LOGIN_DISPLAY = "";

// Приветствие: из справочника по фамилии, иначе — всё после первого слова
function displayFor(surname, fio) {
  const key = Object.keys(FULL_NAMES).find(k => norm(k) === norm(surname));
  if (key) return FULL_NAMES[key];
  const rest = String(fio || surname).trim().split(/\s+/).slice(1).join(" ");
  return rest || surname;
}

const METHOD_ORDER = ["ВИК", "МПД", "РК", "УЗК", "УЗК стыков", "УЗТ",
                      "ПВК", "МПК", "СА", "ТВ", "МГ", "МИ", "МКК", "Заключений"];

// Нормы времени и коэффициенты (те же, что в collect.py)
const NORMS = {
  "ВИК":         [0.10,  2.329],
  "ПВК":         [0.367, 2.329],
  "УЗК":         [0.65,  2.399],
  "УЗК стыков":  [0.65,  2.399],
  "УЗТ":         [0.020, 2.399],
  "СА":          [0.11,  1.076],
  "МИ":          [1.02,  1.507],
  "ТВ":          [0.06,  1.076],
  "МГ":          [1.50,  1.076],
  "РК":          [1.00,  2.399],
  "МПК":         [0.33,  2.189],
  "МПД":         [0.33,  2.189],
  "МКК":         [4.00,  1.076],
  "Заключений":  [0.33,  1.100]
};

// Порог выработки: ниже — оранжевый, 85% и выше — зелёный
const PCT_TARGET = 85;

// Палитра СИБУР для графиков
const C_TEAL = "#008C95", C_MINT = "#77E2C3", C_ORANGE = "#E64B38", C_DARK = "#00313C", C_GREEN = "#0E7A62";

let LOGIN_NAME = "";
let IS_MANAGER = false;

let factChart = null, surnameChart = null, workoutSurnChart = null,
    workoutMethChart = null, topChart = null, myChart = null;
let lastPivot = null;  // сводка «фамилия × метод» текущего периода

// ===== Сессия: запоминаем вход до кнопки «Выйти» =====
const SESSION_KEY = "lnk_session_v1";
function loadSession() {
  try {
    const s = JSON.parse(localStorage.getItem(SESSION_KEY));
    if (s && s.name) {
      LOGIN_NAME = s.name; IS_MANAGER = !!s.manager;
      LOGIN_DISPLAY = displayFor(LOGIN_NAME, LOGIN_NAME);
      return true;
    }
  } catch (e) {}
  return false;
}
function saveSession() {
  try { localStorage.setItem(SESSION_KEY, JSON.stringify({ name: LOGIN_NAME, manager: IS_MANAGER })); } catch (e) {}
}
function clearSession() {
  try { localStorage.removeItem(SESSION_KEY); } catch (e) {}
}
function norm(s) { return String(s || "").trim().toLowerCase(); }

// ===== Вход =====
async function loadCodes() {
  let lastErr = null;
  for (const url of CODES_URLS) {
    try {
      const bust = (url.indexOf("?") === -1 ? "?" : "&") + "t=" + Date.now();
      const r = await fetch(url + bust);
      if (r.ok) return await r.json();
    } catch (e) { lastErr = e; }
  }
  throw lastErr || new Error("Не удалось загрузить список кодов");
}

async function tryLogin() {
  const tab = document.getElementById("tab-number").value.trim();
  const code = document.getElementById("code").value.trim();
  const msg = document.getElementById("login-msg");
  msg.textContent = "";
  if (!tab || !code) { msg.textContent = "Введите табельный номер и код"; return; }
  try {
    const codes = await loadCodes();
    const person = codes[tab];
    if (!person || String(person.code).trim() !== code) {
      msg.textContent = "Неверный табельный номер или код";
      return;
    }
    // рабочая фамилия — первое слово ФИО из codes.json
    LOGIN_NAME = String(person.fio || tab).trim().split(/\s+/)[0] || tab;
    IS_MANAGER = MANAGERS.some(m => norm(m) === norm(LOGIN_NAME));
    LOGIN_DISPLAY = displayFor(LOGIN_NAME, person.fio);
    saveSession();
    showReport();
  } catch (e) {
    msg.textContent = "Ошибка: " + e.message;
  }
}

function logout() {
  clearSession();
  LOGIN_NAME = ""; IS_MANAGER = false; LOGIN_DISPLAY = "";
  document.getElementById("report-screen").style.display = "none";
  document.getElementById("login-screen").style.display = "flex";
  document.getElementById("code").value = "";
}

function showReport() {
  document.getElementById("login-screen").style.display = "none";
  document.getElementById("report-screen").style.display = "block";
  document.getElementById("hello-name").textContent = LOGIN_DISPLAY;
  document.getElementById("role-label").textContent = IS_MANAGER ? "полный доступ" : "ваши данные";
  // руководству — весь дашборд, остальным — только свой раздел
  document.getElementById("admin-only").style.display = IS_MANAGER ? "" : "none";
  document.getElementById("my-only").style.display = IS_MANAGER ? "none" : "";
  document.getElementById("btn-download").style.display = IS_MANAGER ? "" : "none";
  initDefaultRange();
  loadReport();
}

// ===== Часы: хранение на устройстве (localStorage) =====
const TIME_KEY = "lnk_time_entries_v1";
let timeEntries = [];

function loadTime() {
  try { timeEntries = JSON.parse(localStorage.getItem(TIME_KEY)) || []; } catch (e) { timeEntries = []; }
  if (!Array.isArray(timeEntries)) timeEntries = [];
}
function saveTime() {
  try { localStorage.setItem(TIME_KEY, JSON.stringify(timeEntries)); } catch (e) {}
}
function hoursInPeriod(name, from, to) {
  return timeEntries
    .filter(e => e.name === name)
    .filter(e => (!from || e.date >= from) && (!to || e.date <= to))
    .reduce((s, e) => s + (Number(e.hours) || 0), 0);
}
function setHoursForPeriod(name, from, to, value) {
  const inPeriod = e => e.name === name &&
    (!from || e.date >= from) && (!to || e.date <= to);
  timeEntries = timeEntries.filter(e => !inPeriod(e));
  const v = Number(String(value).replace(",", "."));
  if (!isNaN(v) && v > 0) {
    timeEntries.push({ name: name, date: to || iso(new Date()), hours: v });
  }
  saveTime();
}
function anyFactInPeriod(from, to) {
  return timeEntries.some(e => (!from || e.date >= from) && (!to || e.date <= to));
}

// ===== Данные =====
async function fetchWorkbook(url) {
  const bust = (url.indexOf("?") === -1 ? "?" : "&") + "t=" + Date.now();
  const resp = await fetch(url + bust);
  if (!resp.ok) throw new Error("Не удалось загрузить данные (HTTP " + resp.status + ")");
  const buf = await resp.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const out = {};
  for (const name of wb.SheetNames) {
    out[name] = XLSX.utils.sheet_to_json(wb.Sheets[name], { defval: "" });
  }
  return out;
}
async function loadWorkbookAny() {
  let lastErr = null;
  for (const url of DATA_URLS) {
    try { const wb = await fetchWorkbook(url); DATA_DOWNLOAD_URL = url; return wb; }
    catch (e) { lastErr = e; }
  }
  throw lastErr || new Error("Файл данных недоступен");
}

// "17.12.2026" -> Date
function parseRuDate(s) {
  if (s instanceof Date) return s;
  const p = String(s).split(".");
  if (p.length !== 3) return null;
  return new Date(+p[2], +p[1] - 1, +p[0]);
}
function filterByPeriod(rows, from, to) {
  const f = from ? new Date(from + "T00:00:00") : null;
  const t = to ? new Date(to + "T23:59:59") : null;
  return rows.filter(r => {
    const d = parseRuDate(r["Дата"]);
    if (!d) return false;
    if (f && d < f) return false;
    if (t && d > t) return false;
    return true;
  });
}
function factByMethod(factRows) {
  const m = {};
  factRows.forEach(r => {
    const k = r["Вид контроля"];
    m[k] = (m[k] || 0) + (Number(r["Количество"]) || 0);
  });
  return Object.entries(m).sort((a, b) => b[1] - a[1]);
}
function pivotBySurname(detailRows, methodOrder) {
  const piv = {};
  const methods = {};
  detailRows.forEach(r => {
    const s = r["Фамилия"] || "Без фамилии";
    const k = r["Вид контроля"];
    piv[s] = piv[s] || {};
    piv[s][k] = (piv[s][k] || 0) + (Number(r["Количество"]) || 0);
    methods[k] = true;
  });
  const cols = [];
  methodOrder.forEach(m => { if (methods[m]) { cols.push(m); delete methods[m]; } });
  Object.keys(methods).sort().forEach(m => cols.push(m));
  const out = Object.entries(piv).map(([surname, vals]) => {
    const row = { Фамилия: surname };
    let total = 0;
    cols.forEach(c => { row[c] = vals[c] || 0; total += vals[c] || 0; });
    row["ИТОГО"] = total;
    return row;
  });
  out.sort((a, b) => b["ИТОГО"] - a["ИТОГО"]);
  return { rows: out, cols: cols.concat(["ИТОГО"]) };
}
function fmt(n) {
  if (Number.isInteger(n)) return String(n);
  return String(Math.round(n * 100) / 100).replace(".", ",");
}
function pctClass(p) {
  if (p >= PCT_TARGET) return "pct-good";   // выработка в норме — зелёный
  return "pct-bad";                          // ниже нормы — оранжевый
}

// ===== Загрузка и отрисовка =====
async function loadReport() {
  const status = document.getElementById("load-status");
  const factBox = document.getElementById("fact-box");
  const surnBox = document.getElementById("surnames-box");
  const sumBox = document.getElementById("summary-box");
  const myBox = document.getElementById("my-box");
  status.textContent = "Загружаю данные…";
  if (IS_MANAGER) { factBox.innerHTML = '<div class="loading">Загружаю данные…</div>'; }
  if (IS_MANAGER) { sumBox.innerHTML = '<div class="loading">Загружаю данные…</div>'; }
  myBox.innerHTML = '<div class="loading">Загружаю данные…</div>';

  const from = document.getElementById("date-from").value;
  const to = document.getElementById("date-to").value;

  try {
    const wb = await loadWorkbookAny();
    const factRows = filterByPeriod(wb["Факт детально"] || [], from, to);
    let detailRows = filterByPeriod(wb["Детально"] || [], from, to);

    status.textContent = "Обновлено: " + new Date().toLocaleTimeString("ru-RU", { hour: "2-digit", minute: "2-digit" });

    if (IS_MANAGER) {
      // --- Полный дашборд ---
      const fact = factByMethod(factRows);
      if (fact.length === 0) {
        factBox.innerHTML = '<div class="empty">За выбранный период данных нет. Нажмите «Обновить» позже — возможно, воркфлоу ещё не отработал.</div>';
      } else {
        factBox.innerHTML = tableHTML(["Вид контроля", "Проведено"],
          fact.map(([m, v]) => [m, fmt(v)]), ["method", "num"]);
      }
      drawFactChart(fact);

      const pivot = pivotBySurname(detailRows, METHOD_ORDER);
      lastPivot = pivot;
      if (pivot.rows.length === 0) {
        surnBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
        document.getElementById("workout-table-box").innerHTML = "";
        document.getElementById("workout-total").textContent = "";
        sumBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
        document.getElementById("lab-total").textContent = "";
        destroyTop();
      } else {
        const header = ["Фамилия"].concat(pivot.cols);
        const body = pivot.rows.map(r => header.map(h => {
          const v = r[h];
          return (typeof v === "number" && h !== "Фамилия") ? fmt(v) : v;
        }));
        surnBox.innerHTML = '<div class="tblwrap">' + tableHTML(header, body, ["left"].concat(pivot.cols.map(() => "num"))) + "</div>";
        drawSurnameChart(pivot);
        drawWorkout(pivot);
        rebuildSummary();
      }
    } else {
      // --- Только свои данные: фильтруем сразу при загрузке ---
      const myRows = detailRows.filter(r => norm(r["Фамилия"]) === norm(LOGIN_NAME));
      const myPivot = pivotBySurname(myRows, METHOD_ORDER);
      const mine = myPivot.rows.find(r => norm(r["Фамилия"]) === norm(LOGIN_NAME)) || null;
      renderMySection(mine, from, to);
    }
  } catch (e) {
    status.textContent = "Ошибка загрузки";
    const text = '<div class="error">Ошибка загрузки: ' + e.message +
      '<br>Если вы только что заливали файлы — подождите пару минут, GitHub обновляет кеш.</div>';
    if (IS_MANAGER) { factBox.innerHTML = text; surnBox.innerHTML = ""; sumBox.innerHTML = ""; }
    else { myBox.innerHTML = text; }
  }
}

function destroyTop() {
  if (topChart) { topChart.destroy(); topChart = null; }
  document.getElementById("wrap-top").style.display = "none";
}

// ===== Мой раздел: таблица методов + факт + процент + график =====
function renderMySection(me, from, to) {
  const box = document.getElementById("my-box");
  const wrap = document.getElementById("wrap-my");
  if (myChart) { myChart.destroy(); myChart = null; }

  if (!me) {
    box.innerHTML = '<div class="empty">Ваших записей за выбранный период нет.</div>';
    wrap.style.display = "none";
    return;
  }

  const methods = [];
  METHOD_ORDER.forEach(m => { if (me[m] > 0) methods.push(m); });
  Object.keys(me).forEach(k => {
    if (k !== "Фамилия" && k !== "ИТОГО" && methods.indexOf(k) === -1 &&
        typeof me[k] === "number" && me[k] > 0) methods.push(k);
  });

  let html = '<div class="tblwrap"><table class="report"><thead><tr>' +
    '<th class="left">Метод контроля</th><th>Количество</th><th>Чел·час</th></tr></thead><tbody>';
  let totalHH = 0;
  methods.forEach(m => {
    const spec = NORMS[m];
    const hh = spec ? me[m] * spec[0] * spec[1] : 0;
    totalHH += hh;
    html += '<tr><td class="left method">' + m + '</td><td class="num">' + fmt(me[m]) +
      '</td><td class="num">' + (hh > 0 ? fmt(hh) : "—") + "</td></tr>";
  });
  html += '<tr class="total"><td class="left">ИТОГО</td><td class="num">' + fmt(me["ИТОГО"]) +
    '</td><td class="num">' + fmt(totalHH) + "</td></tr></tbody></table></div>";

  const fact = hoursInPeriod(LOGIN_NAME, from, to);
  const pct = fact > 0 ? (totalHH / fact * 100) : null;
  html += '<div class="my-fact-row" style="margin-top:14px;display:flex;gap:12px;align-items:center;flex-wrap:wrap">' +
    '<label>Факт, часы за период <input type="number" min="0" step="0.1" class="hrs" id="my-fact" ' +
    'value="' + (fact > 0 ? Math.round(fact * 100) / 100 : "") + '" placeholder="0"></label>' +
    '<span class="hint-inline">Выработка: <b class="' + (pct !== null ? pctClass(pct) : "") + '">' +
    (pct !== null ? fmt(pct) + "%" : "—") + "</b></span></div>";
  box.innerHTML = html;

  const inp = document.getElementById("my-fact");
  inp.addEventListener("change", () => {
    setHoursForPeriod(LOGIN_NAME, from, to, inp.value);
    renderMySection(me, from, to);
  });

  // график: чел·часы по методам
  if (methods.length) {
    wrap.style.display = "";
    const maxM = Math.max.apply(null, methods.map(m => {
      const spec = NORMS[m]; return spec ? me[m] * spec[0] * spec[1] : 0;
    }));
    myChart = new Chart(document.getElementById("chart-my"), {
      type: "bar",
      data: {
        labels: methods,
        datasets: [{
          data: methods.map(m => {
            const spec = NORMS[m]; return spec ? Math.round(me[m] * spec[0] * spec[1] * 100) / 100 : 0;
          }),
          backgroundColor: methods.map(m => {
            const spec = NORMS[m];
            return spec && Math.round(me[m] * spec[0] * spec[1] * 100) / 100 === maxM ? C_DARK : C_MINT;
          }),
          borderRadius: 4
        }]
      },
      options: {
        responsive: true, maintainAspectRatio: false,
        plugins: { legend: { display: false } },
        scales: {
          x: { grid: { display: false }, ticks: { color: C_DARK, maxRotation: 45, minRotation: 0 } },
          y: { grid: { color: "#E6EEEF" }, ticks: { color: C_DARK } }
        }
      },
      plugins: [barValuePlugin(false)]
    });
  } else {
    wrap.style.display = "none";
  }
}

// ===== Сводная таблица руководства =====
function summaryWorkout(pivotRows, methodCols) {
  return pivotRows.map(r => {
    const per = {};
    let total = 0;
    methodCols.forEach(m => {
      const spec = NORMS[m];
      const v = r[m];
      const w = (spec && typeof v === "number" && v > 0) ? v * spec[0] * spec[1] : 0;
      per[m] = Math.round(w * 100) / 100;
      total += w;
    });
    return { name: r["Фамилия"], per: per, total: Math.round(total * 100) / 100 };
  }).sort((a, b) => (a.name < b.name ? -1 : 1));
}

function renderSummary(summ, methodCols) {
  const box = document.getElementById("summary-box");
  const lab = document.getElementById("lab-total");
  const from = document.getElementById("date-from").value;
  const to = document.getElementById("date-to").value;

  if (!summ.length) {
    box.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    lab.textContent = "";
    return;
  }

  let html = '<div class="tblwrap"><table class="report"><thead><tr>' +
    '<th class="left">Фамилия</th>';
  methodCols.forEach(m => { html += '<th class="vert"><span>' + m + "</span></th>"; });
  html += "<th>ИТОГО, чел·час</th><th>Факт, часы</th><th>Выработка, %</th></tr></thead><tbody>";

  let tNorm = 0, tFact = 0;
  summ.forEach(r => {
    const fact = hoursInPeriod(r.name, from, to);
    const pct = fact > 0 ? (r.total / fact * 100) : null;
    tNorm += r.total;
    tFact += fact;
    html += '<tr><td class="left">' + r.name + "</td>";
    methodCols.forEach(m => { html += '<td class="num">' + (r.per[m] > 0 ? fmt(r.per[m]) : "—") + "</td>"; });
    html += '<td class="num"><b>' + fmt(r.total) + "</b></td>";
    html += '<td class="num"><input type="number" min="0" step="0.1" class="hrs fact-input" data-name="' + r.name +
      '" value="' + (fact > 0 ? Math.round(fact * 100) / 100 : "") + '" placeholder="0"></td>';
    html += '<td class="num ' + (pct !== null ? pctClass(pct) : "") + '">' +
      (pct !== null ? fmt(pct) + "%" : "—") + "</td></tr>";
  });

  const tPct = tFact > 0 ? (tNorm / tFact * 100) : null;
  html += '<tr class="total"><td class="left">ВСЕГО</td>';
  methodCols.forEach(m => {
    const s = summ.reduce((acc, r) => acc + (r.per[m] || 0), 0);
    html += '<td class="num">' + (s > 0 ? fmt(s) : "—") + "</td>";
  });
  html += '<td class="num">' + fmt(tNorm) + '</td><td class="num">' +
    (tFact > 0 ? fmt(tFact) : "—") + '</td><td class="num">' +
    (tPct !== null ? fmt(tPct) + "%" : "—") + "</td></tr>";
  html += "</tbody></table></div>";
  box.innerHTML = html;

  lab.innerHTML = "Итого по лаборатории: <b>" + fmt(tNorm) + " чел·час</b> · внесено часов: <b>" +
    (tFact > 0 ? fmt(tFact) : "—") + "</b> · выработка лаборатории: <b>" +
    (tPct !== null ? '<span class="' + pctClass(tPct) + '">' + fmt(tPct) + "%</span>" : "—") + "</b>";

  box.querySelectorAll(".fact-input").forEach(inp => {
    inp.addEventListener("change", () => {
      setHoursForPeriod(inp.dataset.name, from, to, inp.value);
      rebuildSummary();
    });
  });
}

function rebuildSummary() {
  if (!lastPivot || !IS_MANAGER) return;
  const from = document.getElementById("date-from").value;
  const to = document.getElementById("date-to").value;
  // методы без данных за период скрываем
  const methodCols = lastPivot.cols.filter(c =>
    c !== "ИТОГО" && lastPivot.rows.some(r => r[c] > 0));
  const summ = summaryWorkout(lastPivot.rows, methodCols);
  renderSummary(summ, methodCols);
  drawTopChart(summ, from, to);
}

// ===== Графики =====
function barValuePlugin(horizontal) {
  return {
    id: "barValues",
    afterDatasetsDraw(chart) {
      const meta = chart.getDatasetMeta(0);
      if (!meta || !chart.data.datasets.length) return;
      const data = chart.data.datasets[0].data;
      const ctx = chart.ctx;
      meta.data.forEach((bar, i) => {
        const v = data[i];
        if (v == null) return;
        ctx.save();
        ctx.fillStyle = C_DARK;
        ctx.font = "600 12px Arial, sans-serif";
        if (horizontal) {
          ctx.textAlign = "left"; ctx.textBaseline = "middle";
          ctx.fillText(fmt(v), bar.x + 6, bar.y);
        } else {
          ctx.textAlign = "center"; ctx.textBaseline = "bottom";
          ctx.fillText(fmt(v), bar.x, bar.y - 4);
        }
        ctx.restore();
      });
    }
  };
}

function drawFactChart(fact) {
  const ctx = document.getElementById("chart-fact");
  if (factChart) factChart.destroy();
  if (!fact.length) return;
  factChart = new Chart(ctx, {
    type: "bar",
    data: {
      labels: fact.map(x => x[0]),
      datasets: [{ data: fact.map(x => x[1]), backgroundColor: C_TEAL, borderRadius: 4 }]
    },
    options: {
      indexAxis: "y", responsive: true, maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: {
        x: { grid: { color: "#E6EEEF" }, ticks: { color: C_DARK } },
        y: { grid: { display: false }, ticks: { color: C_DARK, autoSkip: false } }
      }
    }
  });
}

function drawSurnameChart(pivot) {
  const ctx = document.getElementById("chart-surnames");
  const wrap = document.getElementById("wrap-surnames");
  if (surnameChart) surnameChart.destroy();
  if (!pivot.rows.length) { wrap.style.display = "none"; return; }
  wrap.style.display = "";
  wrap.style.height = Math.max(260, pivot.rows.length * 40) + "px";
  const methodCols = pivot.cols.filter(c => c !== "ИТОГО" && c !== "Заключений");
  surnameChart = new Chart(ctx, {
    type: "bar",
    data: {
      labels: pivot.rows.map(r => r["Фамилия"]),
      datasets: [
        {
          label: "Контроль",
          data: pivot.rows.map(r => methodCols.reduce((s, c) => s + (r[c] || 0), 0)),
          backgroundColor: C_TEAL, borderRadius: 4
        },
        {
          label: "Заключения",
          data: pivot.rows.map(r => r["Заключений"] || 0),
          backgroundColor: C_ORANGE, borderRadius: 4
        }
      ]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      plugins: { legend: { labels: { color: C_DARK } } },
      scales: {
        x: { stacked: false, grid: { display: false }, ticks: { color: C_DARK, autoSkip: false, maxRotation: 60, minRotation: 0 } },
        y: { stacked: false, grid: { color: "#E6EEEF" }, ticks: { color: C_DARK } }
      }
    }
  });
}

function workoutBySurname(pivotRows) {
  const acc = {};
  pivotRows.forEach(r => {
    const name = r["Фамилия"];
    if (!name) return;
    if (!acc[name]) acc[name] = 0;
    Object.keys(r).forEach(key => {
      const spec = NORMS[key];
      const v = r[key];
      if (spec && typeof v === "number" && v > 0) acc[name] += v * spec[0] * spec[1];
    });
  });
  return Object.keys(acc).map(name => [name, Math.round(acc[name] * 100) / 100]);
}
function workoutByMethod(pivotRows) {
  const acc = {};
  pivotRows.forEach(r => {
    Object.keys(r).forEach(key => {
      const spec = NORMS[key];
      const v = r[key];
      if (spec && typeof v === "number" && v > 0) acc[key] = (acc[key] || 0) + v * spec[0] * spec[1];
    });
  });
  return Object.keys(acc).map(m => [m, Math.round(acc[m] * 100) / 100]).sort((a, b) => b[1] - a[1]);
}

function drawWorkout(pivot) {
  const totalBox = document.getElementById("workout-total");
  const surnBox = document.getElementById("workout-table-box");
  const ctxS = document.getElementById("chart-workout-surnames");
  const ctxM = document.getElementById("chart-workout-methods");
  const wrapS = document.getElementById("wrap-workout-surnames");

  if (workoutSurnChart) workoutSurnChart.destroy();
  if (workoutMethChart) workoutMethChart.destroy();

  const perSurname = workoutBySurname(pivot.rows).sort((a, b) => b[1] - a[1]);
  const perMethod = workoutByMethod(pivot.rows);

  if (!perSurname.length) {
    totalBox.textContent = "";
    wrapS.style.display = "none";
    surnBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    return;
  }
  wrapS.style.display = "";

  const total = perSurname.reduce((s, x) => s + x[1], 0);
  const leader = perSurname[0];
  totalBox.innerHTML = "Итого за период: <b>" + fmt(total) + " чел·час</b> · лидер: <b>" +
    leader[0] + "</b> (" + fmt(leader[1]) + ")";

  const sortedAsc = perSurname.slice().sort((a, b) => a[1] - b[1]);
  const maxVal = sortedAsc[sortedAsc.length - 1][1];
  wrapS.style.height = Math.max(280, sortedAsc.length * 36 + 60) + "px";
  workoutSurnChart = new Chart(ctxS, {
    type: "bar",
    data: {
      labels: sortedAsc.map(x => x[0]),
      datasets: [{
        data: sortedAsc.map(x => x[1]),
        backgroundColor: sortedAsc.map(x => x[1] === maxVal ? C_DARK : C_MINT),
        borderRadius: 4
      }]
    },
    options: {
      indexAxis: "y", responsive: true, maintainAspectRatio: false,
      layout: { padding: { right: 44 } },
      plugins: { legend: { display: false } },
      scales: {
        x: { grid: { color: "#E6EEEF" }, ticks: { color: C_DARK } },
        y: { grid: { display: false }, ticks: { color: C_DARK, autoSkip: false } }
      }
    },
    plugins: [barValuePlugin(true)]
  });

  const maxM = perMethod.length ? perMethod[0][1] : 0;
  workoutMethChart = new Chart(ctxM, {
    type: "bar",
    data: {
      labels: perMethod.map(x => x[0]),
      datasets: [{
        data: perMethod.map(x => x[1]),
        backgroundColor: perMethod.map(x => x[1] === maxM ? C_DARK : C_TEAL),
        borderRadius: 4
      }]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      layout: { padding: { top: 24 } },
      plugins: { legend: { display: false } },
      scales: {
        x: { grid: { display: false }, ticks: { color: C_DARK, autoSkip: false, maxRotation: 45, minRotation: 0 } },
        y: { grid: { color: "#E6EEEF" }, ticks: { color: C_DARK } }
      }
    },
    plugins: [barValuePlugin(false)]
  });

  const body = perSurname.map(x => [x[0], fmt(x[1])]);
  body.push(["ВСЕГО", fmt(total)]);
  surnBox.innerHTML = '<div class="tblwrap">' + tableHTML(["Фамилия", "Выработка, чел·час"], body, ["left", "num"]) + "</div>";
}

// Топ-график: при внесённых часах — проценты (окраска по порогу 85%), иначе чел·часы
function drawTopChart(summ, from, to) {
  const ctx = document.getElementById("chart-top");
  const wrap = document.getElementById("wrap-top");
  if (topChart) topChart.destroy();
  if (!summ.length) { wrap.style.display = "none"; return; }
  wrap.style.display = "";

  const hasFact = anyFactInPeriod(from, to);
  const values = summ.map(r => {
    if (!hasFact) return r.total;
    const f = hoursInPeriod(r.name, from, to);
    return f > 0 ? r.total / f * 100 : 0;
  });
  const sorted = summ.map((r, i) => ({ name: r.name, v: values[i] }))
    .sort((a, b) => a.v - b.v);   // лидер окажется сверху
  const maxV = sorted[sorted.length - 1].v;
  wrap.style.height = Math.max(280, sorted.length * 36 + 60) + "px";
  topChart = new Chart(ctx, {
    type: "bar",
    data: {
      labels: sorted.map(x => x.name),
      datasets: [{
        data: sorted.map(x => x.v),
        // в режиме процентов: ниже 85% — оранжевый, 85% и выше — зелёный
        backgroundColor: sorted.map(x => hasFact
          ? (x.v >= PCT_TARGET ? C_GREEN : C_ORANGE)
          : (x.v === maxV ? C_DARK : C_MINT)),
        borderRadius: 4
      }]
    },
    options: {
      indexAxis: "y", responsive: true, maintainAspectRatio: false,
      layout: { padding: { right: 54 } },
      plugins: { legend: { display: false }, tooltip: { callbacks: { label: c => hasFact ? fmt(c.raw) + " %" : fmt(c.raw) + " чел·час" } } },
      scales: {
        x: { grid: { color: "#E6EEEF" }, ticks: { color: C_DARK } },
        y: { grid: { display: false }, ticks: { color: C_DARK, autoSkip: false } }
      }
    },
    plugins: [barValuePlugin(true)]
  });
}

// ===== Таблицы =====
function tableHTML(header, body, classes) {
  let html = '<table class="report"><thead><tr>';
  header.forEach((h, i) => { html += '<th class="' + (classes[i] || "") + '">' + h + "</th>"; });
  html += "</tr></thead><tbody>";
  body.forEach(row => {
    html += "<tr>";
    row.forEach((cell, i) => { html += '<td class="' + (classes[i] || "") + '">' + cell + "</td>"; });
    html += "</tr>";
  });
  html += "</tbody></table>";
  return html;
}

// ===== Даты и фильтры =====
function iso(d) {
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") +
         "-" + String(d.getDate()).padStart(2, "0");
}
function monthRange() {
  const d = new Date();
  return { from: iso(new Date(d.getFullYear(), d.getMonth(), 1)), to: iso(d) };
}
function weekRange() {
  const d = new Date();
  const dow = (d.getDay() + 6) % 7;
  return { from: iso(new Date(d.getFullYear(), d.getMonth(), d.getDate() - dow)), to: iso(d) };
}
function shiftedDate(days) {
  const d = new Date();
  d.setDate(d.getDate() - days);
  return iso(d);
}
function initDefaultRange() {
  if (!document.getElementById("date-from").value || !document.getElementById("date-to").value) {
    const r = monthRange();
    document.getElementById("date-from").value = r.from;
    document.getElementById("date-to").value = r.to;
  }
}
function setRange(from, to) {
  document.getElementById("date-from").value = from;
  document.getElementById("date-to").value = to;
  document.getElementById("date-day").value = "";
  loadReport();
}

// ===== События =====
document.getElementById("login-btn").addEventListener("click", tryLogin);
document.getElementById("code").addEventListener("keydown", e => { if (e.key === "Enter") tryLogin(); });
document.getElementById("tab-number").addEventListener("keydown", e => {
  if (e.key === "Enter") document.getElementById("code").focus();
});
document.getElementById("logout-btn").addEventListener("click", logout);

document.querySelectorAll("[data-quick]").forEach(b => b.addEventListener("click", () => {
  const q = b.getAttribute("data-quick");
  if (q === "today") setRange(iso(new Date()), iso(new Date()));
  else if (q === "yesterday") setRange(shiftedDate(1), shiftedDate(1));
  else if (q === "week") { const r = weekRange(); setRange(r.from, r.to); }
  else if (q === "month") { const r = monthRange(); setRange(r.from, r.to); }
}));
document.getElementById("btn-period").addEventListener("click", loadReport);
document.getElementById("btn-refresh").addEventListener("click", loadReport);
document.getElementById("date-day").addEventListener("change", e => {
  if (e.target.value) setRange(e.target.value, e.target.value);
});
document.getElementById("btn-download").addEventListener("click", e => {
  e.preventDefault();
  window.open(DATA_DOWNLOAD_URL, "_blank");
});

// ===== Старт =====
loadTime();
if (loadSession()) {
  showReport();
} else {
  document.getElementById("login-screen").style.display = "flex";
}

})();
