// Дашборд ЛНК: вход по табельному номеру и коду, таблицы, графики, фильтры,
// выработка в чел·час, сводная таблица с вводом фактических часов за период
// и процентом выработки. Часы хранятся на устройстве, отдельно по периодам.

// ===== Адреса данных: пробуются по очереди, пока один не ответит =====
const DATA_URLS = [
  "https://rustem-sys.github.io/kontrol-lnk/data.xlsx",
  "https://rustem-sys.github.io/data.xlsx",
  "https://raw.githubusercontent.com/rustem-sys/kontrol-lnk/main/data.xlsx"
];
const CODES_URLS = [
  "https://rustem-sys.github.io/kontrol-lnk/codes.json",
  "https://rustem-sys.github.io/codes.json",
  "https://raw.githubusercontent.com/rustem-sys/kontrol-lnk/main/codes.json"
];
let DATA_DOWNLOAD_URL = DATA_URLS[0];

const METHOD_ORDER = ["ВИК", "МПД", "РК", "УЗК", "УЗК стыков", "УЗТ",
                      "ПВК", "МПК", "СА", "ТВ", "МГ", "МИ", "МКК", "Заключений"];

// Нормы времени и коэффициенты (как в collect.py)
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

// Палитра СИБУР (брендбук)
const SIBUR_COLORS = ["#008C95", "#77E2C3", "#E64B38", "#008DFC", "#FCC217",
                      "#00313C", "#FC786E", "#2E3187", "#00B4A0", "#5BC0DE"];

let factChart = null, surnameChart = null, workoutSurnChart = null,
    workoutMethChart = null, topChart = null;
let lastPivot = null;   // последняя сводка «фамилия × метод»
let LOGIN = null;       // вошедший: { tab, fio }

const SESSION_KEY = "lnk_session_v1";
const TIME_KEY = "lnk_fact_hours_v1";
let timeStore = {};     // { "от__по": { "Фамилия": часы } }

function bust(url) {
  return url + (url.indexOf("?") === -1 ? "?" : "&") + "t=" + Date.now();
}

// ===== Часы: хранение на устройстве, отдельно для каждого периода =====
function loadTime() {
  try { timeStore = JSON.parse(localStorage.getItem(TIME_KEY)) || {}; }
  catch (e) { timeStore = {}; }
  if (!timeStore || typeof timeStore !== "object") timeStore = {};
}
function saveTime() {
  try { localStorage.setItem(TIME_KEY, JSON.stringify(timeStore)); } catch (e) {}
}
function curFrom() { return document.getElementById("date-from").value; }
function curTo()   { return document.getElementById("date-to").value; }
function periodKey() { return curFrom() + "__" + curTo(); }
function periodMap() {
  const k = periodKey();
  if (!timeStore[k]) timeStore[k] = {};
  return timeStore[k];
}
function hoursOf(name) {
  const v = Number(periodMap()[name]);
  return isNaN(v) ? 0 : v;
}
function setHours(name, value) {
  const m = periodMap();
  const v = Number(String(value).replace(",", "."));
  if (isNaN(v) || v <= 0) delete m[name]; else m[name] = v;
  saveTime();
}

// ===== Вход =====
async function loadCodes() {
  let lastErr = null;
  for (const url of CODES_URLS) {
    try {
      const resp = await fetch(bust(url));
      if (!resp.ok) throw new Error("HTTP " + resp.status);
      return await resp.json();
    } catch (e) { lastErr = e; }
  }
  throw lastErr || new Error("Список кодов недоступен");
}

async function tryLogin() {
  const tab = document.getElementById("tab-number").value.trim();
  const code = document.getElementById("code").value.trim();
  const msg = document.getElementById("login-msg");
  if (!tab || !code) { msg.textContent = "Введите табельный номер и код"; return; }
  try {
    const codes = await loadCodes();
    const person = codes[tab];
    if (!person || String(person.code) !== code) {
      msg.textContent = "Неверный табельный номер или код";
      return;
    }
    LOGIN = { tab: tab, fio: person.fio || tab };
    try { localStorage.setItem(SESSION_KEY, JSON.stringify(LOGIN)); } catch (e) {}
    enterApp();
  } catch (e) {
    msg.textContent = "Ошибка: " + e.message;
  }
}

function enterApp() {
  document.getElementById("login-screen").style.display = "none";
  document.getElementById("report-screen").style.display = "block";
  document.getElementById("hello-name").textContent = LOGIN ? LOGIN.fio : "";
  loadReport();
}

function logout() {
  LOGIN = null;
  try { localStorage.removeItem(SESSION_KEY); } catch (e) {}
  document.getElementById("report-screen").style.display = "none";
  document.getElementById("login-screen").style.display = "flex";
  document.getElementById("login-msg").textContent = "";
  document.getElementById("code").value = "";
}

// ===== Чтение xlsx =====
async function fetchWorkbook(url) {
  const resp = await fetch(bust(url));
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
    try {
      const wb = await fetchWorkbook(url);
      DATA_DOWNLOAD_URL = url;
      return wb;
    } catch (e) { lastErr = e; }
  }
  throw lastErr || new Error("Файл данных недоступен");
}

// "17.12.2026" -> Date
function parseRuDate(s) {
  if (s instanceof Date) return s;
  const p = String(s).split(".");
  if (p.length !== 3) return null;
  const d = new Date(+p[2], +p[1] - 1, +p[0]);
  return isNaN(d.getTime()) ? null : d;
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

// Свод «Проведено фактически» по видам контроля
function factByMethod(factRows) {
  const m = {};
  factRows.forEach(r => {
    const k = r["Вид контроля"];
    if (!k) return;
    m[k] = (m[k] || 0) + (Number(r["Количество"]) || 0);
  });
  return Object.entries(m).sort((a, b) => b[1] - a[1]);
}

// Свод «По фамилиям»: строки — фамилии, столбцы — виды контроля, ИТОГО
function pivotBySurname(detailRows, methodOrder) {
  const piv = {};
  const methods = {};
  detailRows.forEach(r => {
    const s = r["Фамилия"] || "Без фамилии";
    const k = r["Вид контроля"];
    if (!k) return;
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
  out.sort((a, b) => a["Фамилия"].localeCompare(b["Фамилия"], "ru"));
  return { rows: out, cols: cols.concat(["ИТОГО"]) };
}

// Число -> строка с запятой
function fmt(n) {
  if (Number.isInteger(n)) return String(n);
  return String(Math.round(n * 100) / 100).replace(".", ",");
}
function fmt1(n) { // для процентов: один знак после запятой
  return String(Math.round(n * 10) / 10).replace(".", ",");
}

// ===== Сводная таблица «Выработка по сотрудникам» =====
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
  }).sort((a, b) => a.name.localeCompare(b.name, "ru"));
}

// Методы, по которым за период есть работа
function visibleMethods(summ, methodCols) {
  return methodCols.filter(m => summ.some(r => r.per[m] > 0));
}

function updateLab(summ) {
  const box = document.getElementById("lab-total");
  if (!box) return;
  const total = summ.reduce((s, r) => s + r.total, 0);
  const fact = summ.reduce((s, r) => s + hoursOf(r.name), 0);
  const pct = fact > 0 ? total / fact * 100 : null;
  box.innerHTML = "Итого по лаборатории: <b>" + fmt(total) + " чел·час</b>" +
    " · внесено часов: <b>" + (fact > 0 ? fmt(fact) : "—") + "</b>" +
    " · выработка лаборатории: <b>" + (pct !== null ? fmt1(pct) + "%" : "—") + "</b>";
}

function renderSummary(summ, methodCols) {
  const box = document.getElementById("summary-box");
  if (!box) return;
  updateLab(summ);

  if (!summ.length) {
    box.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    drawTopChart(summ);
    return;
  }

  const cols = visibleMethods(summ, methodCols);
  let html = '<div class="tblwrap"><table class="report summary"><thead><tr><th class="left">Фамилия</th>';
  cols.forEach(m => { html += '<th class="vert"><span>' + m + '</span></th>'; });
  html += '<th class="vert"><span>ИТОГО, чел·час</span></th>' +
          '<th class="vert"><span>Факт, часы</span></th>' +
          '<th class="vert"><span>Выработка, %</span></th></tr></thead><tbody>';

  let tNorm = 0, tFact = 0;
  summ.forEach(r => {
    const fact = hoursOf(r.name);
    const pct = fact > 0 ? r.total / fact * 100 : null;
    tNorm += r.total;
    tFact += fact;
    html += '<tr><td class="left">' + r.name + "</td>";
    cols.forEach(m => { html += "<td>" + (r.per[m] > 0 ? fmt(r.per[m]) : "—") + "</td>"; });
    html += "<td><b>" + fmt(r.total) + "</b></td>";
    html += '<td><input type="number" min="0" step="0.1" class="hrs fact-input" data-name="' +
      r.name + '" value="' + (fact > 0 ? fmt(fact) : "") + '" placeholder="0"></td>';
    html += "<td class='num " + pctClass(pct) + "'>" + (pct !== null ? fmt1(pct) + "%" : "—") + "</td></tr>";
  });

  const tPct = tFact > 0 ? tNorm / tFact * 100 : null;
  html += '<tr class="total"><td class="left">ВСЕГО</td>';
  cols.forEach(m => {
    const s = summ.reduce((acc, r) => acc + (r.per[m] || 0), 0);
    html += "<td>" + (s > 0 ? fmt(s) : "—") + "</td>";
  });
  html += "<td>" + fmt(tNorm) + "</td><td>" + (tFact > 0 ? fmt(tFact) : "—") + "</td><td>" +
    (tPct !== null ? fmt1(tPct) + "%" : "—") + "</td></tr>";
  html += "</tbody></table></div>";
  box.innerHTML = html;

  box.querySelectorAll(".fact-input").forEach(inp => {
    inp.addEventListener("change", () => {
      setHours(inp.dataset.name, inp.value);
      rebuildSummary();
    });
  });

  drawTopChart(summ);
}

function pctClass(p) {
  if (p === null) return "";
  if (p >= 100) return "pct-good";
  if (p >= 70) return "pct-warn";
  return "pct-bad";
}

// Пересчитать сводную таблицу и топ-график без перезагрузки данных
function rebuildSummary() {
  if (!lastPivot) return;
  const methodCols = lastPivot.cols.filter(c => c !== "ИТОГО");
  const summ = summaryWorkout(lastPivot.rows, methodCols);
  renderSummary(summ, methodCols);
}

// ===== Топ-график: все фамилии, лидер сверху =====
// Если хоть у кого-то вписаны часы — показывает процент выработки,
// иначе — итоговые чел·часы.
function drawTopChart(summ) {
  const ctx = document.getElementById("chart-top");
  const wrap = document.getElementById("wrap-top");
  if (!ctx || !wrap) return;
  if (topChart) topChart.destroy();
  if (!summ.length) { wrap.style.display = "none"; return; }
  wrap.style.display = "";

  const anyFact = summ.some(r => hoursOf(r.name) > 0);
  const values = summ.map(r =>
    anyFact ? (hoursOf(r.name) > 0 ? r.total / hoursOf(r.name) * 100 : 0) : r.total);
  const maxV = Math.max.apply(null, values);

  const sorted = summ.map((r, i) => ({ name: r.name, v: values[i] }))
    .sort((a, b) => a.v - b.v); // лидер окажется сверху
  wrap.style.height = Math.max(280, sorted.length * 36 + 60) + "px";
  topChart = new Chart(ctx, {
    type: "bar",
    data: {
      labels: sorted.map(x => x.name),
      datasets: [{
        data: sorted.map(x => x.v),
        backgroundColor: sorted.map(x => x.v === maxV ? "#00313C" : "#77E2C3"),
        borderRadius: 4
      }]
    },
    options: {
      indexAxis: "y",
      responsive: true,
      maintainAspectRatio: false,
      layout: { padding: { right: 52 } },
      plugins: { legend: { display: false } },
      scales: {
        x: { grid: { color: "#DCE7E9" }, ticks: { color: "#00313C" } },
        y: { grid: { display: false }, ticks: { color: "#00313C", autoSkip: false } }
      }
    },
    plugins: [barValuePlugin(anyFact)]
  });
}

// Плагин: подписывает значение у каждой полосы/столбца
function barValuePlugin(asPercent) {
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
        ctx.fillStyle = "#00313C";
        ctx.font = "600 12px Arial, sans-serif";
        ctx.textAlign = "left";
        ctx.textBaseline = "middle";
        ctx.fillText(asPercent ? fmt1(v) + "%" : fmt(v), bar.x + 6, bar.y);
        ctx.restore();
      });
    }
  };
}

// ===== Даты и периоды =====
function monthRange() {
  const d = new Date();
  return { from: iso(new Date(d.getFullYear(), d.getMonth(), 1)), to: iso(d) };
}
function weekRange() {
  const d = new Date();
  const dow = (d.getDay() + 6) % 7; // понедельник = 0
  return { from: iso(new Date(d.getFullYear(), d.getMonth(), d.getDate() - dow)), to: iso(d) };
}
function shiftedDate(days) {
  const d = new Date();
  d.setDate(d.getDate() - days);
  return iso(d);
}
function iso(d) {
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") +
         "-" + String(d.getDate()).padStart(2, "0");
}

// ===== Расчёт выработки в чел·час =====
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

// ===== Загрузка и отрисовка =====
async function loadReport() {
  const factBox = document.getElementById("fact-box");
  const surnBox = document.getElementById("surnames-box");
  const sumBox = document.getElementById("summary-box");
  const status = document.getElementById("load-status");
  factBox.innerHTML = '<div class="loading">Загружаю данные…</div>';
  surnBox.innerHTML = "";
  if (sumBox) sumBox.innerHTML = '<div class="loading">Загружаю данные…</div>';
  if (status) status.textContent = "Загружаю данные…";

  const from = curFrom(), to = curTo();

  try {
    const wb = await loadWorkbookAny();
    const factRows = filterByPeriod(wb["Факт детально"] || [], from, to);
    const detailRows = filterByPeriod(wb["Детально"] || [], from, to);

    // --- Проведено фактически ---
    const fact = factByMethod(factRows);
    if (fact.length === 0) {
      factBox.innerHTML = '<div class="empty">За выбранный период данных нет. Нажмите «Обновить» позже — возможно, воркфлоу ещё не отработал.</div>';
    } else {
      factBox.innerHTML = tableHTML(["Вид контроля", "Проведено"],
        fact.map(x => [x[0], fmt(x[1])]), ["method", "num"]);
    }

    // --- По фамилиям ---
    const pivot = pivotBySurname(detailRows, METHOD_ORDER);
    lastPivot = pivot;
    if (pivot.rows.length === 0) {
      surnBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    } else {
      const header = ["Фамилия"].concat(pivot.cols);
      const body = pivot.rows.map(r => header.map(h => {
        const v = r[h];
        return (typeof v === "number" && h !== "Фамилия") ? fmt(v) : v;
      }));
      surnBox.innerHTML = '<div class="tblwrap">' +
        tableHTML(header, body, ["left"].concat(pivot.cols.map(() => "num"))) + "</div>";
    }

    drawCharts(fact, pivot.rows, pivot.cols);
    rebuildSummary();
    if (status) status.textContent = "Данные: " + (DATA_DOWNLOAD_URL || "");
  } catch (e) {
    factBox.innerHTML = "";
    surnBox.innerHTML = '<div class="error">Ошибка загрузки: ' + e.message +
      '. Если вы только что заливали файлы — подождите пару минут, GitHub обновляет кеш.</div>';
    if (sumBox) sumBox.innerHTML = "";
    lastPivot = null;
    if (status) status.textContent = "Ошибка загрузки данных";
  }
}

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

function drawCharts(fact, rows, cols) {
  // График 1: фактически проведено по видам контроля
  const ctx1 = document.getElementById("chart-fact");
  if (factChart) factChart.destroy();
  if (fact.length) {
    factChart = new Chart(ctx1, {
      type: "bar",
      data: {
        labels: fact.map(x => x[0]),
        datasets: [{ data: fact.map(x => x[1]), backgroundColor: "#008C95", borderRadius: 4 }]
      },
      options: {
        indexAxis: "y",
        responsive: true,
        maintainAspectRatio: false,
        plugins: { legend: { display: false } },
        scales: {
          x: { grid: { color: "#DCE7E9" }, ticks: { color: "#00313C" } },
          y: { grid: { display: false }, ticks: { color: "#00313C", autoSkip: false } }
        }
      }
    });
  }

  // График 2: по фамилиям — контроль и заключения
  const ctx2 = document.getElementById("chart-surnames");
  const wrap2 = document.getElementById("wrap-surnames");
  if (surnameChart) surnameChart.destroy();
  if (rows.length) {
    const methodCols = cols.filter(c => c !== "ИТОГО" && c !== "Заключений");
    wrap2.style.height = Math.max(280, rows.length * 40) + "px";
    surnameChart = new Chart(ctx2, {
      type: "bar",
      data: {
        labels: rows.map(r => r["Фамилия"]),
        datasets: [
          {
            label: "Контроль",
            data: rows.map(r => methodCols.reduce((s, c) => s + (r[c] || 0), 0)),
            backgroundColor: "#008C95",
            borderRadius: 4
          },
          {
            label: "Заключения",
            data: rows.map(r => r["Заключений"] || 0),
            backgroundColor: "#E64B38",
            borderRadius: 4
          }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: { legend: { labels: { color: "#00313C" } } },
        scales: {
          x: { stacked: false, grid: { display: false },
               ticks: { color: "#00313C", autoSkip: false, maxRotation: 60, minRotation: 0 } },
          y: { stacked: false, grid: { color: "#DCE7E9" }, ticks: { color: "#00313C" } }
        }
      }
    });
  } else {
    wrap2.style.height = "280px";
  }

  drawWorkout(rows);
}

function drawWorkout(pivotRows) {
  const totalBox = document.getElementById("workout-total");
  const surnBox = document.getElementById("workout-table-box");
  const ctxS = document.getElementById("chart-workout-surnames");
  const ctxM = document.getElementById("chart-workout-methods");
  const wrapS = document.getElementById("wrap-workout-surnames");

  if (workoutSurnChart) workoutSurnChart.destroy();
  if (workoutMethChart) workoutMethChart.destroy();

  const perSurname = workoutBySurname(pivotRows).sort((a, b) => b[1] - a[1]);
  const perMethod = workoutByMethod(pivotRows);

  if (perSurname.length === 0) {
    totalBox.innerHTML = "";
    wrapS.style.height = "280px";
    surnBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    return;
  }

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
        backgroundColor: sortedAsc.map(x => x[1] === maxVal ? "#00313C" : "#77E2C3"),
        borderRadius: 4
      }]
    },
    options: {
      indexAxis: "y",
      responsive: true,
      maintainAspectRatio: false,
      layout: { padding: { right: 52 } },
      plugins: { legend: { display: false } },
      scales: {
        x: { grid: { color: "#DCE7E9" }, ticks: { color: "#00313C" } },
        y: { grid: { display: false }, ticks: { color: "#00313C", autoSkip: false } }
      }
    },
    plugins: [barValuePlugin(false)]
  });

  const maxM = perMethod.length ? perMethod[0][1] : 0;
  workoutMethChart = new Chart(ctxM, {
    type: "bar",
    data: {
      labels: perMethod.map(x => x[0]),
      datasets: [{
        data: perMethod.map(x => x[1]),
        backgroundColor: perMethod.map(x => x[1] === maxM ? "#00313C" : "#008C95"),
        borderRadius: 4
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      layout: { padding: { top: 24 } },
      plugins: { legend: { display: false } },
      scales: {
        x: { grid: { display: false },
             ticks: { color: "#00313C", autoSkip: false, maxRotation: 45, minRotation: 0 } },
        y: { grid: { color: "#DCE7E9" }, ticks: { color: "#00313C" } }
      }
    },
    plugins: [barValuePlugin(false)]
  });

  const body = perSurname.map(x => [x[0], fmt(x[1])]);
  body.push(["ВСЕГО", fmt(total)]);
  surnBox.innerHTML = tableHTML(["Фамилия", "Выработка, чел·час"], body, ["left", "num"]);
}

// ===== Фильтры =====
function setRange(from, to) {
  document.getElementById("date-from").value = from;
  document.getElementById("date-to").value = to;
  document.getElementById("date-day").value = "";
  loadReport();
}

document.getElementById("btn-refresh").addEventListener("click", loadReport);
document.getElementById("btn-download").addEventListener("click", () => {
  window.open(DATA_DOWNLOAD_URL, "_blank");
});
document.querySelectorAll("[data-quick]").forEach(btn => {
  btn.addEventListener("click", () => {
    const q = btn.getAttribute("data-quick");
    if (q === "today") setRange(iso(new Date()), iso(new Date()));
    else if (q === "yesterday") setRange(shiftedDate(1), shiftedDate(1));
    else if (q === "week") { const r = weekRange(); setRange(r.from, r.to); }
    else if (q === "month") { const r = monthRange(); setRange(r.from, r.to); }
  });
});
document.getElementById("btn-period").addEventListener("click", loadReport);
document.getElementById("date-day").addEventListener("change", e => {
  if (e.target.value) setRange(e.target.value, e.target.value);
});

// ===== Вход и старт =====
document.getElementById("login-btn").addEventListener("click", tryLogin);
document.getElementById("logout-btn").addEventListener("click", logout);
document.getElementById("tab-number").addEventListener("keydown", e => {
  if (e.key === "Enter") document.getElementById("code").focus();
});
document.getElementById("code").addEventListener("keydown", e => {
  if (e.key === "Enter") tryLogin();
});

(function init() {
  // период по умолчанию: текущий месяц
  const r = monthRange();
  document.getElementById("date-from").value = r.from;
  document.getElementById("date-to").value = r.to;

  loadTime();
  try {
    const s = JSON.parse(localStorage.getItem(SESSION_KEY));
    if (s && s.fio) { LOGIN = s; enterApp(); return; }
  } catch (e) {}
  // без сессии — экран входа
})();
