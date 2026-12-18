// Дашборд: таблицы, графики, фильтр по датам и дням, выработка в часах

const DATA_URL = "data.xlsx";
const DATA_DOWNLOAD_URL = "data.xlsx";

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

// Палитра СИБУР (из брендбука) для графиков
const SIBUR_COLORS = ["#008C95", "#77E2C3", "#E64B38", "#008DFC", "#FCC217",
                      "#00313C", "#FC786E", "#2E3187", "#00B4A0", "#5BC0DE"];

let factChart = null, surnameChart = null, workoutSurnChart = null, workoutMethChart = null;

// Состояние: список фамилий из базы и последний выбранный период
let SURNAME_LIST = [];
let lastPivot = null, lastPeriod = null;

// ---- Мелкие утилиты ----
function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
function num(v) {
  if (typeof v === "number") return isNaN(v) ? 0 : v;
  if (typeof v !== "string") return 0;
  const x = parseFloat(v.replace(",", ".").replace(/\s/g, ""));
  return isNaN(x) ? 0 : x;
}
function fmt(v) {
  if (typeof v !== "number" || isNaN(v)) return (v == null) ? "" : String(v);
  const r = Math.round(v * 100) / 100;
  return r.toLocaleString("ru-RU", { maximumFractionDigits: 2 });
}
function iso(d) {
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") +
         "-" + String(d.getDate()).padStart(2, "0");
}
function isoDate(d) { return iso(d); }
function normDate(v) {
  if (v == null || v === "") return "";
  if (v instanceof Date) return isoDate(v);
  if (typeof v === "number") {
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    return isNaN(d) ? "" : isoDate(d);
  }
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const m = s.match(/^(\d{1,2})[.\/](\d{1,2})[.\/](\d{4})/);
  if (m) return m[3] + "-" + m[2].padStart(2, "0") + "-" + m[1].padStart(2, "0");
  const d = new Date(s);
  return isNaN(d) ? s.slice(0, 10) : isoDate(d);
}

function monthRange() {
  const d = new Date();
  const first = new Date(d.getFullYear(), d.getMonth(), 1);
  return { from: iso(first), to: iso(d) };
}
function weekRange() {
  const d = new Date();
  const dow = (d.getDay() + 6) % 7; // понедельник = 0
  const mon = new Date(d.getFullYear(), d.getMonth(), d.getDate() - dow);
  return { from: iso(mon), to: iso(d) };
}
function shiftedDate(days) {
  const d = new Date();
  d.setDate(d.getDate() - days);
  return iso(d);
}

// Плагин: подписывает значение у каждой полосы/столбца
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
        ctx.fillStyle = "#00313C";
        ctx.font = "600 12px Arial, sans-serif";
        if (horizontal) {
          ctx.textAlign = "left";
          ctx.textBaseline = "middle";
          ctx.fillText(fmt(v), bar.x + 6, bar.y);
        } else {
          ctx.textAlign = "center";
          ctx.textBaseline = "bottom";
          ctx.fillText(fmt(v), bar.x, bar.y - 4);
        }
        ctx.restore();
      });
    }
  };
}

// ---- Чтение базы ----
async function fetchWorkbook(url) {
  const buf = await fetch(url + "?t=" + Date.now()).then(r => {
    if (!r.ok) throw new Error("не удалось скачать data.xlsx (код " + r.status + ")");
    return r.arrayBuffer();
  });
  const wb = XLSX.read(buf, { type: "array", cellDates: true });
  const out = {};
  wb.SheetNames.forEach(name => {
    out[name] = XLSX.utils.sheet_to_json(wb.Sheets[name], { defval: "" });
  });
  return out;
}

function filterByPeriod(rows, from, to) {
  return (rows || []).filter(r => {
    const d = normDate(r["Дата"]);
    if (!d) return false;
    if (from && d < from) return false;
    if (to && d > to) return false;
    return true;
  });
}

// --- Таблица «Проведено фактически»: сумма по видам контроля ---
function factByMethod(rows) {
  const acc = {};
  rows.forEach(r => {
    const m = r["Вид контроля"];
    if (!m) return;
    acc[m] = (acc[m] || 0) + num(r["Проведено"]);
  });
  const out = [];
  METHOD_ORDER.forEach(m => { if (acc[m]) out.push([m, acc[m]]); });
  Object.keys(acc).forEach(m => {
    if (METHOD_ORDER.indexOf(m) < 0) out.push([m, acc[m]]);
  });
  return out;
}

// --- Сводка по фамилиям: строка на фамилию, столбец на метод ---
function pivotBySurname(rows, methodOrder) {
  const rowsMap = {};
  const colsSet = new Set();
  rows.forEach(r => {
    const name = r["Фамилия"];
    if (!name) return;
    if (!rowsMap[name]) rowsMap[name] = { "Фамилия": name };
    methodOrder.forEach(m => {
      const v = num(r[m]);
      if (v) {
        rowsMap[name][m] = (rowsMap[name][m] || 0) + v;
        colsSet.add(m);
      }
    });
  });
  const out = Object.keys(rowsMap).sort((a, b) => a.localeCompare(b, "ru")).map(name => rowsMap[name]);
  const cols = methodOrder.filter(m => colsSet.has(m));
  if (out.length) cols.push("ИТОГО");
  out.forEach(r => {
    r["ИТОГО"] = cols.reduce((s, c) => s + (c === "ИТОГО" ? 0 : (r[c] || 0)), 0);
  });
  return { rows: out, cols: cols };
}

// ---- Расчёт выработки в чел·час ----
// Работает со строками сводки по фамилиям (столбцы = методы контроля):
// чел·час = количество × норма × коэффициент
function workoutBySurname(pivotRows) {
  const acc = {};
  pivotRows.forEach(r => {
    const name = r["Фамилия"];
    if (!name) return;
    if (!acc[name]) acc[name] = 0;
    Object.keys(r).forEach(key => {
      const spec = NORMS[key];
      const v = r[key];
      if (spec && typeof v === "number" && v > 0) {
        acc[name] += v * spec[0] * spec[1];
      }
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
      if (spec && typeof v === "number" && v > 0) {
        acc[key] = (acc[key] || 0) + v * spec[0] * spec[1];
      }
    });
  });
  return Object.keys(acc).map(m => [m, Math.round(acc[m] * 100) / 100])
    .sort((a, b) => b[1] - a[1]);
}

// ---- Хранение внесённых часов (только на этом устройстве) ----
const TIME_KEY = "lnk_time_entries_v1";
function loadEntries() {
  try { return JSON.parse(localStorage.getItem(TIME_KEY) || "[]") || []; }
  catch (e) { return []; }
}
function saveEntries(list) {
  try { localStorage.setItem(TIME_KEY, JSON.stringify(list)); } catch (e) {}
}

// ---- Панель внесения времени ----
function renderTimePanel() {
  const box = document.getElementById("time-box");
  if (!box) return;
  const options = SURNAME_LIST.length
    ? SURNAME_LIST.map(n => '<option value="' + esc(n) + '">' + esc(n) + '</option>').join("")
    : '<option value="">— загрузка данных… —</option>';
  box.innerHTML =
    '<div class="time-form">' +
      '<div class="tf-field"><label>Дата</label>' +
        '<input type="date" id="time-date"></div>' +
      '<div class="tf-field"><label>Сотрудник</label>' +
        '<select id="time-name">' + options + '</select></div>' +
      '<div class="tf-field"><label>Часов</label>' +
        '<input type="number" id="time-hours" min="0" max="24" step="0.1" placeholder="8"></div>' +
      '<button id="time-add-btn" class="btn primary">Добавить</button>' +
    '</div>' +
    '<div id="time-entries" class="time-entries"></div>' +
    '<p class="hint">Часы сохраняются только на этом устройстве: у каждого — свой список, у других он не меняется.</p>';
  document.getElementById("time-date").value = iso(new Date());
  document.getElementById("time-add-btn").addEventListener("click", addTimeEntry);
  renderTimeEntries();
}

function renderTimeEntries() {
  const box = document.getElementById("time-entries");
  if (!box) return;
  const list = loadEntries();
  if (!list.length) {
    box.innerHTML = '<div class="empty">Записей пока нет.</div>';
    return;
  }
  const from = lastPeriod ? lastPeriod.from : "";
  const to = lastPeriod ? lastPeriod.to : "";
  box.innerHTML = list.map((e, i) => {
    const inPeriod = (!from || e.date >= from) && (!to || e.date <= to);
    return '<span class="chip' + (inPeriod ? "" : " muted") + '">' +
      esc(e.date) + " · " + esc(e.name) + " · " + fmt(num(e.hours)) + " ч" +
      '<button class="chip-x" data-i="' + i + '" title="Удалить">×</button></span>';
  }).join("") + '<button id="time-clear-btn" class="btn small">Очистить всё</button>';
  box.querySelectorAll(".chip-x").forEach(b => b.addEventListener("click", () => {
    const l = loadEntries();
    l.splice(Number(b.dataset.i), 1);
    saveEntries(l);
    renderTimeEntries();
    refreshPercent();
  }));
  const clearBtn = document.getElementById("time-clear-btn");
  if (clearBtn) clearBtn.addEventListener("click", () => {
    saveEntries([]);
    renderTimeEntries();
    refreshPercent();
  });
}

function addTimeEntry() {
  const date = document.getElementById("time-date").value;
  const name = document.getElementById("time-name").value;
  const hours = num(document.getElementById("time-hours").value);
  if (!date) { alert("Выберите дату"); return; }
  if (!name) { alert("Выберите сотрудника"); return; }
  if (!(hours > 0)) { alert("Укажите часы"); return; }
  const list = loadEntries();
  list.push({ date: date, name: name, hours: Math.round(hours * 100) / 100 });
  saveEntries(list);
  document.getElementById("time-hours").value = "";
  renderTimeEntries();
  refreshPercent();
}

function refreshPercent() {
  if (lastPivot && lastPeriod) renderPercent(lastPivot, lastPeriod.from, lastPeriod.to);
}

// ---- Таблица «Процент выработки» ----
function renderPercent(pivotRows, from, to) {
  const box = document.getElementById("percent-table-box");
  if (!box) return;
  const norm = workoutBySurname(pivotRows);
  if (!norm.length) {
    box.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    return;
  }
  const fact = {};
  loadEntries().forEach(e => {
    if (!e.date) return;
    if (from && e.date < from) return;
    if (to && e.date > to) return;
    fact[e.name] = (fact[e.name] || 0) + num(e.hours);
  });
  const rows = norm.map(pair => {
    const f = Math.round((fact[pair[0]] || 0) * 100) / 100;
    const p = (f > 0 && pair[1] > 0) ? pair[1] / f * 100 : null;
    return [pair[0], pair[1], f, p];
  });
  const totN = rows.reduce((s, r) => s + r[1], 0);
  const totF = rows.reduce((s, r) => s + r[2], 0);
  rows.push(["ВСЕГО", Math.round(totN * 100) / 100, Math.round(totF * 100) / 100,
             totF > 0 ? totN / totF * 100 : null]);
  box.innerHTML = tableHTML(
    ["Фамилия", "Норма, чел·час", "Факт, часы", "Выработка, %"],
    rows.map(r => [
      esc(r[0]),
      fmt(r[1]),
      r[2] > 0 ? fmt(r[2]) : "—",
      r[3] != null ? fmt(r[3]) : "—"
    ]),
    ["name", "num", "num", "num"]
  );
}

// ---- Таблица «Норма времени по методам, чел·час» ----
function renderMethodTime(pivotRows) {
  const box = document.getElementById("meth-time-table-box");
  if (!box) return;
  if (!pivotRows.length) {
    box.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    return;
  }
  const matrix = {};
  const methSet = new Set();
  pivotRows.forEach(r => {
    const name = r["Фамилия"];
    if (!name) return;
    matrix[name] = matrix[name] || {};
    Object.keys(r).forEach(k => {
      const spec = NORMS[k];
      const v = r[k];
      if (spec && typeof v === "number" && v > 0) {
        matrix[name][k] = (matrix[name][k] || 0) + v * spec[0] * spec[1];
        methSet.add(k);
      }
    });
  });
  const others = Object.keys(matrix).reduce((a, name) => {
    Object.keys(matrix[name]).forEach(k => { if (!METHOD_ORDER.includes(k)) a.add(k); });
    return a;
  }, new Set());
  const cols = METHOD_ORDER.filter(m => methSet.has(m)).concat(Array.from(others));
  const header = ["Фамилия"].concat(cols, "ИТОГО");
  const body = Object.keys(matrix).sort((a, b) => a.localeCompare(b, "ru")).map(name => {
    const row = [esc(name)];
    let tot = 0;
    cols.forEach(m => {
      const v = matrix[name][m];
      if (v != null) tot += v;
      row.push(v != null ? fmt(v) : "");
    });
    row.push(fmt(tot));
    return row;
  });
  const totals = ["ВСЕГО"];
  let grand = 0;
  cols.forEach(m => {
    const s = Object.keys(matrix).reduce((a, name) => a + (matrix[name][m] || 0), 0);
    grand += s;
    totals.push(fmt(s));
  });
  totals.push(fmt(grand));
  body.push(totals);
  box.innerHTML = tableHTML(header, body,
    ["name"].concat(cols.map(() => "num"), "num"));
}

// ---- Основная загрузка ----
async function loadReport() {
  const factBox = document.getElementById("fact-table-box");
  const surnBox = document.getElementById("surname-table-box");
  factBox.innerHTML = '<div class="loading">Загружаю данные…</div>';
  surnBox.innerHTML = "";

  const from = document.getElementById("date-from").value;
  const to = document.getElementById("date-to").value;
  lastPeriod = { from: from, to: to };

  try {
    const wb = await fetchWorkbook(DATA_URL);
    const allDetail = wb["Детально"] || [];
    // список фамилий для формы внесения времени — из всей базы, без фильтра
    SURNAME_LIST = Array.from(new Set(allDetail
      .map(r => r["Фамилия"]).filter(n => n)))
      .sort((a, b) => a.localeCompare(b, "ru"));
    renderTimePanel();

    const factRows = filterByPeriod(wb["Факт детально"] || [], from, to);
    const detailRows = filterByPeriod(allDetail, from, to);

    // --- Таблица «Проведено фактически» ---
    const fact = factByMethod(factRows);
    if (fact.length === 0) {
      factBox.innerHTML = '<div class="empty">За выбранный период данных нет. Нажмите «Обновить» позже — возможно, воркфлоу ещё не отработал.</div>';
    } else {
      factBox.innerHTML = tableHTML(["Вид контроля", "Проведено"],
        fact.map(pair => [esc(pair[0]), fmt(pair[1])]), ["method", "num"]);
    }

    // --- Таблица «По фамилиям» ---
    const piv = pivotBySurname(detailRows, METHOD_ORDER);
    lastPivot = piv.rows;
    if (piv.rows.length === 0) {
      surnBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    } else {
      const header = ["Фамилия"].concat(piv.cols);
      const body = piv.rows.map(r => header.map(h => {
        const v = r[h];
        return (typeof v === "number" && h !== "Фамилия") ? fmt(v) : esc(v);
      }));
      surnBox.innerHTML = tableHTML(header, body, ["name"].concat(piv.cols.map(() => "num")));
    }

    drawCharts(fact, piv.rows, piv.cols, detailRows);
    renderPercent(piv.rows, from, to);
    renderMethodTime(piv.rows);
  } catch (e) {
    factBox.innerHTML = "";
    surnBox.innerHTML = '<div class="error">Ошибка загрузки: ' + esc(e.message) +
      '<br>Если вы только что заливали файлы — подождите пару минут, GitHub обновляет кеш.</div>';
    renderTimePanel();
  }
}

function tableHTML(header, body, classes) {
  let html = '<table class="report"><thead><tr>';
  header.forEach((h, i) => {
    html += '<th class="' + (classes[i] || "") + '">' + h + "</th>";
  });
  html += "</tr></thead><tbody>";
  body.forEach(row => {
    html += "<tr>";
    row.forEach((cell, i) => {
      html += '<td class="' + (classes[i] || "") + '">' + cell + "</td>";
    });
    html += "</tr>";
  });
  html += "</tbody></table>";
  return html;
}

function drawCharts(fact, rows, cols, detailRows) {
  // График 1: фактически проведено по видам контроля
  const ctx1 = document.getElementById("chart-fact");
  if (factChart) factChart.destroy();
  if (fact.length && ctx1) {
    factChart = new Chart(ctx1, {
      type: "bar",
      data: {
        labels: fact.map(x => x[0]),
        datasets: [{
          data: fact.map(x => x[1]),
          backgroundColor: "#008C95",
          borderRadius: 4
        }]
      },
      options: {
        indexAxis: "y",
        responsive: true,
        maintainAspectRatio: false,
        plugins: { legend: { display: false } },
        scales: {
          x: { grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } },
          y: { grid: { display: false }, ticks: { color: "#00313C", autoSkip: false } }
        }
      }
    });
  }

  // График 2: по фамилиям — контроль и заключения, ВСЕ фамилии на оси
  const ctx2 = document.getElementById("chart-surnames");
  const wrap2 = document.getElementById("surn-chart-wrap");
  if (surnameChart) surnameChart.destroy();
  if (rows.length && ctx2 && wrap2) {
    const methodCols = cols.filter(c => c !== "ИТОГО" && c !== "Заключений");
    // высота графика подстраивается под число фамилий, чтобы подписи не пропадали
    wrap2.style.height = Math.max(260, rows.length * 40) + "px";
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
          x: {
            stacked: false, grid: { display: false },
            ticks: { color: "#00313C", autoSkip: false, maxRotation: 60, minRotation: 0 }
          },
          y: { stacked: false, grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } }
        }
      }
    });
  } else if (wrap2) {
    wrap2.style.height = "260px";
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
    if (totalBox) totalBox.innerHTML = "";
    if (wrapS) wrapS.style.height = "260px";
    if (surnBox) surnBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    return;
  }

  const total = perSurname.reduce((s, x) => s + x[1], 0);
  const leader = perSurname[0];
  if (totalBox) totalBox.innerHTML = "Итого за период: <b>" + fmt(total) + " чел·час</b> · лидер: <b>" +
    esc(leader[0]) + "</b> (" + fmt(leader[1]) + ")";

  // --- График по всем фамилиям: горизонтальные полосы, каждая фамилия видна ---
  // В Chart.js категории рисуются снизу вверх, поэтому сортируем по возрастанию —
  // лидер окажется сверху.
  const sortedAsc = perSurname.slice().sort((a, b) => a[1] - b[1]);
  const maxVal = sortedAsc[sortedAsc.length - 1][1];
  if (wrapS) wrapS.style.height = Math.max(280, sortedAsc.length * 36 + 60) + "px";
  if (ctxS) workoutSurnChart = new Chart(ctxS, {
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
      layout: { padding: { right: 44 } },
      plugins: { legend: { display: false } },
      scales: {
        x: { grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } },
        y: { grid: { display: false }, ticks: { color: "#00313C", autoSkip: false } }
      }
    },
    plugins: [barValuePlugin(true)]
  });

  // --- Общий график по методам: вертикальные столбцы ---
  const maxM = perMethod.length ? perMethod[0][1] : 0;
  if (ctxM) workoutMethChart = new Chart(ctxM, {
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
        x: { grid: { display: false }, ticks: { color: "#00313C", autoSkip: false, maxRotation: 45, minRotation: 0 } },
        y: { grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } }
      }
    },
    plugins: [barValuePlugin(false)]
  });

  // --- Таблица по фамилиям ---
  const body = perSurname.map(x => [esc(x[0]), fmt(x[1])]);
  body.push(["ВСЕГО", fmt(total)]);
  if (surnBox) surnBox.innerHTML = tableHTML(["Фамилия", "Выработка, чел·час"], body, ["name", "num"]);
}

// ---- Кнопки фильтра ----
function setRange(from, to) {
  document.getElementById("date-from").value = from;
  document.getElementById("date-to").value = to;
  document.getElementById("date-day").value = "";
  loadReport();
}

const r0 = monthRange();
document.getElementById("date-from").value = r0.from;
document.getElementById("date-to").value = r0.to;

document.getElementById("period-btn").addEventListener("click", loadReport);
document.getElementById("today-btn").addEventListener("click", () => setRange(iso(new Date()), iso(new Date())));
document.getElementById("yesterday-btn").addEventListener("click", () => setRange(shiftedDate(1), shiftedDate(1)));
document.getElementById("week-btn").addEventListener("click", () => { const r = weekRange(); setRange(r.from, r.to); });
document.getElementById("month-btn").addEventListener("click", () => { const r = monthRange(); setRange(r.from, r.to); });
document.getElementById("date-day").addEventListener("change", (e) => {
  if (e.target.value) setRange(e.target.value, e.target.value);
});

document.getElementById("refresh-btn").addEventListener("click", loadReport);
document.getElementById("download-btn").addEventListener("click", () => {
  window.open(DATA_DOWNLOAD_URL, "_blank");
});

renderTimePanel();
loadReport();
