// Дашборд: таблицы, графики, фильтр по датам и дням,
// сводная таблица (методы × фамилии) с вводом фактических часов и процентом выработки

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

// Адреса data.xlsx: приложение пробует их по очереди, пока не найдёт живой файл.
// Если ваш файл лежит в другом месте — впишите его адрес первой строкой этого списка.
const DATA_URLS = [
  "https://rustem-sys.github.io/kontrol-lnk/data.xlsx",
  "https://rustem-sys.github.io/data.xlsx",
  "https://raw.githubusercontent.com/rustem-sys/kontrol-lnk/main/data.xlsx",
  "data.xlsx"
];
let DATA_DOWNLOAD_URL = DATA_URLS[0];

// Записи фактически отработанного времени: хранятся только на устройстве,
// кто внёс — у того и остались; у других ничего не меняется
const REC_KEY = "lnk_time_records";

function getRecords() {
  try { return JSON.parse(localStorage.getItem(REC_KEY) || "[]"); }
  catch (e) { return []; }
}
function setRecords(arr) { localStorage.setItem(REC_KEY, JSON.stringify(arr)); }
function hoursFor(name, from, to) {
  return getRecords()
    .filter(r => r.name === name && (!from || r.date >= from) && (!to || r.date <= to))
    .reduce((s, r) => s + (+r.hours || 0), 0);
}

let factChart = null, surnameChart = null, workoutSurnChart = null, workoutMethChart = null, summaryChart = null;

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
function iso(d) {
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") +
         "-" + String(d.getDate()).padStart(2, "0");
}

function fmt(v) {
  if (typeof v !== "number") return v;
  const r = Math.round(v * 100) / 100;
  return r.toLocaleString("ru-RU", { maximumFractionDigits: 2 });
}

// ---- Работа с книгой xlsx ----

async function fetchWorkbook() {
  let lastErr = null;
  for (const url of DATA_URLS) {
    try {
      const res = await fetch(url, { cache: "no-store" });
      if (!res.ok) throw new Error("код " + res.status);
      const buf = await res.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array", cellDates: true });
      DATA_DOWNLOAD_URL = url;
      return wb;
    } catch (e) { lastErr = e; }
  }
  throw lastErr || new Error("не удалось скачать data.xlsx");
}

// Приводим значение ячейки к строке YYYY-MM-DD
function normDate(v) {
  if (v == null) return "";
  if (Object.prototype.toString.call(v) === "[object Date]" && !isNaN(v)) return iso(v);
  if (typeof v === "number") {
    const d = new Date(Math.round((v - 25569) * 86400000));
    return iso(d);
  }
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/);
  if (m) return m[3] + "-" + m[2].padStart(2, "0") + "-" + m[1].padStart(2, "0");
  return s.slice(0, 10);
}

// Находим в строке первый столбец, имя которого содержит одно из ключевых слов
function pickCol(row, keywords) {
  const keys = Object.keys(row || {});
  for (const k of keywords) {
    const f = keys.find(x => x.toLowerCase().includes(k));
    if (f) return f;
  }
  return null;
}

function filterByPeriod(rows, from, to) {
  if (!rows.length) return [];
  const dCol = pickCol(rows[0], ["дата"]);
  if (!dCol) return rows;
  return rows.filter(r => {
    const d = normDate(r[dCol]);
    if (!d) return false;
    return (!from || d >= from) && (!to || d <= to);
  });
}

// Итог «Проведено фактически» по видам контроля
function factByMethod(rows) {
  if (!rows.length) return [];
  const mCol = pickCol(rows[0], ["метод контроля", "метод", "вид контроля", "вид"]);
  const out = {};
  if (mCol) {
    rows.forEach(r => {
      if (r[mCol] == null) return;
      const s = String(r[mCol]).trim();
      if (!s) return;
      out[s] = (out[s] || 0) + 1;
    });
  }
  const zCol = pickCol(rows[0], ["заключени"]);
  if (zCol) {
    let z = 0;
    rows.forEach(r => { if (r[zCol] != null && String(r[zCol]).trim() !== "") z++; });
    if (z) out["Заключений"] = (out["Заключений"] || 0) + z;
  }
  const res = [];
  METHOD_ORDER.forEach(m => {
    if (out[m] != null) { res.push([m, out[m]]); delete out[m]; }
  });
  Object.keys(out).forEach(m => { if (out[m]) res.push([m, out[m]]); });
  return res;
}

// Сводка по фамилиям: строки — фамилии (по алфавиту), столбцы — методы контроля
function pivotBySurname(rows, order) {
  if (!rows.length) return { rows: [], cols: [] };
  const sCol = pickCol(rows[0], ["фамилия", "фио", "сотрудник"]) || Object.keys(rows[0])[0];
  const mCol = pickCol(rows[0], ["метод контроля", "метод", "вид контроля", "вид"]);
  const colsSet = {};
  const acc = {};
  rows.forEach(r => {
    const name = (sCol && r[sCol] != null) ? String(r[sCol]).trim() : "";
    const m = (mCol && r[mCol] != null) ? String(r[mCol]).trim() : "";
    if (!name || !m) return;
    if (!acc[name]) acc[name] = {};
    acc[name][m] = (acc[name][m] || 0) + 1;
    colsSet[m] = true;
  });
  let cols = order.filter(m => colsSet[m]);
  Object.keys(colsSet).forEach(m => { if (cols.indexOf(m) < 0) cols.push(m); });
  const list = Object.keys(acc)
    .sort((a, b) => a.localeCompare(b, "ru"))
    .map(name => {
      const row = { "Фамилия": name };
      let itog = 0;
      cols.forEach(m => {
        const v = acc[name][m] || 0;
        row[m] = v;
        itog += v;
      });
      row["ИТОГО"] = itog;
      return row;
    });
  return { rows: list, cols: cols };
}

// ---- Загрузка отчёта ----

async function loadReport() {
  const factBox = document.getElementById("fact-table-box");
  const surnBox = document.getElementById("surname-table-box");
  factBox.innerHTML = '<div class="loading">Загружаю данные…</div>';
  surnBox.innerHTML = "";

  const from = document.getElementById("date-from").value;
  const to = document.getElementById("date-to").value;

  try {
    const wb = await fetchWorkbook();
    const factRows = filterByPeriod(wb["Факт детально"] || [], from, to);
    const detailRows = filterByPeriod(wb["Детально"] || [], from, to);

    // --- Таблица «Проведено фактически» ---
    const fact = factByMethod(factRows);
    if (fact.length === 0) {
      factBox.innerHTML = '<div class="empty">За выбранный период данных нет. Нажмите «Обновить» позже — возможно, воркфлоу ещё не отработал.</div>';
    } else {
      factBox.innerHTML = tableHTML(["Вид контроля", "Проведено"],
        fact.map(x => [x[0], fmt(x[1])]), ["method", "num"]);
    }

    // --- Таблица «По фамилиям» ---
    const piv = pivotBySurname(detailRows, METHOD_ORDER);
    if (piv.rows.length === 0) {
      surnBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    } else {
      const header = ["Фамилия"].concat(piv.cols, ["ИТОГО"]);
      const body = piv.rows.map(r => header.map(h => {
        const v = r[h];
        return (typeof v === "number" && h !== "Фамилия") ? fmt(v) : v;
      }));
      surnBox.innerHTML = tableHTML(header, body, ["name"].concat(piv.cols.map(() => "num"), ["total"]));
    }

    drawCharts(fact, piv.rows, piv.cols, detailRows);
    drawSummary(piv.rows, piv.cols, from, to);
  } catch (e) {
    factBox.innerHTML = "";
    surnBox.innerHTML = '<div class="error">Ошибка загрузки: ' + e.message +
      '<br>Если вы только что заливали файлы — подождите пару минут, GitHub обновляет кеш.</div>';
  }
}

function tableHTML(header, body, classes) {
  let html = '<div class="table-scroll"><table class="report"><thead><tr>';
  header.forEach((h, i) => { html += '<th class="' + (classes[i] || "") + '">' + h + "</th>"; });
  html += "</tr></thead><tbody>";
  body.forEach(row => {
    html += "<tr>";
    row.forEach((cell, i) => { html += '<td class="' + (classes[i] || "") + '">' + cell + "</td>"; });
    html += "</tr>";
  });
  html += "</tbody></table></div>";
  return html;
}

function drawCharts(fact, rows, cols, detailRows) {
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
  if (rows.length) {
    const methodCols = cols.filter(c => c !== "ИТОГО" && c !== "Заключений");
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
          x: { stacked: false, grid: { display: false },
               ticks: { color: "#00313C", autoSkip: false, maxRotation: 60, minRotation: 0 } },
          y: { stacked: false, grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } }
        }
      }
    });
  } else {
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
    totalBox.innerHTML = "";
    wrapS.style.height = "260px";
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
      layout: { padding: { right: 44 } },
      plugins: { legend: { display: false } },
      scales: {
        x: { grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } },
        y: { grid: { display: false }, ticks: { color: "#00313C", autoSkip: false } }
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

  const body = perSurname.map(x => [x[0], fmt(x[1])]);
  body.push(["ВСЕГО", fmt(total)]);
  surnBox.innerHTML = tableHTML(["Фамилия", "Выработка, чел·час"], body, ["name", "num"]);
}

// ---- Выработка в чел·час ----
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
  return Object.keys(acc).map(m => [m, Math.round(acc[m] * 100) / 100])
    .sort((a, b) => b[1] - a[1]);
}

// ---- Сводная таблица: методы × фамилии + часы + процент + топ-график ----
function drawSummary(pivotRows, cols, from, to) {
  const box = document.getElementById("summary-table-box");
  const wrap = document.getElementById("wrap-summary");
  const ctx = document.getElementById("chart-summary");
  const today = iso(new Date());

  if (summaryChart) { summaryChart.destroy(); summaryChart = null; }

  if (!pivotRows.length) {
    box.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    wrap.style.height = "260px";
    return;
  }

  const methodCols = cols.filter(c => c !== "ИТОГО");

  const calc = pivotRows.map(r => {
    const name = r["Фамилия"];
    const per = {};
    let total = 0;
    methodCols.forEach(c => {
      const spec = NORMS[c];
      const v = r[c];
      const h = (spec && typeof v === "number" && v > 0) ? v * spec[0] * spec[1] : 0;
      if (h > 0) per[c] = h;
      total += h;
    });
    total = Math.round(total * 100) / 100;
    return { name: name, per: per, total: total, hours: hoursFor(name, from, to) };
  });

  // Таблица: фамилия | методы (чел·час) | ИТОГО | факт часы (ввод) | процент
  let html = '<div class="table-scroll"><table class="report summary"><thead><tr><th>Фамилия</th>';
  methodCols.forEach(c => { html += '<th class="num">' + c + '</th>'; });
  html += '<th class="num total">ИТОГО</th><th class="num hours-col">Факт, часы</th>' +
          '<th class="num total">Выработка, %</th></tr></thead><tbody>';
  calc.forEach(r => {
    html += '<tr><td class="name">' + r.name + '</td>';
    methodCols.forEach(c => {
      const h = r.per[c];
      html += '<td class="num">' + (h ? fmt(h) : "") + '</td>';
    });
    html += '<td class="num total"><b>' + fmt(r.total) + '</b></td>';
    html += '<td class="num hours-col"><input type="number" step="0.25" min="0" class="hours-input" ' +
            'data-name="' + r.name + '" value="' + (r.hours > 0 ? r.hours : "") + '" placeholder="0"></td>';
    html += '<td class="num total pct-cell">' +
            (r.hours > 0 ? fmt(r.total / r.hours * 100) + "%" : "—") + '</td></tr>';
  });
  const grandTotal = calc.reduce((s, r) => s + r.total, 0);
  const grandHours = calc.reduce((s, r) => s + r.hours, 0);
  html += '<tr class="grand"><td class="name">ВСЕГО</td>';
  methodCols.forEach(c => {
    const s = calc.reduce((x, r) => x + (r.per[c] || 0), 0);
    html += '<td class="num">' + (s ? fmt(s) : "") + '</td>';
  });
  html += '<td class="num total"><b>' + fmt(grandTotal) + '</b></td>' +
          '<td class="num hours-col"><b>' + (grandHours ? fmt(grandHours) : "—") + '</b></td>' +
          '<td class="num total"><b>' + (grandHours ? fmt(grandTotal / grandHours * 100) + "%" : "—") + '</b></td></tr>';
  html += '</tbody></table></div>';
  box.innerHTML = html;

  // Ввод часов прямо в таблице: запись сохраняется на устройстве, пересчёт сразу
  box.querySelectorAll(".hours-input").forEach(inp => {
    inp.addEventListener("change", function () {
      const name = inp.getAttribute("data-name");
      let v = parseFloat(String(inp.value).replace(",", "."));
      if (isNaN(v) || v < 0) v = 0;
      let recs = getRecords();
      recs = recs.filter(r => !(r.name === name && r.date >= from && r.date <= to));
      if (v > 0) {
        const day = (today >= from && today <= to) ? today : to;
        recs.push({ name: name, date: day, hours: v });
      }
      setRecords(recs);
      drawSummary(pivotRows, cols, from, to);
    });
  });

  // Топ-график: все фамилии, фактическая выработка (чел·час), лидер сверху
  const sortedAsc = calc.slice().sort((a, b) => a.total - b.total);
  const maxVal = sortedAsc.length ? sortedAsc[sortedAsc.length - 1].total : 0;
  wrap.style.height = Math.max(280, sortedAsc.length * 36 + 60) + "px";
  summaryChart = new Chart(ctx, {
    type: "bar",
    data: {
      labels: sortedAsc.map(x => x.name),
      datasets: [{
        data: sortedAsc.map(x => x.total),
        backgroundColor: sortedAsc.map(x => x.total === maxVal ? "#00313C" : "#77E2C3"),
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
}

// ---- Кнопки фильтра ----
function setRange(from, to) {
  document.getElementById("date-from").value = from;
  document.getElementById("date-to").value = to;
  document.getElementById("date-day").value = "";
  loadReport();
}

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

// Стартовые даты: текущий месяц
(function init() {
  const r = monthRange();
  document.getElementById("date-from").value = r.from;
  document.getElementById("date-to").value = r.to;
  loadReport();
})();
