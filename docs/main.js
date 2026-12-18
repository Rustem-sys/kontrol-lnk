// Дашборд ЛНК: таблицы, графики, фильтры, выработка в чел·час,
// сводная таблица с вводом фактических часов и процентом выработки.

// ===== Адреса данных: пробуются по очереди, пока один не ответит =====
const DATA_URLS = [
  "https://rustem-sys.github.io/kontrol-lnk/data.xlsx",
  "https://rustem-sys.github.io/data.xlsx",
  "https://raw.githubusercontent.com/rustem-sys/kontrol-lnk/main/data.xlsx"
];
let DATA_DOWNLOAD_URL = DATA_URLS[0];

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

let factChart = null, surnameChart = null, workoutSurnChart = null,
    workoutMethChart = null, topChart = null;

let allSurnames = [];  // фамилии из данных — для выпадающего списка в форме
let lastPivot = null;  // последняя сводка «фамилия × метод» для пересчёта

// ===== Часы: хранение на устройстве (localStorage) =====
const TIME_KEY = "lnk_time_entries_v1";
let timeEntries = [];  // { name, date: "YYYY-MM-DD", hours }

function loadTime() {
  try {
    timeEntries = JSON.parse(localStorage.getItem(TIME_KEY)) || [];
  } catch (e) {
    timeEntries = [];
  }
  if (!Array.isArray(timeEntries)) timeEntries = [];
}
function saveTime() {
  try {
    localStorage.setItem(TIME_KEY, JSON.stringify(timeEntries));
  } catch (e) { /* хранилище недоступно — работаем без сохранения */ }
}

// Сумма внесённых часов фамилии внутри выбранного периода
function hoursInPeriod(name, from, to) {
  return timeEntries
    .filter(e => e.name === name)
    .filter(e => (!from || e.date >= from) && (!to || e.date <= to))
    .reduce((s, e) => s + (Number(e.hours) || 0), 0);
}

// Вписать часы в таблице: записи фамилии внутри периода заменяются одной
// записью на дату «по». Если период — один день, это обычная правка за день.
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

// ===== Панель внесения времени (форма + плашки записей) =====
function renderTimeBox() {
  const box = document.getElementById("time-box");
  if (!box) return;
  const today = iso(new Date());
  const from = document.getElementById("date-from").value;
  const to = document.getElementById("date-to").value;

  let html = '<div class="time-form">';
  html += '<label>дата <input type="date" id="time-date" value="' + today + '"></label>';
  html += '<label>сотрудник <select id="time-name">' +
    (allSurnames.length
      ? allSurnames.map(n => "<option>" + n + "</option>").join("")
      : '<option value="">— данные ещё грузятся…</option>') +
    '</select></label>';
  html += '<label>часов <input type="number" id="time-hours" min="0" step="0.1" placeholder="8"></label>';
  html += '<button class="btn primary" id="time-add">Добавить</button>';
  html += '<button class="btn ghost" id="time-clear">Очистить всё</button>';
  html += '</div>';

  const sorted = timeEntries.slice().sort((a, b) => (a.date < b.date ? 1 : -1));
  if (sorted.length) {
    html += '<div class="chips">' + sorted.map(e => {
      const inP = (!from || e.date >= from) && (!to || e.date <= to);
      return '<span class="chip' + (inP ? "" : " out") + '">' + e.date + " · " +
        e.name + " · " + e.hours + ' ч<span class="x" title="Удалить">×</span></span>';
    }).join("") + '</div>';
  } else {
    html += '<p class="footer-note">Записей пока нет — внесите первые часы в форме выше или прямо в таблице ниже.</p>';
  }
  html += '<p class="footer-note">Часы хранятся на этом устройстве (кеш браузера) — у каждого сотрудника свой набор, у других ничего не меняется. Повторная запись за тот же день заменяет прежнюю. Если вписать часы в таблице за период из нескольких дней, они сохранятся на дату «по».</p>';
  box.innerHTML = html;

  document.getElementById("time-add").addEventListener("click", addTimeFromForm);
  document.getElementById("time-clear").addEventListener("click", () => {
    timeEntries = [];
    saveTime();
    renderTimeBox();
    rebuildSummary();
  });
  box.querySelectorAll(".chip .x").forEach(x => x.addEventListener("click", ev => {
    const chip = ev.target.closest(".chip");
    const idx = Array.prototype.indexOf.call(box.querySelectorAll(".chip"), chip);
    const entry = timeEntries.slice().sort((a, b) => (a.date < b.date ? 1 : -1))[idx];
    timeEntries = timeEntries.filter(e => e !== entry);
    saveTime();
    renderTimeBox();
    rebuildSummary();
  }));
}

function addTimeFromForm() {
  const d = document.getElementById("time-date").value;
  const n = document.getElementById("time-name").value;
  const h = parseFloat(String(document.getElementById("time-hours").value).replace(",", "."));
  if (!d || !n || isNaN(h) || h <= 0) return;
  timeEntries = timeEntries.filter(e => !(e.name === n && e.date === d));
  timeEntries.push({ name: n, date: d, hours: h });
  saveTime();
  document.getElementById("time-hours").value = "";
  renderTimeBox();
  rebuildSummary();
}

// ===== Сводная таблица: выработка по методам, факт-часы, процент =====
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
  }).sort((a, b) => (a.name < b.name ? -1 : 1));  // по алфавиту
}

function renderSummary(summ, methodCols) {
  const box = document.getElementById("summary-box");
  if (!box) return;
  const from = document.getElementById("date-from").value;
  const to = document.getElementById("date-to").value;

  if (!summ.length) {
    box.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    return;
  }

  let html = '<table class="report summary"><thead><tr><th class="name">Фамилия</th>';
  methodCols.forEach(m => { html += "<th>" + m + "</th>"; });
  html += "<th>ИТОГО, чел·час</th><th>Факт, часы</th><th>Выработка, %</th></tr></thead><tbody>";

  let tNorm = 0, tFact = 0;
  summ.forEach(r => {
    const fact = hoursInPeriod(r.name, from, to);
    const pct = fact > 0 ? (r.total / fact * 100) : null;
    tNorm += r.total;
    tFact += fact;
    html += '<tr><td class="name">' + r.name + "</td>";
    methodCols.forEach(m => { html += "<td>" + (r.per[m] > 0 ? fmt(r.per[m]) : "—") + "</td>"; });
    html += "<td><b>" + fmt(r.total) + "</b></td>";
    html += '<td><input type="number" min="0" step="0.1" class="fact-input" data-name="' + r.name +
      '" value="' + (fact > 0 ? Math.round(fact * 100) / 100 : "") + '" placeholder="0"></td>';
    html += "<td>" + (pct !== null ? fmt(pct) + "%" : "—") + "</td></tr>";
  });

  const tPct = tFact > 0 ? (tNorm / tFact * 100) : null;
  html += '<tr class="total"><td class="name">ВСЕГО</td>';
  methodCols.forEach(m => {
    const s = summ.reduce((acc, r) => acc + (r.per[m] || 0), 0);
    html += "<td>" + (s > 0 ? fmt(s) : "—") + "</td>";
  });
  html += "<td>" + fmt(tNorm) + "</td><td>" + (tFact > 0 ? fmt(tFact) : "—") + "</td><td>" +
    (tPct !== null ? fmt(tPct) + "%" : "—") + "</td></tr>";
  html += "</tbody></table>";
  box.innerHTML = html;

  box.querySelectorAll(".fact-input").forEach(inp => {
    inp.addEventListener("change", () => {
      setHoursForPeriod(inp.dataset.name, from, to, inp.value);
      rebuildSummary();
    });
  });
}

// ===== Топ-график: все фамилии по итоговой выработке, лидер сверху =====
function drawTopChart(summ) {
  const ctx = document.getElementById("chart-top");
  const wrap = document.getElementById("top-chart-wrap");
  if (!ctx || !wrap) return;
  if (topChart) topChart.destroy();
  if (!summ.length) { wrap.style.display = "none"; return; }
  wrap.style.display = "";

  const sorted = summ.slice().sort((a, b) => a.total - b.total); // лидер окажется сверху
  const maxV = sorted[sorted.length - 1].total;
  wrap.style.height = Math.max(280, sorted.length * 36 + 60) + "px";
  topChart = new Chart(ctx, {
    type: "bar",
    data: {
      labels: sorted.map(r => r.name),
      datasets: [{
        data: sorted.map(r => r.total),
        backgroundColor: sorted.map(r => r.total === maxV ? "#00313C" : "#77E2C3"),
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

// Пересчитать сводную таблицу и топ-график без перезагрузки данных
function rebuildSummary() {
  if (!lastPivot) return;
  const methodCols = lastPivot.cols.filter(c => c !== "ИТОГО");
  const summ = summaryWorkout(lastPivot.rows, methodCols);
  renderSummary(summ, methodCols);
  drawTopChart(summ);
  renderTimeBox();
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

// ---- Расчёт выработки в чел·час ----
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

// Пробует адреса по очереди, пока один не ответит
async function loadWorkbookAny() {
  let lastErr = null;
  for (const url of DATA_URLS) {
    try {
      const wb = await fetchWorkbook(url);
      DATA_DOWNLOAD_URL = url;
      return wb;
    } catch (e) {
      lastErr = e;
    }
  }
  throw lastErr || new Error("Файл данных недоступен");
}

async function loadReport() {
  const factBox = document.getElementById("fact-table-box");
  const surnBox = document.getElementById("surname-table-box");
  const sumBox = document.getElementById("summary-box");
  factBox.innerHTML = '<div class="loading">Загружаю данные…</div>';
  surnBox.innerHTML = "";
  if (sumBox) sumBox.innerHTML = '<div class="loading">Загружаю данные…</div>';

  const from = document.getElementById("date-from").value;
  const to = document.getElementById("date-to").value;

  try {
    const wb = await loadWorkbookAny();
    const factRows = filterByPeriod(wb["Факт детально"] || [], from, to);
    const detailRows = filterByPeriod(wb["Детально"] || [], from, to);

    // --- Таблица «Проведено фактически» ---
    const fact = factByMethod(factRows);
    if (fact.length === 0) {
      factBox.innerHTML = '<div class="empty">За выбранный период данных нет. Нажмите «Обновить» позже — возможно, воркфлоу ещё не отработал.</div>';
    } else {
      factBox.innerHTML = tableHTML(["Вид контроля", "Проведено"],
        fact.map(([m, v]) => [m, fmt(v)]), ["method", "num"]);
    }

    // --- Таблица «По фамилиям» ---
    const pivot = pivotBySurname(detailRows, METHOD_ORDER);
    lastPivot = pivot;
    allSurnames = pivot.rows.map(r => r["Фамилия"]);
    if (pivot.rows.length === 0) {
      surnBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    } else {
      const header = ["Фамилия"].concat(pivot.cols);
      const body = pivot.rows.map(r => header.map(h => {
        const v = r[h];
        return (typeof v === "number" && h !== "Фамилия") ? fmt(v) : v;
      }));
      surnBox.innerHTML = tableHTML(header, body, ["name"].concat(pivot.cols.map(() => "num")));
    }

    drawCharts(fact, pivot.rows, pivot.cols, detailRows);
    rebuildSummary();
  } catch (e) {
    factBox.innerHTML = "";
    surnBox.innerHTML = '<div class="error">Ошибка загрузки: ' + e.message +
      '<br>Если вы только что заливали файлы — подождите пару минут, GitHub обновляет кеш.</div>';
    if (sumBox) sumBox.innerHTML = "";
    allSurnames = [];
    renderTimeBox();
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
  if (fact.length) {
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
          x: {
            stacked: false, grid: { display: false },
            ticks: { color: "#00313C", autoSkip: false, maxRotation: 60, minRotation: 0 }
          },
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

loadTime();
renderTimeBox();
