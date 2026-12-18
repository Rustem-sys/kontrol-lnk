// Дашборд ЛНК: вход, таблицы, графики, фильтры, выработка в чел·час,
// сводная таблица с вводом фактических часов, процент выработки и итог по лаборатории.

// ===== Адреса данных: пробуются по очереди, пока один не ответит =====
const DATA_URLS = [
  "https://rustem-sys.github.io/kontrol-lnk/data.xlsx",
  "https://rustem-sys.github.io/data.xlsx",
  "https://raw.githubusercontent.com/rustem-sys/kontrol-lnk/main/data.xlsx"
];
let DATA_DOWNLOAD_URL = DATA_URLS[0];

const CODES_URLS = [
  "https://rustem-sys.github.io/kontrol-lnk/codes.json",
  "https://rustem-sys.github.io/codes.json",
  "https://raw.githubusercontent.com/rustem-sys/kontrol-lnk/main/codes.json"
];

const METHOD_ORDER = ["ВИК", "МПД", "РК", "УЗК", "УЗК стыков", "УЗТ",
                      "ПВК", "МПК", "СА", "ТВ", "МГ", "МИ", "МКК", "Заключений"];
const SHORT_NAMES = { "УЗК стыков": "УЗК ст.", "Заключений": "Закл." };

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

let LOGIN_NAME = "";
let factChart = null, surnameChart = null, workoutSurnChart = null,
    workoutMethChart = null, topChart = null;
let lastPivot = null;  // последняя сводка «фамилия × метод» для пересчёта

// ===== Вход: табельный номер + персональный код из codes.json =====
const LOGIN_KEY = "lnk_login_v1";

async function loadCodes() {
  let lastErr = null;
  for (const base of CODES_URLS) {
    const url = base + (base.indexOf("?") === -1 ? "?" : "&") + "t=" + Date.now();
    try {
      const resp = await fetch(url);
      if (!resp.ok) throw new Error("HTTP " + resp.status);
      return await resp.json();
    } catch (e) { lastErr = e; }
  }
  throw lastErr || new Error("Не удалось загрузить список кодов");
}

function enterReport(fio) {
  LOGIN_NAME = fio;
  document.getElementById("login-screen").style.display = "none";
  document.getElementById("report-screen").style.display = "block";
  document.getElementById("hello-name").textContent = "Здравствуйте, " + fio;
  const f = document.getElementById("date-from");
  const t = document.getElementById("date-to");
  if (!f.value || !t.value) {
    const r = monthRange();
    f.value = r.from;
    t.value = r.to;
  }
  loadReport();
}

async function tryLogin() {
  const tab = document.getElementById("tab-number").value.trim();
  const code = document.getElementById("code").value.trim();
  const msg = document.getElementById("login-msg");

  if (!tab || !code) {
    msg.textContent = "Введите табельный номер и код";
    return;
  }
  try {
    const codes = await loadCodes();
    const person = codes[tab];
    if (!person || String(person.code) !== code) {
      msg.textContent = "Неверный табельный номер или код";
      return;
    }
    try {
      sessionStorage.setItem(LOGIN_KEY, JSON.stringify({ tab: tab, fio: person.fio || tab }));
    } catch (e) { /* хранилище недоступно — просто не запоминаем */ }
    enterReport(person.fio || tab);
  } catch (e) {
    msg.textContent = "Ошибка: " + e.message;
  }
}

function doLogout() {
  try { sessionStorage.removeItem(LOGIN_KEY); } catch (e) {}
  location.reload();
}

document.getElementById("login-btn").addEventListener("click", tryLogin);
document.getElementById("code").addEventListener("keydown", e => {
  if (e.key === "Enter") tryLogin();
});
document.getElementById("tab-number").addEventListener("keydown", e => {
  if (e.key === "Enter") document.getElementById("code").focus();
});
document.getElementById("btn-logout").addEventListener("click", doLogout);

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

// ===== Сводная таблица: выработка по методам, факт-часы, процент =====
function summaryWorkout(pivotRows, methodCols) {
  return pivotRows.map(r => {
    const per = {};
    let total = 0;
    methodCols.forEach(m => {
      const spec = NORMS[m];
      const v = r[m];
      const w = (spec && typeof v === "number" && v > 0) ? v * spec[0] * spec[1] : 0;
      per[m] = w;
      total += w;
    });
    return { name: r["Фамилия"], per: per, total: total };
  }).sort((a, b) => (a.name < b.name ? -1 : 1));  // по алфавиту
}

// Число компактно: 2.18 -> "2,2"; 12 -> "12"
function fmt1(n) {
  if (!isFinite(n)) return "0";
  const v = Math.round(n * 10) / 10;
  return fmt(v);
}

function pctClass(p) {
  if (p >= 95) return "pct-good";
  if (p >= 70) return "pct-warn";
  return "pct-bad";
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

  // Столбцы методов, где хоть у кого-то есть работа, — остальные не показываем
  const active = methodCols.filter(m => summ.some(r => (r.per[m] || 0) > 0));

  let tNorm = 0, tFact = 0;
  summ.forEach(r => {
    const fact = hoursInPeriod(r.name, from, to);
    r.fact = fact;
    r.pct = fact > 0 ? (r.total / fact * 100) : null;
    tNorm += r.total;
    tFact += fact;
  });
  const tPct = tFact > 0 ? (tNorm / tFact * 100) : null;

  // Итог по лаборатории над таблицей
  let html = '<div class="lab-total">За период: <b>' + fmt(tNorm) + '</b> чел·часов · факт: <b>' +
    (tFact > 0 ? fmt(Math.round(tFact * 100) / 100) : "0") + '</b> ч · выработка лаборатории: <span class="lab-pct">' +
    (tPct !== null ? fmt(Math.round(tPct * 100) / 100) + "%" : "—") + '</span></div>';

  html += '<div class="tblwrap"><table class="report summary"><thead><tr><th class="left">Фамилия</th>';
  active.forEach(m => { html += '<th class="vt"><span>' + (SHORT_NAMES[m] || m) + '</span></th>'; });
  html += "<th>ИТОГО</th><th>Факт, ч</th><th>%</th></tr></thead><tbody>";

  summ.forEach(r => {
    html += '<tr><td class="left">' + r.name + "</td>";
    active.forEach(m => {
      html += '<td class="num">' + (r.per[m] > 0 ? fmt1(r.per[m]) : "—") + "</td>";
    });
    html += '<td class="num"><b>' + fmt(r.total) + "</b></td>";
    html += '<td><input type="number" min="0" step="0.1" class="hrs fact-input" data-name="' + r.name +
      '" value="' + (r.fact > 0 ? Math.round(r.fact * 100) / 100 : "") + '" placeholder="0"></td>';
    html += '<td class="num ' + (r.pct !== null ? pctClass(r.pct) : "") + '">' +
      (r.pct !== null ? fmt(Math.round(r.pct * 100) / 100) + "%" : "—") + "</td></tr>";
  });

  html += '<tr class="total"><td class="left">ВСЕГО</td>';
  active.forEach(m => {
    const s = summ.reduce((acc, r) => acc + (r.per[m] || 0), 0);
    html += '<td class="num">' + (s > 0 ? fmt1(s) : "—") + "</td>";
  });
  html += '<td class="num">' + fmt(tNorm) + "</td>";
  html += '<td class="num">' + (tFact > 0 ? fmt(Math.round(tFact * 100) / 100) : "—") + "</td>";
  html += '<td class="num ' + (tPct !== null ? pctClass(tPct) : "") + '">' +
    (tPct !== null ? fmt(Math.round(tPct * 100) / 100) + "%" : "—") + "</td></tr>";
  html += "</tbody></table></div>";
  box.innerHTML = html;

  box.querySelectorAll(".fact-input").forEach(inp => {
    inp.addEventListener("change", () => {
      setHoursForPeriod(inp.dataset.name, from, to, inp.value);
      rebuildSummary();
    });
  });
}

// ===== Топ-график под таблицей =====
// Если хоть у кого-то вписаны часы — показываем процент выработки (он и меняется
// сразу после вписывания). Если часов нет — чел·часы из данных.
function drawTopChart(summ) {
  const ctx = document.getElementById("chart-top");
  const wrap = document.getElementById("top-chart-wrap");
  const note = document.getElementById("top-note");
  if (!ctx || !wrap) return;
  if (topChart) topChart.destroy();
  if (!summ.length) {
    wrap.style.display = "none";
    if (note) note.textContent = "";
    return;
  }
  wrap.style.display = "";

  const anyHours = summ.some(r => r.fact > 0);
  const usePct = anyHours;
  const values = summ.map(r => usePct
    ? (r.pct !== null ? Math.round(r.pct * 10) / 10 : 0)
    : r.total);
  const names = summ.map(r => r.name);

  // лидер сверху: сортируем по возрастанию значений (первый окажется внизу оси)
  const pairs = names.map((n, i) => [n, values[i]]).sort((a, b) => a[1] - b[1]);
  const maxV = pairs[pairs.length - 1][1];

  if (note) {
    note.textContent = usePct
      ? "Процент выработки: чел·часы ÷ вписанные часы × 100. У кого часы не вписаны — 0%. Обновляется сразу после вписывания."
      : "Сейчас показаны чел·часы из данных. Как только впишете часы в таблицу выше, график переключится на процент выработки.";
  }

  wrap.style.height = Math.max(280, pairs.length * 32 + 60) + "px";
  topChart = new Chart(ctx, {
    type: "bar",
    data: {
      labels: pairs.map(p => p[0]),
      datasets: [{
        data: pairs.map(p => p[1]),
        backgroundColor: pairs.map(p => p[1] === maxV ? "#00313C" : "#77E2C3"),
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
    plugins: [barValuePlugin(true, usePct ? "%" : "")]
  });
}

// Пересчитать сводную таблицу и топ-график без перезагрузки данных
function rebuildSummary() {
  if (!lastPivot) return;
  const methodCols = lastPivot.cols.filter(c => c !== "ИТОГО");
  const summ = summaryWorkout(lastPivot.rows, methodCols);
  renderSummary(summ, methodCols);
  drawTopChart(summ);
}

// Плагин: подписывает значение у каждой полосы/столбца
function barValuePlugin(horizontal, suffix) {
  suffix = suffix || "";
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
          ctx.fillText(fmt(v) + suffix, bar.x + 6, bar.y);
        } else {
          ctx.textAlign = "center";
          ctx.textBaseline = "bottom";
          ctx.fillText(fmt(v) + suffix, bar.x, bar.y - 4);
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
  const factBox = document.getElementById("fact-box");
  const surnBox = document.getElementById("surnames-box");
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
      factBox.innerHTML = '<div class="tblwrap">' + tableHTML(["Вид контроля", "Проведено"],
        fact.map(([m, v]) => [m, fmt(v)]), ["left", "num"]) + "</div>";
    }

    // --- Таблица «По фамилиям» ---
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
      surnBox.innerHTML = '<div class="tblwrap">' + tableHTML(header, body,
        ["left"].concat(pivot.cols.map(() => "num"))) + "</div>";
    }

    drawCharts(fact, pivot.rows, pivot.cols, detailRows);
    rebuildSummary();
  } catch (e) {
    factBox.innerHTML = "";
    surnBox.innerHTML = '<div class="err">Ошибка загрузки: ' + e.message +
      '<br>Если вы только что заливали файлы — подождите пару минут, GitHub обновляет кеш.</div>';
    if (sumBox) sumBox.innerHTML = "";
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
          x: { grid: { color: "#DCE7E9" }, ticks: { color: "#00313C" } },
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
          y: { stacked: false, grid: { color: "#DCE7E9" }, ticks: { color: "#00313C" } }
        }
      }
    });
  } else {
    wrap2.style.height = "260px";
  }

  drawWorkout(rows);
}

function drawWorkout(pivotRows) {
  const totalBox = document.getElementById("hours-box");
  const ctxS = document.getElementById("chart-workout-surnames");
  const ctxM = document.getElementById("chart-workout-methods");
  const wrapS = document.getElementById("wrap-workout-surnames");

  if (workoutSurnChart) workoutSurnChart.destroy();
  if (workoutMethChart) workoutMethChart.destroy();

  const perSurname = workoutBySurname(pivotRows).sort((a, b) => b[1] - a[1]);
  const perMethod = workoutByMethod(pivotRows);

  if (perSurname.length === 0) {
    totalBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    wrapS.style.height = "260px";
    return;
  }

  const total = perSurname.reduce((s, x) => s + x[1], 0);
  const leader = perSurname[0];
  let html = '<div class="lab-total">Итого за период: <b>' + fmt(total) +
    '</b> чел·час · лидер: <b>' + leader[0] + "</b> (" + fmt(leader[1]) + ")</div>";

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
    plugins: [barValuePlugin(true, "")]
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
        y: { grid: { color: "#DCE7E9" }, ticks: { color: "#00313C" } }
      }
    },
    plugins: [barValuePlugin(false, "")]
  });

  const body = perSurname.map(x => [x[0], fmt(x[1])]);
  body.push(["ВСЕГО", fmt(total)]);
  html += '<div class="tblwrap">' + tableHTML(["Фамилия", "Выработка, чел·час"], body, ["left", "num"]) + "</div>";
  totalBox.innerHTML = html;
}

// ---- Кнопки фильтра ----
function setRange(from, to) {
  document.getElementById("date-from").value = from;
  document.getElementById("date-to").value = to;
  loadReport();
}

document.getElementById("btn-refresh").addEventListener("click", loadReport);
document.querySelectorAll("[data-quick]").forEach(btn => {
  btn.addEventListener("click", () => {
    const k = btn.dataset.quick;
    if (k === "today") setRange(iso(new Date()), iso(new Date()));
    else if (k === "yesterday") setRange(shiftedDate(1), shiftedDate(1));
    else if (k === "week") { const r = weekRange(); setRange(r.from, r.to); }
    else if (k === "month") { const r = monthRange(); setRange(r.from, r.to); }
  });
});
document.getElementById("btn-download").addEventListener("click", (e) => {
  e.preventDefault();
  window.open(DATA_DOWNLOAD_URL, "_blank");
});

// Автовход, если вход уже выполнен на этом устройстве
try {
  const saved = JSON.parse(sessionStorage.getItem(LOGIN_KEY) || "null");
  if (saved && saved.fio) enterReport(saved.fio);
} catch (e) { /* нет сохранённого входа — показываем экран входа */ }

loadTime();
