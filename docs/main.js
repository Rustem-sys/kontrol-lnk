// Дашборд: таблицы, графики, фильтр по датам и дням, выработка в часах,
// внесение фактического времени (только в памяти страницы, без сохранения)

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

// ---- Внесённое время: живёт только в памяти открытой страницы ----
// Никаких серверов и баз: закрыли приложение — список очистился.
let timeEntries = [];      // {date: "ГГГГ-ММ-ДД", surname: "...", hours: число}
let currentPivotRows = []; // последняя сводка по фамилиям за выбранный период

const SURNAME_LIST = [
  "Салахов", "Абдуллин", "Арифуллин", "Аскаров", "Ахметзянова",
  "Евстафьев", "Зарипова", "Зименкова", "Калачев", "Кедров",
  "Косенков", "Мазитов", "Миронов", "Мухамедзянова", "Петров",
  "Сафин", "Степанов", "Хадеева", "Хаметсафина", "Шустов"
];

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
function ruDate(isoStr) {
  if (!isoStr) return "";
  const p = isoStr.split("-");
  return p[2] + "." + p[1] + "." + p[0];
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

async function loadReport() {
  const factBox = document.getElementById("fact-table-box");
  const surnBox = document.getElementById("surname-table-box");
  factBox.innerHTML = '<div class="loading">Загружаю данные…</div>';
  surnBox.innerHTML = "";

  const from = document.getElementById("date-from").value;
  const to = document.getElementById("date-to").value;

  try {
    const wb = await fetchWorkbook(DATA_URL);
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
    const { rows, cols } = pivotBySurname(detailRows, METHOD_ORDER);
    if (rows.length === 0) {
      surnBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    } else {
      const header = ["Фамилия"].concat(cols);
      const body = rows.map(r => header.map(h => {
        const v = r[h];
        return (typeof v === "number" && h !== "Фамилия") ? fmt(v) : v;
      }));
      surnBox.innerHTML = tableHTML(header, body, ["name"].concat(cols.map(() => "num")));
    }

    currentPivotRows = rows;
    drawCharts(fact, rows, cols, detailRows);
    renderTimeBox();
    renderPercentTable();
    renderMethTimeTable();
  } catch (e) {
    factBox.innerHTML = "";
    surnBox.innerHTML = '<div class="error">Ошибка загрузки: ' + e.message +
      '<br>Если вы только что заливали файлы — подождите пару минут, GitHub обновляет кеш.</div>';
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

// ================= ВНЕСЕНИЕ ФАКТИЧЕСКОГО ВРЕМЕНИ =================

function currentPeriod() {
  return {
    from: document.getElementById("date-from").value,
    to: document.getElementById("date-to").value
  };
}

function inPeriod(dateStr, from, to) {
  return dateStr >= from && dateStr <= to;
}

function renderTimeBox() {
  const box = document.getElementById("time-box");
  if (!box) return;
  let html = "";

  html += '<div style="display:flex;flex-wrap:wrap;gap:10px;align-items:flex-end;margin:10px 0;">';
  html += '<label style="display:flex;flex-direction:column;font-size:13px;color:#00313C;">Дата' +
          '<input type="date" id="time-date" value="' + iso(new Date()) + '" ' +
          'style="padding:6px;border:1px solid #c9d6d8;border-radius:6px;font-size:14px;"></label>';
  html += '<label style="display:flex;flex-direction:column;font-size:13px;color:#00313C;">Фамилия' +
          '<select id="time-surname" style="padding:6px;border:1px solid #c9d6d8;border-radius:6px;font-size:14px;">' +
          SURNAME_LIST.map(s => '<option>' + s + "</option>").join("") + "</select></label>";
  html += '<label style="display:flex;flex-direction:column;font-size:13px;color:#00313C;">Часов' +
          '<input type="number" id="time-hours" step="0.5" min="0" placeholder="например 8" ' +
          'style="padding:6px;border:1px solid #c9d6d8;border-radius:6px;font-size:14px;width:110px;"></label>';
  html += '<button id="time-add-btn" style="padding:8px 16px;background:#008C95;color:#fff;border:none;' +
          'border-radius:6px;font-size:14px;cursor:pointer;">Добавить</button>';
  if (timeEntries.length) {
    html += '<button id="time-clear-btn" style="padding:8px 12px;background:#fff;color:#E64B38;' +
            'border:1px solid #E64B38;border-radius:6px;font-size:13px;cursor:pointer;">Очистить всё</button>';
  }
  html += "</div>";

  if (timeEntries.length === 0) {
    html += '<div class="empty">Внесённых часов пока нет. Записи живут до закрытия приложения — в базу они не сохраняются.</div>';
  } else {
    const per = currentPeriod();
    const rows = timeEntries.map((t, i) =>
      '<span style="display:inline-flex;align-items:center;gap:6px;background:' +
      (inPeriod(t.date, per.from, per.to) ? "#E4F4F2" : "#F0F0F0") +
      ';border-radius:14px;padding:3px 10px;font-size:13px;color:#00313C;margin:2px;">' +
      ruDate(t.date) + " · " + t.surname.replace(/</g, "&lt;") + " · " + fmt(t.hours) + " ч" +
      '<button data-idx="' + i + '" class="time-del" title="Удалить" ' +
      'style="border:none;background:none;color:#E64B38;cursor:pointer;font-size:14px;line-height:1;">×</button></span>'
    ).join("");
    html += '<div style="margin:6px 0;">' + rows + "</div>";
  }
  box.innerHTML = html;

  const addBtn = document.getElementById("time-add-btn");
  if (addBtn) addBtn.addEventListener("click", addTimeEntry);
  const clrBtn = document.getElementById("time-clear-btn");
  if (clrBtn) clrBtn.addEventListener("click", () => { timeEntries = []; renderTimeBox(); renderPercentTable(); });
  box.querySelectorAll(".time-del").forEach(b => b.addEventListener("click", () => {
    timeEntries.splice(parseInt(b.dataset.idx, 10), 1);
    renderTimeBox();
    renderPercentTable();
  }));
}

function addTimeEntry() {
  const d = document.getElementById("time-date").value;
  const s = document.getElementById("time-surname").value;
  const raw = document.getElementById("time-hours").value;
  const h = parseFloat(String(raw).replace(",", "."));
  if (!d || !s || !(h > 0)) {
    alert("Заполните дату, фамилию и часы (больше нуля).");
    return;
  }
  timeEntries.push({ date: d, surname: s, hours: h });
  renderTimeBox();
  renderPercentTable();
}

function hoursBySurnameInPeriod(from, to) {
  const acc = {};
  timeEntries.forEach(t => {
    if (!inPeriod(t.date, from, to)) return;
    acc[t.surname] = (acc[t.surname] || 0) + t.hours;
  });
  return acc;
}

function renderPercentTable() {
  const box = document.getElementById("percent-table-box");
  if (!box) return;
  const per = currentPeriod();
  const normMap = {};
  workoutBySurname(currentPivotRows).forEach(([name, v]) => { normMap[name] = v; });
  const factMap = hoursBySurnameInPeriod(per.from, per.to);

  const names = [];
  Object.keys(normMap).forEach(n => { if (names.indexOf(n) < 0) names.push(n); });
  Object.keys(factMap).forEach(n => { if (names.indexOf(n) < 0) names.push(n); });

  if (names.length === 0) {
    box.innerHTML = '<div class="empty">За выбранный период нет ни нормы, ни внесённых часов.</div>';
    return;
  }

  names.sort((a, b) => (normMap[b] || 0) - (normMap[a] || 0));

  let totalNorm = 0, totalFact = 0;
  const body = names.map(n => {
    const nv = normMap[n] || 0;
    const fv = factMap[n] || 0;
    totalNorm += nv;
    totalFact += fv;
    const pct = fv > 0 ? (nv / fv * 100) : null;
    return [n, nv ? fmt(nv) : "—", fv ? fmt(fv) : "—", pct === null ? "—" : fmt(pct) + " %"];
  });
  const totalPct = totalFact > 0 ? fmt(totalNorm / totalFact * 100) + " %" : "—";
  body.push(["ВСЕГО", totalNorm ? fmt(totalNorm) : "—", totalFact ? fmt(totalFact) : "—", totalPct]);

  box.innerHTML =
    '<div style="font-size:13px;color:#555;margin-bottom:6px;">' +
    "Норма — за период с " + ruDate(per.from) + " по " + ruDate(per.to) +
    " (считается из базы). Факт — часы, внесённые на этой странице за тот же период." +
    "</div>" + tableHTML(["Фамилия", "Норма, чел·час", "Факт, часы", "Выработка, %"],
                         body, ["name", "num", "num", "num"]);
}

// ================= НОРМА ВРЕМЕНИ ПО МЕТОДАМ =================

function renderMethTimeTable() {
  const box = document.getElementById("meth-time-table-box");
  if (!box) return;

  const colsSet = {};
  currentPivotRows.forEach(r => {
    Object.keys(r).forEach(key => {
      if (key !== "Фамилия" && NORMS[key] && typeof r[key] === "number" && r[key] > 0) {
        colsSet[key] = true;
      }
    });
  });
  const cols = METHOD_ORDER.filter(m => colsSet[m]);
  Object.keys(colsSet).forEach(m => { if (cols.indexOf(m) < 0) cols.push(m); });

  if (!currentPivotRows.length || cols.length === 0) {
    box.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    return;
  }

  const header = ["Фамилия"].concat(cols).concat(["ИТОГО"]);
  const rowsOut = [];
  let grandTotal = 0;
  currentPivotRows.forEach(r => {
    const name = r["Фамилия"];
    if (!name) return;
    let rowTotal = 0;
    const line = cols.map(m => {
      const v = r[m];
      if (!(typeof v === "number") || !(v > 0)) return 0;
      const x = v * NORMS[m][0] * NORMS[m][1];
      rowTotal += x;
      return x;
    });
    grandTotal += rowTotal;
    rowsOut.push([name].concat(line.map(x => fmt(x))).concat([fmt(rowTotal)]));
  });
  rowsOut.push(["ВСЕГО"].concat(cols.map(() => "—")).concat([fmt(grandTotal)]));

  const classes = ["name"].concat(cols.map(() => "num")).concat(["num"]);
  box.innerHTML = tableHTML(header, rowsOut, classes);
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

  // --- График по всем фамилиям: горизонтальные полосы, каждая фамилия видна ---
  // В Chart.js категории рисуются снизу вверх, поэтому сортируем по возрастанию —
  // лидер окажется сверху.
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

  // --- Общий график по методам: вертикальные столбцы ---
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

  // --- Таблица по фамилиям ---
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
