// Дашборд: таблицы, графики, фильтр по датам/дню/периоду,
// выработка в часах (норма x коэффициент), скачивание базы

const METHOD_ORDER = ["ВИК", "МПД", "РК", "УЗК", "УЗК стыков", "УЗТ",
                      "ПВК", "МПК", "МИ", "МКК", "СА", "ТВ", "МГ", "Заключений"];

// Норма времени на проведение измерения 1 специалистом ЭКСПЕРТНО (чел*час)
// и итоговый корректирующий коэффициент — на 1 ед. контроля
const NORMS = {
  "УЗТ":         { norm: 0.020, k: 2.399 },
  "ПВК":         { norm: 0.367, k: 2.329 },
  "СА":          { norm: 0.03,  k: 1.076 },
  "УЗК":         { norm: 0.65,  k: 2.399 },
  "УЗК стыков":  { norm: 0.65,  k: 2.399 },
  "МИ":          { norm: 1.02,  k: 1.507 },
  "ТВ":          { norm: 0.06,  k: 1.076 },
  "МГ":          { norm: 1.50,  k: 1.076 },
  "РК":          { norm: 1.00,  k: 2.399 },
  "ВИК":         { norm: 0.10,  k: 2.329 },
  "МПК":         { norm: 0.33,  k: 2.189 },
  "МПД":         { norm: 0.33,  k: 2.189 },
  "МКК":         { norm: 4.00,  k: 1.076 },
  "Заключений":  { norm: 0.33,  k: 1.100 }
};

// Палитра СИБУР (из брендбука) для графиков
const SIBUR_COLORS = ["#008C95", "#77E2C3", "#E64B38", "#008DFC", "#FCC217",
                      "#00313C", "#FC786E", "#2E3187", "#00B4A0", "#5BC0DE"];

let factChart = null, surnameChart = null, hoursChart = null;

function monthRange() {
  const d = new Date();
  const first = new Date(d.getFullYear(), d.getMonth(), 1);
  return { from: iso(first), to: iso(d) };
}
function weekRange() {
  const d = new Date();
  const day = (d.getDay() + 6) % 7; // 0 = понедельник
  const monday = new Date(d.getFullYear(), d.getMonth(), d.getDate() - day);
  return { from: iso(monday), to: iso(d) };
}
function iso(d) {
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") +
         "-" + String(d.getDate()).padStart(2, "0");
}
function setRange(from, to) {
  document.getElementById("date-from").value = from;
  document.getElementById("date-to").value = to;
  document.getElementById("date-day").value = "";
  loadReport();
}

async function loadReport() {
  const factBox = document.getElementById("fact-table-box");
  const surnBox = document.getElementById("surname-table-box");
  const hoursBox = document.getElementById("hours-table-box");
  factBox.innerHTML = '<div class="loading">Загружаю данные…</div>';
  surnBox.innerHTML = "";
  hoursBox.innerHTML = "";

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

    drawCharts(fact, rows, cols);
    drawHours(detailRows);
  } catch (e) {
    factBox.innerHTML = "";
    surnBox.innerHTML = '<div class="error">Ошибка загрузки: ' + e.message +
      '<br>Если вы только что заливали файлы — подождите пару минут, GitHub обновляет кеш.</div>';
    hoursBox.innerHTML = "";
  }
}

// --- Выработка в часах: количество x норма x коэффициент, по всем методам ---
function computeHours(detailRows) {
  const agg = {};
  detailRows.forEach(r => {
    const name = r["Фамилия"];
    if (!name) return; // записи без фамилии (заключения «на всех») не приписываем никому
    const n = NORMS[r["Вид контроля"]];
    if (!n) return;
    const h = (Number(r["Количество"]) || 0) * n.norm * n.k;
    agg[name] = (agg[name] || 0) + h;
  });
  return Object.entries(agg).sort((a, b) => b[1] - a[1]);
}

// Общая выработка по методам контроля — суммарно по всем сотрудникам
function computeHoursByMethod(detailRows) {
  const agg = {};
  detailRows.forEach(r => {
    const m = r["Вид контроля"];
    if (!m) return;
    const n = NORMS[m];
    if (!n) return;
    const h = (Number(r["Количество"]) || 0) * n.norm * n.k;
    agg[m] = (agg[m] || 0) + h;
  });
  return Object.entries(agg).sort((a, b) => b[1] - a[1]);
}

function drawHours(detailRows) {
  const ctx = document.getElementById("chart-hours");
  const box = document.getElementById("hours-table-box");
  if (hoursChart) hoursChart.destroy();
  const byMethod = computeHoursByMethod(detailRows);
  const hrs = computeHours(detailRows);
  if (hrs.length === 0) {
    box.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    return;
  }
  // Общий график для всех: суммарная выработка по методам контроля,
  // без разбивки по фамилиям
  hoursChart = new Chart(ctx, {
    type: "bar",
    data: {
      labels: byMethod.map(x => x[0]),
      datasets: [{
        label: "чел·час",
        data: byMethod.map(x => x[1]),
        backgroundColor: "#77E2C3",
        borderRadius: 4
      }]
    },
    options: {
      indexAxis: "y",
      responsive: true,
      plugins: { legend: { display: false } },
      scales: {
        x: { grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } },
        y: { grid: { display: false }, ticks: { color: "#00313C" } }
      }
    }
  });
  // Таблица остаётся пофамильной — с общим итогом по всем
  const total = hrs.reduce((s, x) => s + x[1], 0);
  const body = hrs.map(x => [x[0], fmt(x[1])]);
  body.push(["ВСЕГО", fmt(total)]);
  box.innerHTML = tableHTML(["Фамилия", "Выработка, чел·час"], body, ["name", "num"]);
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

function drawCharts(fact, rows, cols) {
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
        plugins: { legend: { display: false } },
        scales: {
          x: { grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } },
          y: { grid: { display: false }, ticks: { color: "#00313C" } }
        }
      }
    });
  }

  // График 2: по фамилиям — контроль и заключения отдельными цветами
  const ctx2 = document.getElementById("chart-surnames");
  if (surnameChart) surnameChart.destroy();
  if (rows.length) {
    const methodCols = cols.filter(c => c !== "ИТОГО" && c !== "Заключений");
    surnameChart = new Chart(ctx2, {
      type: "bar",
      data: {
        labels: rows.map(r => r["Фамилия"]),
        datasets: [
          {
            label: "Контроль",
            data: rows.map(r => methodCols.reduce((s, c) => s + r[c], 0)),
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
        plugins: { legend: { labels: { color: "#00313C" } } },
        scales: {
          x: { stacked: false, grid: { display: false }, ticks: { color: "#00313C" } },
          y: { stacked: false, grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } }
        }
      }
    });
  }
}

// --- Кнопки фильтра ---
document.getElementById("refresh-btn").addEventListener("click", loadReport);
document.getElementById("period-btn").addEventListener("click", loadReport);
document.getElementById("date-day").addEventListener("change", e => {
  if (!e.target.value) return;
  setRange(e.target.value, e.target.value); // конкретный день = С и По одной датой
});
document.getElementById("btn-today").addEventListener("click", () => {
  const t = iso(new Date());
  setRange(t, t);
});
document.getElementById("btn-yesterday").addEventListener("click", () => {
  const d = new Date(); d.setDate(d.getDate() - 1);
  const y = iso(d);
  setRange(y, y);
});
document.getElementById("btn-week").addEventListener("click", () => {
  const r = weekRange(); // с понедельника текущей недели
  setRange(r.from, r.to);
});
document.getElementById("btn-month").addEventListener("click", () => {
  const r = monthRange(); // с начала текущего месяца
  setRange(r.from, r.to);
});

document.getElementById("download-btn").addEventListener("click", () => {
  window.open(DATA_DOWNLOAD_URL, "_blank");
});
