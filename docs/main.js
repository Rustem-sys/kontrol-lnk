// Дашборд: таблицы, графики, фильтр по датам и дням, выработка в часах

const METHOD_ORDER = ["ВИК", "МПД", "РК", "УЗК", "УЗК стыков", "УЗТ",
                      "ПВК", "МПК", "СА", "ТВ", "МГ", "МИ", "МКК", "Заключений"];

// Нормы выработки и корректирующие коэффициенты (как в collect.py)
const NORMS = {
  "ВИК":        [0.10, 2.329],
  "ПВК":        [0.367, 2.329],
  "СА":         [0.11, 1.076],
  "УЗК":        [0.65, 2.399],
  "УЗТ":        [0.020, 2.399],
  "МИ":         [1.02, 1.507],
  "ТВ":         [0.06, 1.076],
  "МГ":         [1.50, 1.076],
  "РК":         [1.00, 2.399],
  "МПК":        [0.33, 2.189],
  "МПД":        [0.33, 2.189],
  "МКК":        [4.00, 1.076],
  "Заключений": [0.33, 1.100]
};

// Палитра СИБУР (из брендбука) для графиков
const SIBUR_COLORS = ["#008C95", "#77E2C3", "#E64B38", "#008DFC", "#FCC217",
                      "#00313C", "#FC786E", "#2E3187", "#00B4A0", "#5BC0DE"];

// Подписи значений прямо на столбцах/полосах
const valueLabels = {
  id: "valueLabels",
  afterDatasetsDraw(chart) {
    const ctx = chart.ctx;
    chart.data.datasets.forEach((ds, di) => {
      const meta = chart.getDatasetMeta(di);
      if (meta.hidden) return;
      meta.data.forEach((bar, i) => {
        const v = ds.data[i];
        if (v == null || isNaN(v) || v <= 0) return;
        ctx.save();
        ctx.fillStyle = "#00313C";
        ctx.font = "600 12px 'PT Sans', Arial, sans-serif";
        const txt = Number(v).toLocaleString("ru-RU", { maximumFractionDigits: 2 });
        if (chart.options.indexAxis === "y") {
          ctx.textAlign = "left";
          ctx.textBaseline = "middle";
          ctx.fillText(txt, bar.x + 6, bar.y);
        } else {
          ctx.textAlign = "center";
          ctx.textBaseline = "bottom";
          ctx.fillText(txt, bar.x, bar.y - 4);
        }
        ctx.restore();
      });
    });
  }
};

let factChart = null, surnameChart = null, workoutSurnameChart = null, workoutMethodChart = null;

function monthRange() {
  const d = new Date();
  const first = new Date(d.getFullYear(), d.getMonth(), 1);
  return { from: iso(first), to: iso(d) };
}
function iso(d) {
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") +
         "-" + String(d.getDate()).padStart(2, "0");
}

async function loadReport() {
  const factBox = document.getElementById("fact-table-box");
  const surnBox = document.getElementById("surname-table-box");
  const workoutBox = document.getElementById("workout-table-box");
  factBox.innerHTML = '<div class="loading">Загружаю данные…</div>';
  surnBox.innerHTML = "";
  workoutBox.innerHTML = "";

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

    // --- Выработка в часах: всегда считаем сами из детальных записей ---
    let hoursData = [];
    if (rows.length) {
      hoursData = rows
        .map(r => {
          let s = 0;
          cols.forEach(c => {
            if (c === "ИТОГО") return;
            const n = NORMS[c.replace(" стыков", "")];
            if (n) s += (r[c] || 0) * n[0] * n[1];
          });
          return [r["Фамилия"], s];
        })
        .filter(x => x[1] > 0);
      hoursData.sort((a, b) => b[1] - a[1]); // по убыванию: сверху лидеры
    }

    if (hoursData.length === 0) {
      document.getElementById("workout-total").textContent = "";
      workoutBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    } else {
      const total = hoursData.reduce((s, x) => s + x[1], 0);
      document.getElementById("workout-total").innerHTML =
        'Итого за период: <b>' + fmt(total) + '</b> чел·час' +
        ' &nbsp;·&nbsp; лидер: <b>' + hoursData[0][0] + '</b> (' + fmt(hoursData[0][1]) + ')';
      workoutBox.innerHTML = tableHTML(["Фамилия", "Выработка, чел·час"],
        hoursData.map(([n, v]) => [n, fmt(v)]), ["name", "num"]);
    }

    drawCharts(fact, rows, cols, hoursData);
  } catch (e) {
    factBox.innerHTML = "";
    surnBox.innerHTML = "";
    workoutBox.innerHTML = '<div class="error">Ошибка загрузки: ' + e.message +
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

function drawCharts(fact, rows, cols, hoursData) {
  // График 1: фактически проведено по видам контроля (горизонтальные полосы)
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
        layout: { padding: { right: 44 } },
        plugins: { legend: { display: false } },
        scales: {
          x: { grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } },
          y: { grid: { display: false }, ticks: { color: "#00313C" } }
        }
      },
      plugins: [valueLabels]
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

  // График 3: выработка по фамилиям — ГОРИЗОНТАЛЬНЫЕ полосы, лидер сверху
  const ctx3 = document.getElementById("chart-workout-surnames");
  if (workoutSurnameChart) workoutSurnameChart.destroy();
  if (hoursData.length) {
    const asc = hoursData.slice().reverse(); // Chart.js рисует снизу вверх
    const max = asc[asc.length - 1][1];
    workoutSurnameChart = new Chart(ctx3, {
      type: "bar",
      data: {
        labels: asc.map(x => x[0]),
        datasets: [{
          data: asc.map(x => x[1]),
          backgroundColor: asc.map(x => x[1] === max ? "#008C95" : "#77E2C3"),
          borderRadius: 4,
          maxBarThickness: 30
        }]
      },
      options: {
        indexAxis: "y",
        responsive: true,
        layout: { padding: { right: 56 } },
        plugins: { legend: { display: false } },
        scales: {
          x: { beginAtZero: true, grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } },
          y: { grid: { display: false }, ticks: { color: "#00313C", font: { weight: "600" } } }
        }
      },
      plugins: [valueLabels]
    });
  }

  // График 4: общий по методам — ВЕРТИКАЛЬНЫЕ столбцы
  const ctx4 = document.getElementById("chart-workout-methods");
  if (workoutMethodChart) workoutMethodChart.destroy();
  if (hoursData.length) {
    // чел·час по каждому методу, суммарно по всем людям
    const byMethod = [];
    cols.forEach(c => {
      if (c === "ИТОГО") return;
      const n = NORMS[c.replace(" стыков", "")];
      if (!n) return;
      const sum = rows.reduce((s, r) => s + (r[c] || 0) * n[0] * n[1], 0);
      if (sum > 0) byMethod.push([c, sum]);
    });
    byMethod.sort((a, b) => b[1] - a[1]); // самый трудоёмкий слева
    if (byMethod.length) {
      workoutMethodChart = new Chart(ctx4, {
        type: "bar",
        data: {
          labels: byMethod.map(x => x[0]),
          datasets: [{
            data: byMethod.map(x => x[1]),
            backgroundColor: "#008C95",
            borderRadius: 4,
            maxBarThickness: 48
          }]
        },
        options: {
          responsive: true,
          layout: { padding: { top: 24 } },
          plugins: { legend: { display: false } },
          scales: {
            x: { grid: { display: false }, ticks: { color: "#00313C", font: { weight: "600" } } },
            y: { beginAtZero: true, grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } }
          }
        },
        plugins: [valueLabels]
      });
    }
  }
}

// --- Быстрые кнопки периода ---
function setPeriod(from, to) {
  document.getElementById("date-from").value = from;
  document.getElementById("date-to").value = to;
  document.getElementById("date-day").value = "";
  loadReport();
}
function applyDay() {
  const v = document.getElementById("date-day").value;
  if (!v) return;
  setPeriod(v, v);
}
document.getElementById("period-btn").addEventListener("click", loadReport);
document.getElementById("day-btn").addEventListener("click", applyDay);
document.getElementById("date-day").addEventListener("change", applyDay);
document.getElementById("today-btn").addEventListener("click", () => {
  const t = iso(new Date());
  document.getElementById("date-day").value = t;
  applyDay();
});
document.getElementById("yesterday-btn").addEventListener("click", () => {
  const d = new Date();
  d.setDate(d.getDate() - 1);
  const t = iso(d);
  document.getElementById("date-day").value = t;
  applyDay();
});
document.getElementById("week-btn").addEventListener("click", () => {
  const d = new Date();
  const monday = new Date(d);
  monday.setDate(d.getDate() - ((d.getDay() + 6) % 7)); // понедельник текущей недели
  setPeriod(iso(monday), iso(d));
});
document.getElementById("month-btn").addEventListener("click", () => {
  const r = monthRange();
  setPeriod(r.from, r.to);
});

document.getElementById("download-btn").addEventListener("click", () => {
  window.open(DATA_DOWNLOAD_URL, "_blank");
});
