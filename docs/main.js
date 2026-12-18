// Дашборд: таблицы, графики, фильтр по датам, скачивание базы

const METHOD_ORDER = ["ВИК", "МПД", "РК", "УЗК", "УЗК стыков", "УЗТ",
                      "ПВК", "МПК", "СА", "ТВ", "МГ", "МИ", "МКК", "Заключений"];

// Нормы выработки и корректирующие коэффициенты (как в collect.py)
const NORMS = {
  "ВИК":        [0.10, 2.329],
  "ПВК":        [0.367, 2.329],
  "СА":         [0.03, 1.076],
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

let factChart = null, surnameChart = null;
let hoursSurnChart = null, hoursMethodChart = null;

function monthRange() {
  const d = new Date();
  const first = new Date(d.getFullYear(), d.getMonth(), 1);
  return { from: iso(first), to: iso(d) };
}
function weekRange() {
  const d = new Date();
  const day = (d.getDay() + 6) % 7; // понедельник = 0
  const monday = new Date(d.getFullYear(), d.getMonth(), d.getDate() - day);
  return { from: iso(monday), to: iso(d) };
}
function iso(d) {
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") +
         "-" + String(d.getDate()).padStart(2, "0");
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

    // --- Панель «Выработка в часах»: считаем сами за выбранный период ---
    let hoursData = [];
    let methodHours = [];
    if (rows.length) {
      hoursData = rows
        .map(r => {
          let s = 0;
          cols.forEach(c => {
            const n = NORMS[c.replace(" стыков", "")];
            if (n) s += (r[c] || 0) * n[0] * n[1];
          });
          return [r["Фамилия"], s];
        })
        .filter(x => x[1] > 0);
      hoursData.sort((a, b) => b[1] - a[1]);

      methodHours = cols
        .map(c => {
          const n = NORMS[c.replace(" стыков", "")];
          if (!n) return null;
          const total = rows.reduce((s, r) => s + (r[c] || 0) * n[0] * n[1], 0);
          return [c, total];
        })
        .filter(x => x && x[1] > 0);
      methodHours.sort((a, b) => b[1] - a[1]);
    }

    if (hoursData.length === 0) {
      hoursBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    } else {
      const total = hoursData.reduce((s, x) => s + x[1], 0);
      let html = tableHTML(["Фамилия", "Выработка, чел·час"],
        hoursData.map(([n, v]) => [n, fmt(v)]), ["name", "num"]);
      const sumRow = [["ВСЕГО", fmt(total)]];
      html += tableHTML(["", "Чел·час за период"], sumRow, ["", "num"]);
      hoursBox.innerHTML = html;
    }

    drawCharts(fact, rows, cols, hoursData, methodHours);
  } catch (e) {
    factBox.innerHTML = "";
    surnBox.innerHTML = "";
    hoursBox.innerHTML = '<div class="error">Ошибка загрузки: ' + e.message +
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

function drawCharts(fact, rows, cols, hoursData, methodHours) {
  // График 1: фактически проведено по видам контроля
  const ctx1 = document.getElementById("chart-fact");
  if (factChart) factChart.destroy();
  if (ctx1 && fact.length) {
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
  if (ctx2 && rows.length) {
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
          x: { stacked: false, grid: { display: false },
               ticks: { color: "#00313C", maxRotation: 60, minRotation: 45 } },
          y: { stacked: false, grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } }
        }
      }
    });
  }

  // График 3: выработка в часах — по ВСЕМ фамилиям
  const ctx3 = document.getElementById("chart-hours-surnames");
  if (hoursSurnChart) hoursSurnChart.destroy();
  if (ctx3 && hoursData && hoursData.length) {
    hoursSurnChart = new Chart(ctx3, {
      type: "bar",
      data: {
        labels: hoursData.map(x => x[0]),
        datasets: [{
          data: hoursData.map(x => x[1]),
          backgroundColor: "#77E2C3",
          borderRadius: 4
        }]
      },
      options: {
        responsive: true,
        plugins: { legend: { display: false } },
        scales: {
          x: { grid: { display: false },
               ticks: { color: "#00313C", maxRotation: 60, minRotation: 45,
                        autoSkip: false } },
          y: { grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } }
        }
      }
    });
  }

  // График 4: общий — суммарные чел·час по каждому методу контроля
  const ctx4 = document.getElementById("chart-hours-methods");
  if (hoursMethodChart) hoursMethodChart.destroy();
  if (ctx4 && methodHours && methodHours.length) {
    hoursMethodChart = new Chart(ctx4, {
      type: "bar",
      data: {
        labels: methodHours.map(x => x[0]),
        datasets: [{
          data: methodHours.map(x => x[1]),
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
}

// --- Выбор конкретного дня: подставляем его в период «С» и «По» и обновляем ---
function applyDay() {
  const v = document.getElementById("date-day").value;
  if (!v) return;
  document.getElementById("date-from").value = v;
  document.getElementById("date-to").value = v;
  loadReport();
}
document.getElementById("day-btn").addEventListener("click", applyDay);
document.getElementById("date-day").addEventListener("change", applyDay);
// Быстрые кнопки: сегодняшний и вчерашний день
document.getElementById("today-btn").addEventListener("click", () => {
  document.getElementById("date-day").value = iso(new Date());
  applyDay();
});
document.getElementById("yesterday-btn").addEventListener("click", () => {
  const d = new Date();
  d.setDate(d.getDate() - 1);
  document.getElementById("date-day").value = iso(d);
  applyDay();
});
// Кнопка «Неделя»: с понедельника текущей недели по сегодня
document.getElementById("week-btn").addEventListener("click", () => {
  const r = weekRange();
  document.getElementById("date-from").value = r.from;
  document.getElementById("date-to").value = r.to;
  document.getElementById("date-day").value = "";
  loadReport();
});
// Возврат к периоду «текущий месяц»
document.getElementById("month-btn").addEventListener("click", () => {
  const r = monthRange();
  document.getElementById("date-from").value = r.from;
  document.getElementById("date-to").value = r.to;
  document.getElementById("date-day").value = "";
  loadReport();
});

document.getElementById("refresh-btn").addEventListener("click", loadReport);
document.getElementById("download-btn").addEventListener("click", () => {
  window.open(DATA_DOWNLOAD_URL, "_blank");
});
