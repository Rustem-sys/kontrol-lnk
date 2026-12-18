// Дашборд: таблицы, графики, фильтр по датам, скачивание базы

const METHOD_ORDER = ["ВИК", "МПД", "РК", "УЗК", "УЗК стыков", "УЗТ",
                      "ПВК", "МПК", "МИ", "МКК", "СА", "ТВ", "МГ", "Заключений"];

// Нормы: метод -> [норма чел*час на 1 измерение, итоговый корректирующий коэффициент]
const NORMS = {
  "УЗТ":        [0.020, 2.399],
  "ПВК":        [0.367, 2.329],
  "СА":         [0.03,  1.076],
  "УЗК":        [0.65,  2.399],
  "УЗК стыков": [0.65,  2.399],
  "МИ":         [1.02,  1.507],
  "ТВ":         [0.06,  1.076],
  "МГ":         [1.50,  1.076],
  "РК":         [1.00,  2.399],
  "ВИК":        [0.10,  2.329],
  "МПК":        [0.33,  2.189],
  "МПД":        [0.33,  2.189],
  "МКК":        [4.00,  1.076]
};

// Палитра СИБУР (из брендбука) для графиков
const SIBUR_COLORS = ["#008C95", "#77E2C3", "#E64B38", "#008DFC", "#FCC217",
                      "#00313C", "#FC786E", "#2E3187", "#00B4A0", "#5BC0DE"];

let factChart = null, surnameChart = null;
let workoutMethodChart = null, workoutSurnameChart = null;

function pad2(n) { return String(n).padStart(2, "0"); }
function iso(d) {
  return d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
}
function monthRange() {
  const d = new Date();
  const first = new Date(d.getFullYear(), d.getMonth(), 1);
  return { from: iso(first), to: iso(d) };
}

function setRange(kind) {
  const d = new Date();
  let from, to;
  if (kind === "today") {
    from = to = iso(d);
  } else if (kind === "yesterday") {
    const y = new Date(d); y.setDate(d.getDate() - 1);
    from = to = iso(y);
  } else if (kind === "week") {
    const shift = (d.getDay() + 6) % 7; // 0 = понедельник
    const mon = new Date(d); mon.setDate(d.getDate() - shift);
    from = iso(mon); to = iso(d);
  } else { // month
    const first = new Date(d.getFullYear(), d.getMonth(), 1);
    from = iso(first); to = iso(d);
  }
  document.getElementById("date-from").value = from;
  document.getElementById("date-to").value = to;
  const dayInput = document.getElementById("date-day");
  if (dayInput) dayInput.value = "";
  loadReport();
}

async function loadReport() {
  const factBox = document.getElementById("fact-table-box");
  const surnBox = document.getElementById("surname-table-box");
  const workBox = document.getElementById("workout-table-box");
  factBox.innerHTML = '<div class="loading">Загружаю данные…</div>';
  surnBox.innerHTML = "";
  workBox.innerHTML = "";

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

    // --- Выработка в часах ---
    const methodCols = cols.filter(c => c !== "ИТОГО" && c !== "Заключений" && NORMS[c]);
    const wRows = rows.map(r => {
      let h = 0;
      methodCols.forEach(c => { h += (r[c] || 0) * NORMS[c][0] * NORMS[c][1]; });
      return { name: r["Фамилия"], hours: Math.round(h * 100) / 100 };
    }).filter(r => r.hours > 0).sort((a, b) => b.hours - a.hours);

    const wMethod = methodCols.map(c => {
      const s = rows.reduce((acc, r) => acc + (r[c] || 0) * NORMS[c][0] * NORMS[c][1], 0);
      return [c, Math.round(s * 100) / 100];
    }).filter(x => x[1] > 0).sort((a, b) => b[1] - a[1]);

    const total = Math.round(wRows.reduce((s, r) => s + r.hours, 0) * 100) / 100;
    const totalBox = document.getElementById("workout-total");
    if (totalBox) {
      totalBox.textContent = wRows.length
        ? "Итого за период: " + fmt(total) + " чел·час"
        : "";
    }

    if (wRows.length === 0) {
      workBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    } else {
      workBox.innerHTML = tableHTML(["Фамилия", "Выработка, чел·час"],
        wRows.map(r => [r.name, fmt(r.hours)]).concat([["ВСЕГО", fmt(total)]]),
        ["name", "num"]);
    }

    drawCharts(fact, rows, cols);
    drawWorkoutCharts(wMethod, wRows);
  } catch (e) {
    factBox.innerHTML = "";
    surnBox.innerHTML = '<div class="error">Ошибка загрузки: ' + e.message +
      '<br>Если вы только что заливали файлы — подождите пару минут, GitHub обновляет кеш.</div>';
    workBox.innerHTML = "";
    if (workoutMethodChart) { workoutMethodChart.destroy(); workoutMethodChart = null; }
    if (workoutSurnameChart) { workoutSurnameChart.destroy(); workoutSurnameChart = null; }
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

function drawWorkoutCharts(wMethod, wRows) {
  // График 3: общий по всем — чел*час по каждому методу контроля
  const ctxM = document.getElementById("chart-workout-methods");
  if (workoutMethodChart) workoutMethodChart.destroy();
  if (wMethod.length) {
    workoutMethodChart = new Chart(ctxM, {
      type: "bar",
      data: {
        labels: wMethod.map(x => x[0]),
        datasets: [{
          data: wMethod.map(x => x[1]),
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

  // График 4: по всем фамилиям — выработка каждого, сверху лидеры
  const ctxS = document.getElementById("chart-workout-surnames");
  if (workoutSurnameChart) workoutSurnameChart.destroy();
  if (wRows.length) {
    workoutSurnameChart = new Chart(ctxS, {
      type: "bar",
      data: {
        labels: wRows.map(r => r.name),
        datasets: [{
          label: "чел·час",
          data: wRows.map(r => r.hours),
          backgroundColor: "#77E2C3",
          borderRadius: 4
        }]
      },
      options: {
        responsive: true,
        plugins: { legend: { display: false } },
        scales: {
          x: {
            grid: { display: false },
            ticks: { color: "#00313C", autoSkip: false, maxRotation: 60, minRotation: 45 }
          },
          y: { grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" } }
        }
      }
    });
  }
}

document.getElementById("period-btn").addEventListener("click", loadReport);
document.querySelectorAll("[data-range]").forEach(btn => {
  btn.addEventListener("click", () => setRange(btn.dataset.range));
});
const dayInput = document.getElementById("date-day");
if (dayInput) {
  dayInput.addEventListener("change", e => {
    const v = e.target.value;
    if (!v) return;
    document.getElementById("date-from").value = v;
    document.getElementById("date-to").value = v;
    loadReport();
  });
}
document.getElementById("download-btn").addEventListener("click", () => {
  window.open(DATA_DOWNLOAD_URL, "_blank");
});
