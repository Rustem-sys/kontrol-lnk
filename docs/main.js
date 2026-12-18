// Дашборд: таблицы, графики, фильтр по датам, скачивание базы

const METHOD_ORDER = ["ВИК", "МПД", "РК", "УЗК", "УЗК стыков", "УЗТ",
                      "ПВК", "МПК", "СА", "ТВ", "МГ", "МИ", "МКК", "Заключений"];

// Палитра СИБУР (из брендбука) для графиков
const SIBUR_COLORS = ["#008C95", "#77E2C3", "#E64B38", "#008DFC", "#FCC217",
                      "#00313C", "#FC786E", "#2E3187", "#00B4A0", "#5BC0DE"];

// Нормы времени (чел*час на 1 измерение) и корректирующие коэффициенты
const NORMS = {
  "УЗТ":        { norm: 0.020, coef: 2.399 },
  "ПВК":        { norm: 0.367, coef: 2.329 },
  "СА":         { norm: 0.03,  coef: 1.076 },
  "УЗК":        { norm: 0.65,  coef: 2.399 },
  "УЗК стыков": { norm: 0.65,  coef: 2.399 },
  "МИ":         { norm: 1.02,  coef: 1.507 },
  "ТВ":         { norm: 0.06,  coef: 1.076 },
  "МГ":         { norm: 1.50,  coef: 1.076 },
  "РК":         { norm: 1.00,  coef: 2.399 },
  "ВИК":        { norm: 0.10,  coef: 2.329 },
  "МПК":        { norm: 0.33,  coef: 2.189 },
  "МПД":        { norm: 0.33,  coef: 2.189 },
  "МПК и МПД":  { norm: 0.33,  coef: 2.189 },
  "МКК":        { norm: 4.00,  coef: 1.076 },
  "Заключений": { norm: 0.33,  coef: 1.100 }
};

let factChart = null, surnameChart = null;
let workoutSurnChart = null, workoutMethodChart = null;

function monthRange() {
  const d = new Date();
  const first = new Date(d.getFullYear(), d.getMonth(), 1);
  return { from: iso(first), to: iso(d) };
}
function weekRange() {
  const d = new Date();
  const day = d.getDay() === 0 ? 7 : d.getDay(); // Пн = 1 ... Вс = 7
  const monday = new Date(d.getFullYear(), d.getMonth(), d.getDate() - day + 1);
  return { from: iso(monday), to: iso(d) };
}
function iso(d) {
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") +
         "-" + String(d.getDate()).padStart(2, "0");
}

// Выработка: количество объектов контроля x норма x коэффициент, по всем методам
function computeWorkout(rows, cols) {
  const methodCols = cols.filter(c => c !== "Фамилия" && c !== "ИТОГО" && c !== "Заключений");
  const per = rows.map(r => {
    let total = 0;
    const byMethod = {};
    methodCols.forEach(c => {
      const q = (typeof r[c] === "number") ? r[c] : 0;
      if (!q) return;
      const n = NORMS[c];
      if (n) {
        const h = q * n.norm * n.coef;
        byMethod[c] = h;
        total += h;
      }
    });
    return { name: r["Фамилия"], total: total, byMethod: byMethod };
  });
  per.sort((a, b) => b.total - a.total);
  return { per: per, methodCols: methodCols };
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
      workoutBox.innerHTML = '<div class="empty">За выбранный период данных нет.</div>';
    } else {
      const header = ["Фамилия"].concat(cols);
      const body = rows.map(r => header.map(h => {
        const v = r[h];
        return (typeof v === "number" && h !== "Фамилия") ? fmt(v) : v;
      }));
      surnBox.innerHTML = tableHTML(header, body, ["name"].concat(cols.map(() => "num")));
    }

    // --- Выработка в часах ---
    if (rows.length > 0) {
      const w = computeWorkout(rows, cols);
      const grand = w.per.reduce((s, p) => s + p.total, 0);
      document.getElementById("workout-total").textContent =
        "Итого за период: " + fmt(grand) + " чел·час";

      workoutBox.innerHTML = tableHTML(
        ["Фамилия", "Выработка, чел·час"],
        w.per.map(p => [p.name, fmt(p.total)])
          .concat([["ВСЕГО", fmt(grand)]]),
        ["name", "num"]);

      drawCharts(fact, rows, cols, w);
    } else {
      document.getElementById("workout-total").textContent = "";
      if (factChart) { factChart.destroy(); factChart = null; }
      if (surnameChart) { surnameChart.destroy(); surnameChart = null; }
      if (workoutSurnChart) { workoutSurnChart.destroy(); workoutSurnChart = null; }
      if (workoutMethodChart) { workoutMethodChart.destroy(); workoutMethodChart = null; }
    }
  } catch (e) {
    factBox.innerHTML = "";
    surnBox.innerHTML = '<div class="error">Ошибка загрузки: ' + e.message +
      '<br>Если вы только что заливали файлы — подождите пару минут, GitHub обновляет кеш.</div>';
    workoutBox.innerHTML = "";
    document.getElementById("workout-total").textContent = "";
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

function drawCharts(fact, rows, cols, w) {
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

  // График 3: выработка по фамилиям — ГОРИЗОНТАЛЬНЫЕ полосы (лидеры сверху)
  const ctx3 = document.getElementById("chart-workout-surnames");
  if (workoutSurnChart) workoutSurnChart.destroy();
  if (w && w.per.length) {
    workoutSurnChart = new Chart(ctx3, {
      type: "bar",
      data: {
        labels: w.per.map(p => p.name),
        datasets: [{
          label: "Выработка, чел·час",
          data: w.per.map(p => p.total),
          backgroundColor: "#00B4A0",
          borderRadius: 4
        }]
      },
      options: {
        indexAxis: "y",
        responsive: true,
        plugins: {
          legend: { display: false },
          tooltip: { callbacks: { label: c => fmt(c.parsed.x) + " чел·час" } }
        },
        scales: {
          x: { grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" }, title: { display: true, text: "чел·час", color: "#5A6A70" } },
          y: { grid: { display: false }, ticks: { color: "#00313C" } }
        }
      }
    });
  }

  // График 4: общий по всем — методы ВЕРТИКАЛЬНЫМИ столбцами (сверху самый трудоёмкий)
  const ctx4 = document.getElementById("chart-workout-methods");
  if (workoutMethodChart) workoutMethodChart.destroy();
  if (w && w.methodCols.length) {
    const methodTotals = w.methodCols
      .map(c => ({ m: c, h: w.per.reduce((s, p) => s + (p.byMethod[c] || 0), 0) }))
      .filter(x => x.h > 0)
      .sort((a, b) => b.h - a.h);
    if (methodTotals.length) {
      workoutMethodChart = new Chart(ctx4, {
        type: "bar",
        data: {
          labels: methodTotals.map(x => x.m),
          datasets: [{
            label: "чел·час по методу",
            data: methodTotals.map(x => x.h),
            backgroundColor: "#77E2C3",
            borderRadius: 4
          }]
        },
        options: {
          responsive: true,
          plugins: {
            legend: { display: false },
            tooltip: { callbacks: { label: c => fmt(c.parsed.y) + " чел·час" } }
          },
          scales: {
            x: { grid: { display: false }, ticks: { color: "#00313C" } },
            y: { grid: { color: "#E6EEEF" }, ticks: { color: "#00313C" }, title: { display: true, text: "чел·час", color: "#5A6A70" } }
          }
        }
      });
    }
  }
}

document.getElementById("refresh-btn").addEventListener("click", loadReport);
document.getElementById("show-period-btn").addEventListener("click", loadReport);

// Поле «День»: выбрать дату — дашборд перестраивается на этот день
document.getElementById("date-day").addEventListener("change", () => {
  const day = document.getElementById("date-day").value;
  if (day) {
    document.getElementById("date-from").value = day;
    document.getElementById("date-to").value = day;
    loadReport();
  }
});

// Кнопка «Сегодня»
document.getElementById("btn-today").addEventListener("click", () => {
  const t = iso(new Date());
  document.getElementById("date-from").value = t;
  document.getElementById("date-to").value = t;
  document.getElementById("date-day").value = t;
  loadReport();
});

// Кнопка «Вчера»
document.getElementById("btn-yesterday").addEventListener("click", () => {
  const d = new Date();
  d.setDate(d.getDate() - 1);
  const y = iso(d);
  document.getElementById("date-from").value = y;
  document.getElementById("date-to").value = y;
  document.getElementById("date-day").value = y;
  loadReport();
});

// Кнопка «Неделя»: с понедельника текущей недели по сегодня
document.getElementById("btn-week").addEventListener("click", () => {
  const r = weekRange();
  document.getElementById("date-from").value = r.from;
  document.getElementById("date-to").value = r.to;
  document.getElementById("date-day").value = "";
  loadReport();
});

// Кнопка «Месяц»: с начала текущего месяца по сегодня
document.getElementById("btn-month").addEventListener("click", () => {
  const r = monthRange();
  document.getElementById("date-from").value = r.from;
  document.getElementById("date-to").value = r.to;
  document.getElementById("date-day").value = "";
  loadReport();
});

document.getElementById("download-btn").addEventListener("click", () => {
  window.open(DATA_DOWNLOAD_URL, "_blank");
});
