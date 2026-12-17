// Дашборд: таблицы, графики, фильтр по датам, скачивание базы

const METHOD_ORDER = ["ВИК", "МПД", "МИ", "РК", "УЗК", "УЗК стыков", "УЗТ",
                      "ПВК", "МПК", "МКК", "СА", "ТВ", "МГ", "Заключений"];

// Норма выработки: метод -> [чел*час на 1 измерение, корректирующий коэффициент]
const NORMS = {
  "УЗТ":         [0.020, 2.399],
  "ПВК":         [0.367, 2.329],
  "СА":          [0.030, 1.076],
  "УЗК":         [0.650, 2.399],
  "УЗК стыков":  [0.650, 2.399],
  "МИ":          [1.020, 1.507],
  "ТВ":          [0.060, 1.076],
  "МГ":          [1.500, 1.076],
  "РК":          [1.000, 2.399],
  "ВИК":         [0.100, 2.329],
  "МПК":         [0.330, 2.189],
  "МПД":         [0.330, 2.189],
  "МКК":         [4.000, 1.076],
  "Заключений":  [0.330, 1.100]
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
function iso(d) {
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") +
         "-" + String(d.getDate()).padStart(2, "0");
}

async function loadReport() {
  const factBox = document.getElementById("fact-table-box");
  const surnBox = document.getElementById("surname-table-box");
  const normBox = document.getElementById("norm-table-box");
  factBox.innerHTML = '<div class="loading">Загружаю данные…</div>';
  surnBox.innerHTML = "";
  if (normBox) normBox.innerHTML = "";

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

    // --- Выработка в часах (норма) ---
    let normRows = [];
    let normSourceNote = "";
    if (wb["Норма выработка"] && wb["Норма выработка"].length) {
      // Лист из collect.py: Фамилия, методы..., «ИТОГО» — берём прямо оттуда
      const src = wb["Норма выработка"];
      normRows = src
        .filter(r => r["Фамилия"] && r["Фамилия"] !== "ВСЕГО")
        .map(r => {
          const totalCol = Object.keys(r).find(k => k.toUpperCase().indexOf("ИТОГО") !== -1);
          const name = r["Фамилия"];
          const hours = totalCol ? Number(r[totalCol]) || 0 :
            Object.keys(r).reduce((s, k) => {
              if (k === "Фамилия") return s;
              const n = NORMS[k];
              return n ? s + (Number(r[k]) || 0) * n[0] * n[1] : s;
            }, 0);
          return { "Фамилия": name, "чел·час": hours };
        });
      normSourceNote = "";
    } else {
      // Запасной путь: считаем из «Фамилия x Контроль» по нормам прямо в приложении
      normRows = rows.map(r => {
        let hours = 0;
        for (const c of cols) {
          const n = NORMS[c];
          if (n && typeof r[c] === "number") hours += r[c] * n[0] * n[1];
        }
        return { "Фамилия": r["Фамилия"], "чел·час": hours };
      });
      normSourceNote = " (расчёт по нормам прямо в приложении)";
    }
    normRows.sort((a, b) => b["чел·час"] - a["чел·час"]);

    if (normBox) {
      if (normRows.length === 0) {
        normBox.innerHTML = '<div class="empty">За выбранный период выработка не начислена.</div>';
      } else {
        const total = normRows.reduce((s, r) => s + r["чел·час"], 0);
        const body = normRows.map(r => [r["Фамилия"], fmt(r["чел·час"])]);
        body.push(["ВСЕГО", fmt(total)]);
        normBox.innerHTML = tableHTML(["Фамилия", "Выработка, чел·час" + normSourceNote],
          body, ["name", "num"]);
      }
    }

    drawCharts(fact, rows, cols, normRows);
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

function drawCharts(fact, rows, cols, normRows) {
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

  // График 3: выработка в чел·час по фамилиям (по убыванию)
  const ctx3 = document.getElementById("chart-hours");
  if (hoursChart) hoursChart.destroy();
  if (normRows && normRows.length) {
    hoursChart = new Chart(ctx3, {
      type: "bar",
      data: {
        labels: normRows.map(r => r["Фамилия"]),
        datasets: [{
          label: "чел·час",
          data: normRows.map(r => r["чел·час"]),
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
  }
}

document.getElementById("refresh-btn").addEventListener("click", loadReport);
document.getElementById("download-btn").addEventListener("click", () => {
  window.open(DATA_DOWNLOAD_URL, "_blank");
});
