// Вспомогательные функции

// Читает xlsx по ссылке и возвращает объект {имя_листа: массив строк}
async function fetchWorkbook(url) {
  const bust = (url.indexOf("?") === -1 ? "?" : "&") + "t=" + Date.now();
  const resp = await fetch(url + bust);
  if (!resp.ok) throw new Error("Не удалось загрузить данные (HTTP " + resp.status + ")");
  const buf = await resp.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const out = {};
  for (const name of wb.SheetNames) {
    out[name] = XLSX.utils.sheet_to_json(wb.Sheets[name], { defval: "" });
  }
  return out;
}

// "17.12.2026" -> Date
function parseRuDate(s) {
  if (s instanceof Date) return s;
  const p = String(s).split(".");
  if (p.length !== 3) return null;
  return new Date(+p[2], +p[1] - 1, +p[0]);
}

// Фильтр строк по периоду
function filterByPeriod(rows, from, to) {
  const f = from ? new Date(from + "T00:00:00") : null;
  const t = to ? new Date(to + "T23:59:59") : null;
  return rows.filter(r => {
    const d = parseRuDate(r["Дата"]);
    if (!d) return false;
    if (f && d < f) return false;
    if (t && d > t) return false;
    return true;
  });
}

// Свод «Проведено фактически» по видам контроля за период
function factByMethod(factRows) {
  const m = {};
  factRows.forEach(r => {
    const k = r["Вид контроля"];
    m[k] = (m[k] || 0) + (Number(r["Количество"]) || 0);
  });
  return Object.entries(m).sort((a, b) => b[1] - a[1]);
}

// Свод «По фамилиям»: строки — фамилии, столбцы — виды контроля, ИТОГО
function pivotBySurname(detailRows, methodOrder) {
  const piv = {};
  const methods = {};
  detailRows.forEach(r => {
    const s = r["Фамилия"] || "Без фамилии";
    const k = r["Вид контроля"];
    piv[s] = piv[s] || {};
    piv[s][k] = (piv[s][k] || 0) + (Number(r["Количество"]) || 0);
    methods[k] = true;
  });
  // порядок столбцов: из порядка collect.py, остальное по алфавиту
  const cols = [];
  methodOrder.forEach(m => { if (methods[m]) cols.push(m); delete methods[m]; });
  Object.keys(methods).sort().forEach(m => cols.push(m));

  const out = Object.entries(piv).map(([surname, vals]) => {
    const row = { Фамилия: surname };
    let total = 0;
    cols.forEach(c => { row[c] = vals[c] || 0; total += vals[c] || 0; });
    row["ИТОГО"] = total;
    return row;
  });
  out.sort((a, b) => b["ИТОГО"] - a["ИТОГО"]);
  return { rows: out, cols: cols.concat(["ИТОГО"]) };
}

// Число -> красивая строка (10 -> "10", 2.5 -> "2,5")
function fmt(n) {
  if (Number.isInteger(n)) return String(n);
  return String(n).replace(".", ",");
}

// Заглушка при ошибке загрузки
function showError(el, text) {
  el.innerHTML = '<div class="error">' + text + '</div>';
}
