// Вход: табельный номер + персональный код из codes.json
let LOGIN_NAME = "";   // фамилия вошедшего — для приветствия

async function loadCodes() {
  const bust = (CODES_URL.indexOf("?") === -1 ? "?" : "&") + "t=" + Date.now();
  const resp = await fetch(CODES_URL + bust);
  if (!resp.ok) throw new Error("Не удалось загрузить список кодов");
  return resp.json();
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
    LOGIN_NAME = person.fio || tab;
    document.getElementById("login-screen").style.display = "none";
    document.getElementById("report-screen").style.display = "block";
    document.getElementById("hello-name").textContent = LOGIN_NAME;
    loadReport();   // первый показ — текущий месяц по умолчанию
  } catch (e) {
    msg.textContent = "Ошибка: " + e.message;
  }
}

document.getElementById("login-btn").addEventListener("click", tryLogin);
document.getElementById("code").addEventListener("keydown", e => {
  if (e.key === "Enter") tryLogin();
});
document.getElementById("tab-number").addEventListener("keydown", e => {
  if (e.key === "Enter") document.getElementById("code").focus();
});
