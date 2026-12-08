// Приём ответов анонимного опроса в Google-таблицу.
// Вставить в таблице: Расширения → Apps Script → заменить код → Развернуть → Новое развертывание →
// тип «Веб-приложение», «Выполнять от имени: меня», «У кого есть доступ: все».
// Полученный адрес (…/exec) вписать в SUBMIT_URL формы.

const SHEET = "Ответы";
const COLS = ["ts", "survey",
  "q1", "q1_text", "q2", "q2_text", "q3", "q3_text",
  "q4", "q4_text", "q5", "q5_text", "q6", "q6_text",
  "q7", "q7_text", "q8", "q8_text", "q9", "q9_text", "q9_other"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
    if (sh.getLastRow() === 0) sh.appendRow(["получено"].concat(COLS));
    const d = JSON.parse(e.postData.contents);
    // Только ожидаемые поля, обрезка длины; «=» в начале экранируется, чтобы текст не стал формулой.
    const clean = v => { v = String(v == null ? "" : v).slice(0, 300); return /^[=+\-@]/.test(v) ? "'" + v : v; };
    sh.appendRow([new Date()].concat(COLS.map(k => clean(d[k]))));
    return ContentService.createTextOutput("ok");
  } finally {
    lock.releaseLock();
  }
}
