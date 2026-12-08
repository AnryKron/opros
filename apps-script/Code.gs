// Приём ответов анонимного опроса в Google-таблицу и выдача их странице аналитики.
// Код живёт в таблице «Опрос стресс — ответы»: Расширения → Apps Script.
// После правок: Начать развертывание → Управление развертываниями → ✎ → Версия: «Новая версия» → Развернуть.
// («Новое развертывание» сменит адрес, и форма перестанет отправлять ответы.)

const SHEET = "Ответы";
// Ключ доступа к аналитике. В репозитории — заглушка; настоящий ключ только в Apps Script.
const STATS_KEY = "ВСТАВЬТЕ_КЛЮЧ";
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

// Аналитика: GET …/exec?key=КЛЮЧ → JSON с ответами (только коды вариантов и свой вариант в вопросе 9).
function doGet(e) {
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  const key = (e && e.parameter && e.parameter.key) || "";
  if (!STATS_KEY || STATS_KEY === "ВСТАВЬТЕ_КЛЮЧ" || key !== STATS_KEY) return out({ error: "forbidden" });
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET);
  if (!sh || sh.getLastRow() < 2) return out({ updated: new Date().toISOString(), rows: [] });
  const v = sh.getDataRange().getValues();
  const h = v[0].map(String);
  const want = ["получено", "survey", "q1", "q2", "q3", "q4", "q5", "q6", "q7", "q8", "q9", "q9_other"];
  const idx = want.map(k => h.indexOf(k));
  const rows = v.slice(1).map(r => {
    const o = {};
    want.forEach((k, i) => {
      let x = idx[i] < 0 ? "" : r[idx[i]];
      if (x instanceof Date) x = x.toISOString();
      o[k === "получено" ? "at" : k] = String(x).replace(/^'/, "");
    });
    return o;
  });
  return out({ updated: new Date().toISOString(), rows: rows });
}
