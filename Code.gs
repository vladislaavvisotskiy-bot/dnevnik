// Дневник здоровья — хранилище записей в этой таблице.
// Вставьте этот код целиком в Расширения → Apps Script и разверните как веб-приложение.
const SHEET = 'Дневник';
const COLS = ['Дата', 'Пульс ночью — мин', 'Пульс ночью — макс', 'Пульс во сне, средний', 'Пульс в покое',
  'Давление утром — верхнее', 'Давление утром — нижнее', 'Давление вечером — верхнее', 'Давление вечером — нижнее',
  'Сон, минут', 'Сатурация, %', 'Обновлено'];
const KEYS = ['nMin', 'nMax', 'day', 'rest', 'amS', 'amD', 'pmS', 'pmD', 'slp', 'spo2'];
const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange('A:A').setNumberFormat('@');
    sh.appendRow(COLS);
    sh.getRange(1, 1, 1, COLS.length).setFontWeight('bold').setWrap(true);
    sh.setFrozenRows(1);
    sh.appendRow(["'2026-12-01", 58, 93, 67, '', 129, 68, '', '', 495, 97, new Date()]);
  }
  return sh;
}

// Дата из таблицы в вид 2026-12-01, даже если Google превратил её в дату
function key_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  const s = String(v).trim().replace(/^'/, '');
  return DATE_RE.test(s) ? s : '';
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const v = sheet_().getDataRange().getValues();
  const days = {}, seen = {};
  for (let i = 1; i < v.length; i++) {
    const k = key_(v[i][0]);
    if (!k) continue;
    const t = v[i][COLS.length - 1] instanceof Date ? v[i][COLS.length - 1].getTime() : 0;
    if (seen[k] !== undefined && seen[k] > t) continue; // если дата повторяется — берём самую свежую строку
    seen[k] = t;
    const d = {};
    KEYS.forEach((f, j) => { const x = v[i][j + 1]; if (x !== '' && x !== null && isFinite(Number(x))) d[f] = Number(x); });
    days[k] = d;
  }
  return json_({ ok: true, days: days });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ ok: false, busy: true }); // приложение само повторит
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.action !== 'save' || !DATE_RE.test(b.date)) return json_({ ok: false });
    const num = f => { const x = b.day && b.day[f]; return typeof x === 'number' && isFinite(x) ? x : ''; };
    const sh = sheet_();
    const v = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), COLS.length).getValues();
    const found = [];
    for (let i = 1; i < v.length; i++) if (key_(v[i][0]) === b.date) found.push(i + 1);
    // берём самую свежую строку этой даты как основу
    let base = null, bestT = -1;
    for (const r of found) { const row = v[r - 1], t = row[COLS.length - 1] instanceof Date ? row[COLS.length - 1].getTime() : 0; if (t >= bestT) { bestT = t; base = row; } }
    const fields = Array.isArray(b.fields) ? b.fields.filter(f => KEYS.indexOf(f) >= 0) : KEYS; // меняем только присланные поля
    const vals = KEYS.map((f, j) => fields.indexOf(f) >= 0 ? num(f) : (base ? base[j + 1] : ''));
    const row = ["'" + b.date].concat(vals, [new Date()]);
    if (!found.length) sh.appendRow(row);
    else {
      sh.getRange(found[0], 1, 1, row.length).setValues([row]);
      for (let j = found.length - 1; j > 0; j--) sh.deleteRow(found[j]); // убираем старые повторы
    }
    if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).sort(1);
    SpreadsheetApp.flush();
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
