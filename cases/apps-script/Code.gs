/**
 * Анкета кейсів · Курс Claude: AI-асистент для роботи
 * Приймає POST з лендингу і пише кожен кейс окремим рядком в аркуш «Відповіді».
 */
const SHEET_ID = '1hd2i6L_BZnuNZUrvWoqMDwZYZ19yIETpIYK83vrpUIE';
const SHEET_NAME = 'Відповіді';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_NAME);
    const now = new Date();
    const id = Utilities.formatDate(now, 'Europe/Kyiv', 'yyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
    const cases = (d.cases || []).slice(0, 3);
    const rows = cases.map((c, i) => [
      now, id, clip(d.role), clip(d.level), i + 1,
      clip(c.task), clip(c.freq), clip(c.time), clip(c.data), clip(c.result), clip(c.conf),
      clip(d.demo), clip(d.comment), clip(c.hint)
    ]);
    if (rows.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    }
    return json({ ok: true, id: id, rows: rows.length });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json({ ok: true, service: 'claude-course-cases' });
}

function clip(v) {
  v = v == null ? '' : String(v);
  if (/^[=+\-@]/.test(v)) v = "'" + v; // захист від формул у клітинках
  return v.slice(0, 5000);
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
