/**
 * Анкета кейсів · Курс Claude: AI-асистент для роботи
 * Приймає POST з двох лендингів і пише кожен кейс окремим рядком:
 *   - проєкти і скіли → аркуш «Відповіді»;
 *   - плагіни й автоматизація (formId = claude-course-plugins-2026) → аркуш «Плагіни і автоматизація».
 */
const SHEET_ID = '1hd2i6L_BZnuNZUrvWoqMDwZYZ19yIETpIYK83vrpUIE';
const SHEET_NAME = 'Відповіді';
const PLUGINS_FORM = 'claude-course-plugins-2026';
const PLUGINS_SHEET = 'Плагіни і автоматизація';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.formId === PLUGINS_FORM) return json(savePlugins(d));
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

function savePlugins(d) {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(PLUGINS_SHEET);
  const id = clip(d.id);
  const last = sheet.getLastRow();
  // повторне надсилання тієї самої анкети не створює дублікатів
  if (id && last > 1 && sheet.getRange(2, 2, last - 1, 1).getValues().some(r => r[0] === id)) {
    return { ok: true, id: id, rows: 0 };
  }
  const now = new Date();
  const rows = (d.cases || []).slice(0, 2).map((c, i) => [
    now, id, clip(d.role), clip(d.doneBefore), i + 1,
    clip(c.process), clip(c.steps), clip(c.trigger), clip(c.services), clip(c.output),
    clip(c.review), clip(c.users), clip(c.conf), clip(d.demo), clip(d.comment)
  ]);
  if (!rows.length) return { ok: false, error: 'no cases' };
  sheet.getRange(last + 1, 1, rows.length, rows[0].length).setValues(rows);
  return { ok: true, id: id, rows: rows.length };
}

function doGet() {
  return json({ ok: true, service: 'claude-course-cases', version: 2 });
}

function clip(v) {
  v = v == null ? '' : String(v);
  if (/^[=+\-@]/.test(v)) v = "'" + v; // захист від формул у клітинках
  return v.slice(0, 5000);
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
