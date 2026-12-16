// Viking ↔ Google Таблица. Вставьте этот код в «Расширения → Apps Script» вашей таблицы.
// 1) Придумайте пароль и впишите его ниже вместо ПРИДУМАЙТЕ_ПАРОЛЬ.
// 2) «Начать развертывание» → «Новое развертывание» → тип «Веб-приложение»,
//    «Запуск от имени: меня», «Доступ: все» → «Начать развертывание» → разрешите доступ.
// 3) Скопируйте адрес веб-приложения и вставьте его в Viking вместе с паролем.
const SECRET = 'ПРИДУМАЙТЕ_ПАРОЛЬ';

function doGet() { return out({ ok: true, app: 'Viking' }); }

function doPost(e) {
  let req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return out({ ok: false, error: 'bad_json' }); }
  if (SECRET === 'ПРИДУМАЙТЕ_ПАРОЛЬ' || req.secret !== SECRET) return out({ ok: false, error: 'bad_secret' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const file = dataFile();
    let stored = {};
    try { stored = JSON.parse(file.getBlob().getDataAsString() || '{}') || {}; } catch (err) { stored = {}; }
    const inc = req.items || {};
    let changed = false;
    for (const id in inc) {
      const a = inc[id], b = stored[id];
      if (a && typeof a === 'object' && (!b || (a.upd || 0) > (b.upd || 0))) { stored[id] = a; changed = true; }
    }
    if (changed) { file.setContent(JSON.stringify(stored)); writeSheets(stored); }
    return out({ ok: true, items: stored });
  } finally { lock.releaseLock(); }
}

function dataFile() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('FILE');
  if (id) { try { return DriveApp.getFileById(id); } catch (err) {} }
  const f = DriveApp.createFile('viking-data.json', '{}', 'application/json');
  p.setProperty('FILE', f.getId());
  return f;
}

function safe(v) { v = v == null ? '' : String(v); return /^[=+\-@]/.test(v) ? "'" + v : v; }

function writeSheets(all) {
  const ss = SpreadsheetApp.getActive();
  const list = Object.values(all).filter(o => o && o.kind && !o.deleted && o.kind !== 'settings');
  const by = k => list.filter(o => o.kind === k);
  table(ss, 'Задачи', ['Задача', 'Дата', 'Горит', 'Сделано', 'Когда сделано'],
    by('task').sort((a, b) => (a.done - b.done) || String(a.due || '9').localeCompare(String(b.due || '9')))
      .map(o => [safe(o.text), o.due || '', o.top ? '🔥' : '', o.done ? 'да' : '', o.doneAt || '']));
  table(ss, 'Цели месяца', ['Цель', 'Месяц', 'Горит', 'Сделано'],
    by('goal').map(o => [safe(o.text), o.month || '', o.top ? '🔥' : '', o.done ? 'да' : '']));
  table(ss, 'Идеи и заметки', ['Тип', 'Текст', 'Создано'],
    list.filter(o => o.kind === 'idea' || o.kind === 'note').sort((a, b) => b.created - a.created)
      .map(o => [o.kind === 'idea' ? 'Идея' : 'Заметка', safe(o.text), new Date(o.created)]));
  table(ss, 'Траты', ['Дата', 'Сумма, ₴', 'Категория', 'На что'],
    by('expense').sort((a, b) => String(b.date).localeCompare(String(a.date)))
      .map(o => [o.date || '', +o.amount || 0, o.cat || '', safe(o.text)]));
}

function table(ss, name, head, rows) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(1);
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
