// Viking ↔ Google Таблица, версия 3 (с фото, ошибки видны в приложении). Вставьте этот код в «Расширения → Apps Script» вашей таблицы.
// 1) Придумайте пароль и впишите его ниже вместо ПРИДУМАЙТЕ_ПАРОЛЬ.
// 2) «Начать развертывание» → «Новое развертывание» → тип «Веб-приложение»,
//    «Запуск от имени: меня», «Доступ: все» → «Начать развертывание» → разрешите доступ.
// 3) Скопируйте адрес веб-приложения и вставьте его в Viking вместе с паролем.
// Обновление кода без смены адреса: вставьте новый код, впишите свой пароль, сохраните,
//    «Начать развертывание» → «Управление развертываниями» → карандаш → «Версия: новая версия» → «Начать развертывание».
const SECRET = 'ПРИДУМАЙТЕ_ПАРОЛЬ';

function doGet() { return out({ ok: true, app: 'Viking' }); }

function doPost(e) {
  try { return handle(e); }
  catch (err) { return out({ ok: false, error: 'script: ' + (err && err.message ? err.message : String(err)) }); }
}

function handle(e) {
  let req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return out({ ok: false, error: 'bad_json' }); }
  if (SECRET === 'ПРИДУМАЙТЕ_ПАРОЛЬ' || req.secret !== SECRET) return out({ ok: false, error: 'bad_secret' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return out({ ok: false, error: 'busy' });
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
    let sheetErr = '';
    if (changed) {
      file.setContent(JSON.stringify(stored));
      try { writeSheets(stored); } catch (err) { sheetErr = String(err && err.message || err); }
    }
    const props = PropertiesService.getScriptProperties();
    if (req.photos && typeof req.photos === 'object') {
      const folder = photoFolder();
      for (const pid in req.photos) {
        const d = String(req.photos[pid] || ''), m = d.match(/^data:(image\/[a-z]+);base64,(.+)$/);
        if (!/^ph_[a-z0-9]+$/.test(pid) || !m || props.getProperty(pid)) continue;
        const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], pid + '.jpg'));
        props.setProperty(pid, f.getId());
      }
    }
    if (Array.isArray(req.get)) {
      const photos = {};
      req.get.slice(0, 5).forEach(pid => {
        const fid = props.getProperty(String(pid));
        if (!fid) return;
        try { const b = DriveApp.getFileById(fid).getBlob(); photos[pid] = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()); } catch (err) {}
      });
      return out({ ok: true, v: 2, photos: photos });
    }
    const ph = Object.keys(props.getProperties()).filter(k => k.indexOf('ph_') === 0);
    return out({ ok: true, v: 2, items: stored, ph: ph, sheetErr: sheetErr });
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

function photoFolder() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) {} }
  const f = DriveApp.createFolder('Viking фото');
  p.setProperty('FOLDER', f.getId());
  return f;
}

// Таблица: та, к которой привязан скрипт; если скрипт создан отдельно — своя таблица «Viking» на Диске.
function book() {
  const a = SpreadsheetApp.getActive();
  if (a) return a;
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('BOOK');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (err) {} }
  const ss = SpreadsheetApp.create('Viking');
  p.setProperty('BOOK', ss.getId());
  return ss;
}

// Запустите эту функцию один раз кнопкой «Выполнить», чтобы Google спросил все разрешения.
function proverka() {
  dataFile(); photoFolder(); const ss = book();
  Logger.log('Всё работает. Таблица: ' + ss.getUrl());
}

function safe(v) { v = v == null ? '' : String(v); return /^[=+\-@]/.test(v) ? "'" + v : v; }

function writeSheets(all) {
  const ss = book();
  const list = Object.values(all).filter(o => o && o.kind && !o.deleted && o.kind !== 'settings');
  const by = k => list.filter(o => o.kind === k);
  table(ss, 'Задачи', ['Задача', 'Дата', 'Горит', 'Сделано', 'Когда сделано'],
    by('task').sort((a, b) => (a.done - b.done) || String(a.due || '9').localeCompare(String(b.due || '9')))
      .map(o => [safe(o.text), o.due || '', o.top ? '🔥' : '', o.done ? 'да' : '', o.doneAt || '']));
  table(ss, 'Цели месяца', ['Цель', 'Месяц', 'Горит', 'Сделано', 'Шаги'],
    by('goal').map(o => [safe(o.text), o.month || '', o.top ? '🔥' : '', o.done ? 'да' : '', (o.steps || []).map(x => x.t).join('; ')]));
  table(ss, 'Цели года', ['Цель', 'Год', 'Горит', 'Сделано', 'Шаги'],
    by('ygoal').map(o => [safe(o.text), o.year || '', o.top ? '🔥' : '', o.done ? 'да' : '', (o.steps || []).map(x => x.t).join('; ')]));
  const KN = { idea: 'Идея', note: 'Заметка', plan: 'План', wish: 'Желание', dream: 'Мечта' };
  table(ss, 'Идеи и мечты', ['Тип', 'Текст', 'Создано', 'Закреплено', 'Сбылось', 'Фото'],
    list.filter(o => KN[o.kind]).sort((a, b) => b.created - a.created)
      .map(o => [KN[o.kind], safe(o.text), new Date(o.created), o.pin ? 'да' : '', o.done ? (o.doneAt || 'да') : '', (o.photos || []).length || '']));
  table(ss, 'Хочу купить', ['Что', 'Цена, ₴', 'Куплено'],
    by('want').map(o => [safe(o.text), +o.price || '', o.done ? (o.doneAt || 'да') : '']));
  table(ss, 'Списки в магазин', ['Список', 'Что купить', 'Куплено'],
    by('shop').flatMap(o => (o.list || []).map(i => [safe(o.text), safe(i.t), i.done ? 'да' : ''])));
  table(ss, 'Доходы', ['Дата', 'Сумма, ₴', 'Категория', 'Откуда'],
    by('income').sort((a, b) => String(b.date).localeCompare(String(a.date)))
      .map(o => [o.date || '', +o.amount || 0, o.cat || '', safe(o.text)]));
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
