/* F&L Hub · AIESEC Inventory — Google Apps Script back end.
   Lives in the «F&L Inventory (DB)» Google Sheet (Extensions → Apps Script), deployed as a web app
   for the aiesec.net domain only. The Sheet is the source of truth:
     «Инвентарь»  one row per item (columns ITEM_COLS, found by header name, order free)
     «Движения»   every change of a quantity: who, when, how much, for which project
     «Доступ»     emails allowed to change quantities; everyone else in the domain can only search and check budgets
   The matching functions at the bottom are pure and tested by tests/inventory.test.js. */

const SHEET_ITEMS = 'Инвентарь', SHEET_LOG = 'Движения', SHEET_ACCESS = 'Доступ';
const ITEM_COLS = ['ID', 'Название', 'Другие названия', 'Категория', 'Кол-во', 'Ед.', 'Где лежит', 'Ответственный',
  'Комментарий', 'Обновлено', 'Кто'];
const LOG_COLS = ['Дата', 'ID', 'Название', 'Изменение', 'Было', 'Стало', 'Проект', 'Кто', 'Комментарий'];
const ACCESS_COLS = ['Почта', 'Кто это'];
const KEY = { 'ID': 'id', 'Название': 'name', 'Другие названия': 'aliases', 'Категория': 'category', 'Кол-во': 'qty',
  'Ед.': 'unit', 'Где лежит': 'place', 'Ответственный': 'owner', 'Комментарий': 'note', 'Обновлено': 'updated', 'Кто': 'by' };
const MAX = { name: 120, aliases: 300, category: 60, unit: 20, place: 120, owner: 120, note: 300, project: 120 };

/* ---------- web app ---------- */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('AIESEC Inventory')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Run once from the editor after the CSV import: creates the missing sheets and gives the runner edit rights. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(SHEET_ITEMS)) {
    const first = ss.getSheets()[0];
    const head = first.getRange(1, 1, 1, 2).getValues()[0];
    if (head[0] === 'ID' && head[1] === 'Название') first.setName(SHEET_ITEMS); // the imported CSV
    else ss.insertSheet(SHEET_ITEMS).getRange(1, 1, 1, ITEM_COLS.length).setValues([ITEM_COLS]);
  }
  [[SHEET_LOG, LOG_COLS], [SHEET_ACCESS, ACCESS_COLS]].forEach(([name, cols]) => {
    if (!ss.getSheetByName(name)) ss.insertSheet(name).getRange(1, 1, 1, cols.length).setValues([cols]);
  });
  ss.getSheets().forEach(s => s.setFrozenRows(1));
  const me = Session.getEffectiveUser().getEmail().toLowerCase();
  const access = ss.getSheetByName(SHEET_ACCESS);
  if (access.getLastRow() < 2 && me) access.appendRow([me, 'настроил базу']);
  readItems_(); // fails loudly here if a column is missing
}

/** Everything the page needs on load. */
function getData() {
  const me = me_();
  return { items: readItems_().items, canEdit: canEdit_(me), me: me };
}

/** Take (negative delta) or return/buy (positive delta) an item; writes the quantity and one line in «Движения». */
function move(id, delta, project, note) {
  const me = requireEditor_();
  delta = Number(delta);
  if (!isFinite(delta) || delta === 0 || Math.abs(delta) > 100000) throw new Error('Укажи количество, например 2 или -2.');
  return withLock_(() => {
    const { sheet, items, col } = readItems_();
    const it = items.find(x => x.id === String(id));
    if (!it) throw new Error('Предмет не найден, обнови страницу.');
    if (it.qty === '') throw new Error('У предмета не указано количество: сначала задай его через «Изменить».');
    const next = round_(it.qty + delta);
    if (next < 0) throw new Error(`Нельзя взять ${-delta}: в инвентаре ${it.qty}.`);
    sheet.getRange(it.row, col.qty).setValue(next);
    stamp_(sheet, it.row, col, me);
    log_(it, delta, it.qty, next, project, note, me);
    it.qty = next;
    return publicItem_(it);
  });
}

/** Add a new item (no id) or edit an existing one. A changed quantity is logged as a correction. */
function saveItem(obj) {
  const me = requireEditor_();
  const v = {};
  ['name', 'aliases', 'category', 'unit', 'place', 'owner', 'note'].forEach(k => { v[k] = clean_(obj && obj[k], MAX[k]); });
  if (!v.name) throw new Error('Нужно название.');
  const raw = obj && obj.qty;
  const qty = raw === '' || raw === null || raw === undefined ? '' : Number(String(raw).replace(',', '.'));
  if (qty !== '' && (!isFinite(qty) || qty < 0 || qty > 100000)) throw new Error('Количество: число от 0.');
  return withLock_(() => {
    const { sheet, items, col } = readItems_();
    let it = obj.id ? items.find(x => x.id === String(obj.id)) : null;
    if (obj.id && !it) throw new Error('Предмет не найден, обнови страницу.');
    if (!it) {
      const n = items.reduce((m, x) => Math.max(m, Number((x.id.match(/(\d+)$/) || [])[1]) || 0), 0) + 1;
      const row = sheet.getLastRow() + 1;
      it = { row: row, id: 'INV-' + String(n).padStart(3, '0'), qty: '' };
      sheet.getRange(row, col.id).setValue(it.id);
    }
    Object.keys(v).forEach(k => sheet.getRange(it.row, col[k]).setValue(v[k]));
    if (qty !== it.qty) {
      sheet.getRange(it.row, col.qty).setValue(qty);
      log_(Object.assign({}, it, v), qty === '' ? '' : round_(qty - (it.qty || 0)), it.qty, qty, '', 'корректировка', me);
    }
    stamp_(sheet, it.row, col, me);
    return publicItem_(Object.assign(it, v, { qty: qty }));
  });
}

/** Budget check: rows pasted from a project budget → one verdict and one comment per pasted line. */
function checkBudget(text) {
  if (String(text || '').length > 200000) throw new Error('Слишком большой кусок, вставь только строки затрат.');
  return matchBudget_(text, readItems_().items);
}

/* ---------- sheet helpers ---------- */

function readItems_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_ITEMS);
  if (!sheet) throw new Error('Нет листа «' + SHEET_ITEMS + '». Запусти setup() в редакторе Apps Script.');
  const values = sheet.getDataRange().getValues();
  const col = {};
  values[0].forEach((h, i) => { const k = KEY[String(h).trim()]; if (k) col[k] = i + 1; });
  ITEM_COLS.forEach(h => { if (!col[KEY[h]]) throw new Error('В листе «' + SHEET_ITEMS + '» нет колонки «' + h + '».'); });
  const tz = Session.getScriptTimeZone();
  const items = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r], it = { row: r + 1 };
    Object.keys(col).forEach(k => { it[k] = row[col[k] - 1]; });
    if (!String(it.name).trim()) continue;
    it.id = String(it.id).trim();
    it.qty = toQty_(it.qty);
    it.updated = it.updated instanceof Date ? Utilities.formatDate(it.updated, tz, 'yyyy-MM-dd HH:mm') : String(it.updated);
    ['name', 'aliases', 'category', 'unit', 'place', 'owner', 'note', 'by'].forEach(k => { it[k] = String(it[k]).trim(); });
    items.push(it);
  }
  return { sheet: sheet, items: items, col: col };
}

function publicItem_(it) {
  const o = {};
  Object.keys(KEY).forEach(h => { o[KEY[h]] = it[KEY[h]] === undefined ? '' : it[KEY[h]]; });
  o.updated = String(o.updated instanceof Date ? o.updated.toISOString() : o.updated);
  return o;
}

function stamp_(sheet, row, col, me) {
  sheet.getRange(row, col.updated).setValue(new Date());
  sheet.getRange(row, col.by).setValue(clean_(me, 120));
}

function log_(it, delta, before, after, project, note, me) {
  SpreadsheetApp.getActive().getSheetByName(SHEET_LOG).appendRow([new Date(), clean_(it.id, 20), clean_(it.name, MAX.name),
    delta, before, after, clean_(project, MAX.project), clean_(me, 120), clean_(note, MAX.note)]);
}

function me_() { return String(Session.getActiveUser().getEmail() || '').toLowerCase(); }

function canEdit_(email) {
  if (!email) return false;
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_ACCESS);
  if (!sheet || sheet.getLastRow() < 2) return false;
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues()
    .some(r => String(r[0]).trim().toLowerCase() === email);
}

function requireEditor_() {
  const me = me_();
  if (!canEdit_(me)) throw new Error('Менять инвентарь могут только люди из листа «Доступ». Ты вошёл как ' + (me || 'неизвестно') + '.');
  return me;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- pure functions (tested in node) ---------- */

/** Text for a cell: one line, trimmed, cut to max; a leading = + - @ is escaped so the Sheet never runs it as a formula. */
function clean_(s, max) {
  s = String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim().slice(0, max || 300);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function round_(n) { return Math.round(n * 1000) / 1000; }

/** A quantity cell → number, or '' when unknown. "1 000", "1,5", "12" are read; text like "пол мешка" is unknown. */
function toQty_(v) {
  if (typeof v === 'number') return v;
  let s = String(v === null || v === undefined ? '' : v).replace(/[\s\u00a0]/g, '');
  if (!s) return '';
  if (/^\d{1,3}(,\d{3})+$/.test(s)) s = s.replace(/,/g, '');
  s = s.replace(',', '.');
  return /^\d+(\.\d+)?$/.test(s) ? Number(s) : '';
}

const STOP_ = new Set(['для', 'и', 'с', 'со', 'в', 'во', 'на', 'из', 'по', 'от', 'до', 'к', 'шт', 'штук', 'штуки']);
const ENDINGS_ = ['ями', 'ами', 'ого', 'его', 'ому', 'ему', 'ыми', 'ими', 'ах', 'ях', 'ов', 'ев', 'ей', 'ой', 'ий', 'ый',
  'ая', 'яя', 'ое', 'ее', 'ые', 'ие', 'ам', 'ям', 'ом', 'ем', 'а', 'я', 'ы', 'и', 'у', 'ю', 'е', 'о', 'ь'];

function norm_(s) {
  return String(s || '').toLowerCase().replace(/ё/g, 'е').replace(/[^a-zа-я0-9]+/g, ' ').trim();
}

function stem_(w) {
  if (/\d/.test(w)) return w;
  for (const e of ENDINGS_) if (w.endsWith(e) && w.length - e.length >= 3) return w.slice(0, -e.length);
  return w;
}

function stems_(s) { return norm_(s).split(' ').filter(w => w.length >= 2 && !STOP_.has(w)).map(stem_); }

function sameWord_(a, b) {
  if (a === b) return true;
  const [s, l] = a.length <= b.length ? [a, b] : [b, a];
  return s.length >= 4 && l.startsWith(s);
}

/** True when every word of the shorter name is found in the longer one ("стаканы" ~ "бумажные стаканчики для кофе"). */
function nameMatch_(a, b) {
  const ta = stems_(a), tb = stems_(b);
  if (!ta.length || !tb.length) return false;
  const [s, l] = ta.length <= tb.length ? [ta, tb] : [tb, ta];
  return s.every(w => l.some(x => sameWord_(w, x)));
}

/** Items whose name or one of their other names ("Другие названия", separated by ;) fits; exact names win. */
function findItems_(name, items) {
  const n = norm_(name);
  const names = it => [it.name].concat(String(it.aliases || '').split(';')).map(x => x.trim()).filter(Boolean);
  const exact = items.filter(it => names(it).some(x => norm_(x) === n));
  return exact.length ? exact : items.filter(it => names(it).some(x => nameMatch_(name, x)));
}

const SECTION_ = new Set(['доход', 'затраты', 'расходы', 'материалы', 'логистика', 'партнеры', 'дополнительное',
  'общий доход', 'общие расходы', 'итого', 'итог', 'наименование', 'название предмета', 'черновик', 'статус', 'пример',
  'оптимистичный', 'реалистичный', 'настоящий']);

/** One pasted line → { name, need } or null. Tabs come from Google Sheets; a typed line may be "Стаканы 300". */
function parseBudgetLine_(line) {
  const cells = String(line).split('\t').map(c => c.trim());
  if (cells.length === 1) {
    const m = cells[0].match(/^(.*?)\s+(\d+(?:[.,]\d+)?)\s*(шт\.?|штук|пачк\S*)?$/i);
    cells.splice(0, 1, ...(m ? [m[1], m[2]] : [cells[0]]));
  }
  const i = cells.findIndex(c => c && toQty_(c) === '' && !SECTION_.has(norm_(c)) && !/^example/i.test(c));
  if (i < 0) return null;
  const q = cells.slice(i + 1).find(c => c && toQty_(c) !== '');
  return { name: cells[i], need: q === undefined ? '' : toQty_(q) };
}

function fmtQty_(it) { return it.qty === '' ? 'кол-во не указано' : it.qty + ' ' + (it.unit || 'шт'); }

function label_(it) { return it.name + ' (' + fmtQty_(it) + (it.note ? ', ' + it.note : '') + ')'; }

/** Pasted budget → { rows, comments }: comments has exactly one line per pasted line, so it can be pasted back
    into the budget's «комменты» column next to the same rows. Lines that need no note get an empty comment. */
function matchBudget_(text, items) {
  const lines = String(text || '').replace(/\r/g, '').split('\n');
  if (lines.length && lines[lines.length - 1] === '') lines.pop(); // Sheets adds one trailing newline
  const rows = lines.map(line => {
    const p = parseBudgetLine_(line);
    if (!p) return { line: line, status: 'skip', comment: '' };
    const found = findItems_(p.name, items);
    const r = { line: line, name: p.name, need: p.need, found: found.map(publicItemPure_) };
    if (!found.length) return Object.assign(r, { status: 'none', comment: '' });
    if (found.length > 1) return Object.assign(r, { status: 'check', comment: 'Проверить инвентарь AIESEC: ' + found.map(label_).join('; ') });
    const it = found[0];
    if (it.qty === '' || (it.unit && it.unit !== 'шт')) return Object.assign(r, { status: 'check', comment: 'Есть в инвентаре AIESEC: ' + label_(it) + ', проверить, хватит ли' });
    if (it.qty === 0) return Object.assign(r, { status: 'zero', comment: 'В инвентаре AIESEC закончилось' });
    if (p.need === '') return Object.assign(r, { status: 'have', comment: 'Есть в инвентаре AIESEC: ' + fmtQty_(it) });
    if (it.qty >= p.need) return Object.assign(r, { status: 'covered', comment: 'Покрывается инвентарём AIESEC (есть ' + fmtQty_(it) + ')' });
    return Object.assign(r, { status: 'partial', comment: 'Частично из инвентаря AIESEC: есть ' + fmtQty_(it) + ', докупить ' + round_(p.need - it.qty) });
  });
  return { rows: rows, comments: rows.map(r => r.comment).join('\n') };
}

function publicItemPure_(it) {
  return { id: it.id, name: it.name, qty: it.qty, unit: it.unit, place: it.place || '', note: it.note || '' };
}
