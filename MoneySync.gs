/**
 * Money Sync — lets the Money home-screen app (on GitHub Pages) read and write your
 * Money Google Sheet. Only requests that carry your private key are answered.
 *
 * Your sheet keeps its own script (Dashboard panels, "Money" menu): leave that as it is.
 * This is a separate project that only serves the app.
 *
 * Setup (once):
 *  1. script.google.com → New project → name it "Money Sync" → paste this file as Code.gs.
 *  2. Your Money sheet's ID is already filled in below.
 *  3. Run  setup  (pick it in the function list → Run → allow access). The Execution log
 *     shows your private key. Copy it.
 *  4. Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone → Deploy.
 *     Copy the Web app URL (ends in /exec).
 *  5. Open the Money app → paste the URL and the key → Connect.
 *
 * "Anyone" is needed because the app runs outside Google; without the key the script
 * answers nothing and changes nothing. To lock out an old key, run newKey().
 */

const SHEET_ID = '1SPX32ziYDa6YhA-HvuxITVfP6MesvUkTtOWXuncS684';   // Monthly Expenditure
function ss_() { return SpreadsheetApp.openById(SHEET_ID); }

function setup() {
  if (SHEET_ID.indexOf('PASTE') === 0) throw new Error('Put your Money sheet ID in SHEET_ID first (near the top of this file).');
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SYNC_KEY')) p.setProperty('SYNC_KEY', Utilities.getUuid().replace(/-/g, ''));
  Logger.log('Sheet found: ' + ss_().getName());
  Logger.log('Your private key: ' + p.getProperty('SYNC_KEY'));
}
function newKey() {
  PropertiesService.getScriptProperties().deleteProperty('SYNC_KEY');
  setup();
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet(e) { return handle_(e && e.parameter || {}); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: 'Bad request' }); }
  return handle_(p);
}
function handle_(p) {
  const key = PropertiesService.getScriptProperties().getProperty('SYNC_KEY');
  if (!key) return out_({ error: 'Run setup in the script editor first.' });
  if (!p.key || p.key !== key) return out_({ error: 'Wrong key' });
  try {
    if (p.action === 'get') return out_(api_getData(p.year, p.month));
    if (p.action === 'add') {
      // An entry that already arrived (sent again after a lost reply) is not written twice.
      const cache = CacheService.getScriptCache(), id = p.id ? 'e_' + String(p.id).slice(0, 60) : null;
      if (id && cache.get(id)) { const d = api_getData(p.year, p.month); d.message = 'Already saved'; d.repeat = true; return out_(d); }
      const d = api_addEntry(p.year, p.section, p.month, p.item, p.type, p.amount);
      if (id) cache.put(id, '1', 21600);
      return out_(d);
    }
    if (p.action === 'category') return out_(api_addCategory(p.year, p.section, p.name, p.month));
    return out_({ error: 'Unknown action' });
  } catch (err) {
    return out_({ error: err.message });
  }
}

const DASH_SHEET = 'Dashboard';
const LOG_SHEET  = 'Entry Log';
const CALC_SHEET = 'Calc';
const YEAR_CELL  = 'E3';      // Dashboard year selector
const FIRST_MONTH_COL = 2;    // column B = January

const SECTION_LABEL = { Income: 'Income Item', Expense: 'Expense Item' };

// Dashboard panel cells. Update these if you move a panel.
const PANELS = [
  { section: 'Expense', month: 'B4',  item: 'B5',  type: 'B6',  amount: 'B7',  submit: 'B8',  status: 'B10' },
  { section: 'Income',  month: 'B15', item: 'B16', type: 'B17', amount: 'B18', submit: 'B19', status: 'B21' }
];

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June',
                'July', 'August', 'September', 'October', 'November', 'December'];


/* ════════════════════════════════════════════════════════════
   Year sheets
   ════════════════════════════════════════════════════════════ */

// All year sheets that use the Income/Expense layout, oldest first.
function yearSheets_(ss) {
  return ss.getSheets()
    .filter(sh => /^\d{4}$/.test(sh.getName().trim()))
    .filter(sh => labelRow_(sh, SECTION_LABEL.Income) > 0)
    .map(sh => ({ year: Number(sh.getName().trim()), sheet: sh }))
    .sort((a, b) => a.year - b.year);
}

function getYearSheet_(ss, year, create) {
  year = Number(year);
  const found = yearSheets_(ss).find(y => y.year === year);
  if (found) return found.sheet;
  return create ? createYearSheet_(ss, year) : null;
}

// Copy the closest earlier year sheet (or the latest one), keep labels and
// formulas, clear the month amounts.
function createYearSheet_(ss, year) {
  if (!(year >= 2000 && year <= 2100)) throw new Error('Invalid year: ' + year);
  const all = yearSheets_(ss);
  if (!all.length) throw new Error('No year sheet to copy from');
  const template = (all.filter(y => y.year < year).pop() || all[all.length - 1]).sheet;

  const sh = template.copyTo(ss).setName(String(year));
  ['Income', 'Expense'].forEach(sec => {
    const s = section_(sh, sec);
    if (s.last >= s.first) sh.getRange(s.first, FIRST_MONTH_COL, s.last - s.first + 1, 12).clearContent();
  });
  try {
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(template.getIndex() + 1);
  } catch (e) { /* position is cosmetic */ }
  syncYearList_(ss);
  return sh;
}

// Writes the list of years into Calc!P2:P for the Dashboard year dropdown.
function syncYearList_(ss) {
  const calc = ss.getSheetByName(CALC_SHEET);
  if (!calc) return;
  const years = yearSheets_(ss).map(y => [y.year]);
  calc.getRange('P2:P60').clearContent();
  if (years.length) calc.getRange(2, 16, years.length, 1).setValues(years);
}

function labelRow_(sh, label, startRow) {
  const last = sh.getLastRow();
  startRow = startRow || 1;
  if (last < startRow) return -1;
  const col = sh.getRange(startRow, 1, last - startRow + 1, 1).getValues();
  for (let i = 0; i < col.length; i++) {
    if (String(col[i][0]).trim().toLowerCase() === label.toLowerCase()) return startRow + i;
  }
  return -1;
}

// { first, last, total } rows of a section's items.
function section_(sh, section) {
  const head = labelRow_(sh, SECTION_LABEL[section]);
  if (head < 0) throw new Error(sh.getName() + ' has no "' + SECTION_LABEL[section] + '" row');
  const total = labelRow_(sh, 'Monthly Total', head + 1);
  if (total < 0) throw new Error(sh.getName() + ': no "Monthly Total" row after ' + SECTION_LABEL[section]);
  return { first: head + 1, last: total - 1, total: total };
}

function readItems_(sh, section) {
  const s = section_(sh, section);
  if (s.last < s.first) return [];
  const values = sh.getRange(s.first, 1, s.last - s.first + 1, 13).getValues();
  const items = [];
  values.forEach((v, i) => {
    const name = String(v[0]).trim();
    if (name) items.push({ name: name, row: s.first + i, months: v.slice(1).map(toNumber_) });
  });
  return items;
}


/* ════════════════════════════════════════════════════════════
   Core actions
   ════════════════════════════════════════════════════════════ */

function writeEntry_(year, section, month, item, isSubtract, amount) {
  if (!SECTION_LABEL[section]) throw new Error('Unknown section');
  const monthIdx = MONTHS.indexOf(month);
  if (monthIdx < 0) throw new Error('Select a month');
  if (!item) throw new Error('Select an item');
  amount = toNumber_(amount);
  if (!(amount > 0)) throw new Error('Enter an amount above 0');

  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    const ss = ss_();
    const sh = getYearSheet_(ss, year, true);
    const row = readItems_(sh, section).find(r => r.name === item);
    if (!row) throw new Error(item + ' not found in ' + year + ' ' + section);

    const cell    = sh.getRange(row.row, FIRST_MONTH_COL + monthIdx);
    const formula = cell.getFormula();
    const raw     = cell.getValue();
    const sign    = isSubtract ? '-' : '+';
    let newFormula;

    if (formula) {
      newFormula = formula + sign + amount;
    } else if (raw === '' || raw === null) {
      if (isSubtract) throw new Error('Nothing to subtract: ' + item + ' is empty for ' + month + ' ' + year);
      newFormula = '=' + amount;
    } else {
      newFormula = '=' + toNumber_(raw) + sign + amount;
    }

    cell.setFormula(newFormula);
    SpreadsheetApp.flush();
    const newTotal = toNumber_(cell.getValue());

    let log = ss.getSheetByName(LOG_SHEET);
    if (!log) {
      log = ss.insertSheet(LOG_SHEET);
      log.appendRow(['Timestamp', 'Month', 'Category', 'Type', 'Amount (৳)', 'New Total (৳)', 'Section', 'Year']);
    }
    log.appendRow([new Date(), month, item, isSubtract ? 'Subtract' : 'Add',
                   isSubtract ? -amount : amount, newTotal, section, Number(year)]);
    return { newTotal: newTotal };
  } finally {
    lock.releaseLock();
  }
}

// Inserts a new category row inside the section (just above its last item,
// so the Monthly Total SUM range grows to include it).
function addCategory_(year, section, name) {
  name = String(name || '').trim();
  if (!SECTION_LABEL[section]) throw new Error('Unknown section');
  if (!name) throw new Error('Enter a category name');
  if (name.length > 40) throw new Error('Name is too long');
  if (/^(monthly total|income item|expense item)$/i.test(name)) throw new Error('That name is reserved');

  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    const ss = ss_();
    const sh = getYearSheet_(ss, year, true);
    if (readItems_(sh, section).some(i => i.name.toLowerCase() === name.toLowerCase())) {
      throw new Error(name + ' already exists in ' + year);
    }
    const s = section_(sh, section);
    if (s.last < s.first) throw new Error('The ' + section + ' section has no rows to copy from');

    const r = s.last;
    const width = sh.getLastColumn();
    sh.insertRowBefore(r);
    // copy the row below (formats + Yearly Total / % formulas, adjusted to the new row)
    sh.getRange(r + 1, 1, 1, width).copyTo(sh.getRange(r, 1, 1, width));
    sh.getRange(r, FIRST_MONTH_COL, 1, 12).clearContent();
    sh.getRange(r, 1).setValue(name);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}


/* ════════════════════════════════════════════════════════════
   iPhone web app
   ════════════════════════════════════════════════════════════ */

function api_getData(year, month) {
  const ss = ss_();
  const thisYear = new Date().getFullYear();
  year = Number(year) || thisYear;
  const monthIdx = Math.max(0, MONTHS.indexOf(month));

  const sheets = yearSheets_(ss);
  const sh = getYearSheet_(ss, year, false);
  // A year with no sheet yet shows the latest year's categories at zero.
  const source = sh || (sheets.length ? sheets[sheets.length - 1].sheet : null);
  if (!source) throw new Error('No year sheet found');

  const usage = readUsage_(ss);
  const shape = (section) => readItems_(source, section).map(it => {
    const months = sh ? it.months : it.months.map(() => 0);
    return {
      name:   it.name,
      amount: months[monthIdx],
      score:  months.filter(v => v !== 0).length + (usage[section + '|' + it.name] || 0),
      total:  months.reduce((s, v) => s + v, 0),
      months: months            // all 12 months, for the Dashboard view
    };
  });
  const expense = shape('Expense');
  const income  = shape('Income');
  const sum = arr => arr.reduce((s, x) => s + x.amount, 0);

  const years = sheets.map(y => y.year);
  if (years.indexOf(thisYear) < 0) years.push(thisYear);
  years.sort((a, b) => b - a);

  return {
    years: years,
    year: year,
    exists: !!sh,
    month: MONTHS[monthIdx],
    expense: expense,
    income: income,
    totalExpense: sum(expense),
    totalIncome: sum(income),
    recent: readRecent_(ss, 12)
  };
}

function api_addEntry(year, section, month, item, type, amount) {
  const isSubtract = String(type).toLowerCase() === 'subtract';
  const r = writeEntry_(year, section, month, item, isSubtract, amount);
  const data = api_getData(year, month);
  data.message = (isSubtract ? 'Subtracted ৳' : 'Added ৳') +
                 toNumber_(amount).toLocaleString() + ' · ' + item;
  if (r.newTotal < 0) data.message += ' (total now negative)';
  return data;
}

function api_addCategory(year, section, name, month) {
  addCategory_(year, section, name);
  const data = api_getData(year, month);
  data.message = 'Added category ' + String(name).trim();
  data.added = String(name).trim();
  return data;
}

// Count "Add" entries per Section|Item in the Entry Log.
function readUsage_(ss) {
  const counts = {};
  const log = ss.getSheetByName(LOG_SHEET);
  if (!log || log.getLastRow() < 2) return counts;
  log.getRange(2, 1, log.getLastRow() - 1, 7).getValues().forEach(r => {
    if (String(r[3]).toLowerCase() !== 'add') return;
    const key = String(r[6] || 'Expense').trim() + '|' + String(r[2]).trim();
    counts[key] = (counts[key] || 0) + 1;
  });
  return counts;
}

function readRecent_(ss, n) {
  const log = ss.getSheetByName(LOG_SHEET);
  if (!log || log.getLastRow() < 2) return [];
  const count = Math.min(n, log.getLastRow() - 1);
  const start = log.getLastRow() - count + 1;
  const rows  = log.getRange(start, 1, count, 8).getValues();
  const tz    = ss.getSpreadsheetTimeZone();
  return rows.reverse().map(r => {
    const ts = r[0] instanceof Date ? r[0] : null;
    return {
      when:    ts ? Utilities.formatDate(ts, tz, 'd MMM, h:mm a') : String(r[0]),
      month:   String(r[1]),
      item:    String(r[2]),
      amount:  toNumber_(r[4]),
      section: String(r[6] || 'Expense'),
      year:    Number(r[7]) || (ts ? Number(Utilities.formatDate(ts, tz, 'yyyy')) : new Date().getFullYear())
    };
  });
}


/* ════════════════════════════════════════════════════════════ */

function toNumber_(v) {
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v).replace(/,/g, ''));
  return isNaN(n) ? 0 : n;
}
