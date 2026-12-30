/**
 * FEBIAS Finance Asset Register — Purchase Recorder (Google Apps Script backend)
 *
 * One tab per year ("2025", "2026", …), each with the same columns:
 * A Record ID | B Date Purchased | C Store Name | D Check # | E Sales Invoice # |
 * F Description | G Quantity | H Amount | I Destination | J Remarks | K Spread Sheet | L CR #1 | M CR #2
 *
 * - A record goes into the tab for the year of its Date Purchased (the tab is created automatically).
 * - The current year's tab is always created when the app opens.
 * - "Closed for the Year" adds a TOTAL row to that year's tab, locks it, and blocks new/edited records for that year.
 */

const CONFIG = {
  SPREADSHEET_ID: '1SjLjVz8w5LzCPGTesLE44c96DNd-n_-jVvt8iQeZCm4',
  LEGACY_SHEET: 'Sheet1',
  SETTINGS_SHEET: '_YearStatus',
  ID_PREFIX: 'FA',
  HEADERS: ['Record ID', 'Date Purchased', 'Store Name', 'Check #', 'Sales Invoice #',
            'Description', 'Quantity', 'Amount', 'Destination', 'Remarks', 'Spread Sheet', 'CR #1', 'CR #2'],
  STATUS_HEADERS: ['Year', 'Status', 'Closed On', 'Closed By', 'Records', 'Total Amount'],
  DATE_FORMAT: 'MM-dd-yyyy',
  AMOUNT_FORMAT: '"₱"#,##0.00',
  // column index (0-based) -> number format for each data row
  ROW_FORMATS: ['@', 'MM-dd-yyyy', '@', '@', '@', '@', '0', '"₱"#,##0.00', '@', '@', '@', '@', '@'],
  COL_WIDTHS: [110, 110, 200, 120, 130, 300, 75, 120, 200, 160, 140, 90, 90],
  HEADER_BG: '#22523c',
  TOTAL_BG: '#eaf5f1'
};

const COL = { ID: 0, DATE: 1, STORE: 2, CHECK: 3, SI: 4, DESC: 5, QTY: 6, AMOUNT: 7,
              DEST: 8, REMARKS: 9, SPREAD: 10, CR1: 11, CR2: 12 };
const colLetter_ = i => String.fromCharCode(65 + i); // 0 -> A (fine for up to 26 columns)
const NCOLS = CONFIG.HEADERS.length;
const ID_RE = /^[A-Z]+-\d{4}-\d+$/;

/* ───────────────────────── Web app entry points ───────────────────────── */

function doGet() {
  if (!isAuthorizedUser_()) {
    return HtmlService.createHtmlOutput('<p style="font-family:Arial;padding:24px">Please use the FEBIAS Asset Purchase Recorder web app link.</p>')
      .setTitle('FEBIAS · Asset Purchase Recorder');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('FEBIAS · Asset Purchase Recorder')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ───────────────────────── JSON API (used by the Render site) ─────────────────────────
 * POST {"key": "<API_KEY>", "fn": "getInitData", "args": []}
 * The key lives in Script Properties (menu: Purchase App → Show API key for Render).
 */
let API_CALL_ = false;
const API_FUNCS_ = { getInitData: getInitData, submitRecord: submitRecord, updateRecord: updateRecord,
                     deleteRecord: deleteRecord, closeYear: closeYear };

function doPost(e) {
  let out;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key || typeof body.key !== 'string' || body.key !== key) throw new Error('Unauthorized');
    const fn = API_FUNCS_[body.fn];
    if (!fn) throw new Error('Unknown function: ' + body.fn);
    API_CALL_ = true;
    out = { ok: true, result: fn.apply(null, Array.isArray(body.args) ? body.args : []) };
  } catch (err) {
    out = { ok: false, error: err && err.message ? err.message : String(err) };
  } finally {
    API_CALL_ = false;
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Signed-in FEBIAS users (Apps Script page) or a keyed API call (Render). */
function isAuthorizedUser_() {
  if (API_CALL_) return true;
  const email = Session.getActiveUser().getEmail();
  return !!email && /@febias\.edu\.ph$/i.test(email);
}
function assertUser_() {
  if (!isAuthorizedUser_()) throw new Error('Not authorized.');
}

function getApiKey_() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('API_KEY');
  if (!key) {
    key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    props.setProperty('API_KEY', key);
  }
  return key;
}

/* ───────────────────────── Spreadsheet menu ───────────────────────── */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Purchase App')
    .addItem('Show web app link', 'menuShowLink')
    .addItem('Show API key for Render', 'menuShowApiKey')
    .addItem('Reset API key', 'menuResetApiKey')
    .addSeparator()
    .addItem('Create this year\'s tab', 'menuSetup')
    .addItem('Reopen a closed year…', 'menuReopenYear')
    .addToUi();
}

function menuShowApiKey() {
  const key = getApiKey_();
  SpreadsheetApp.getUi().alert('API key for Render',
    'Copy this key and paste it into the API_KEY setting of the Render web service:\n\n' + key +
    '\n\nKeep it private.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function menuResetApiKey() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Reset API key?', 'The Render site will stop working until you paste the new key into Render.', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  PropertiesService.getScriptProperties().deleteProperty('API_KEY');
  menuShowApiKey();
}

function menuShowLink() {
  const url = ScriptApp.getService().getUrl();
  SpreadsheetApp.getUi().alert('Purchase App', url ? 'Web app link:\n\n' + url
    : 'The web app is not deployed yet. Use Deploy → New deployment → Web app in the Apps Script editor.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function menuSetup() {
  withLock_(() => ensureSetup_());
  SpreadsheetApp.getUi().alert('The ' + currentYear_() + ' tab is ready.');
}

function menuReopenYear() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('Reopen a closed year', 'Type the year to reopen (its tab is unlocked and its TOTAL row removed):', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  try {
    const out = reopenYear_(res.getResponseText().trim());
    ui.alert(out.year + ' reopened. Its records can be edited again.');
  } catch (e) {
    ui.alert('Could not reopen: ' + e.message);
  }
}

/* ───────────────────────── Helpers ───────────────────────── */

let SS_CACHE_ = null;
function ss_() { return SS_CACHE_ || (SS_CACHE_ = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)); }
function tz_() { return ss_().getSpreadsheetTimeZone() || 'Asia/Manila'; }
function currentYear_() { return Number(Utilities.formatDate(new Date(), tz_(), 'yyyy')); }
function isYearName_(name) { return /^\d{4}$/.test(String(name)); }

function formatYearSheet_(sh) {
  sh.getRange(1, 1, 1, NCOLS).setValues([CONFIG.HEADERS])
    .setFontWeight('bold').setBackground(CONFIG.HEADER_BG).setFontColor('#ffffff')
    .setWrap(true).setVerticalAlignment('middle');
  sh.setFrozenRows(1);
  CONFIG.COL_WIDTHS.forEach((w, i) => sh.setColumnWidth(i + 1, w));
  const rows = sh.getMaxRows() - 1;
  if (rows > 0) {
    sh.getRange(2, 1, rows, NCOLS)
      .setNumberFormats(Array.from({ length: rows }, () => CONFIG.ROW_FORMATS.slice()))
      .setVerticalAlignment('top').setWrap(true);
  }
}

/** Gets the tab for a year; creates it (in year order, same layout) when create is true. */
function yearSheet_(year, create) {
  const ss = ss_();
  const name = String(year);
  let sh = ss.getSheetByName(name);
  if (sh || !create) return sh;
  const sheets = ss.getSheets();
  let pos = -1, lastYearIdx = -1;
  sheets.forEach((s, i) => {
    if (!isYearName_(s.getName())) return;
    lastYearIdx = i;
    if (pos < 0 && Number(s.getName()) > Number(year)) pos = i;
  });
  if (pos < 0) pos = lastYearIdx + 1;
  sh = ss.insertSheet(name, pos);
  formatYearSheet_(sh);
  return sh;
}

/**
 * Makes sure the current year's tab exists. The first time, an empty "Sheet1"
 * with the same headers is renamed to the current year; records left in it are moved to their year tabs.
 */
function ensureSetup_() {
  const ss = ss_();
  const nowYear = currentYear_();
  const legacy = ss.getSheetByName(CONFIG.LEGACY_SHEET);
  if (legacy && String(legacy.getRange(1, 1).getValue()).trim() === 'Record ID') {
    const last = legacy.getLastRow();
    const rows = last >= 2 ? legacy.getRange(2, 1, last - 1, NCOLS).getValues().filter(r => ID_RE.test(String(r[COL.ID]))) : [];
    if (!rows.length && !ss.getSheetByName(String(nowYear))) {
      legacy.setName(String(nowYear));
      formatYearSheet_(legacy);
    } else if (rows.length) {
      rows.forEach(r => appendRow_(yearSheet_(yearOf_(r[COL.DATE]) || nowYear, true), r));
      ss.deleteSheet(legacy);
    }
  }
  if (!isClosed_(nowYear)) yearSheet_(nowYear, true);
  return migrateImportedPurchaseRecords_();
}

/**
 * Imports the 14-column workbook tab ("Purchase Records" / "PurchaseRecords")
 * into the annual tabs read by the web app. The source tab is preserved for audit.
 * This runs once, and exact receipt / row matching makes a retry safe if interrupted.
 */
function migrateImportedPurchaseRecords_() {
  const ss = ss_();
  const existing = readAll_(true);
  let migrated = 0;
  let skippedInvalidDate = 0;
  const skippedDateRows = [];

  const normalizeHeader = value => String(value == null ? '' : value)
    .toLowerCase().replace(/[^a-z0-9]/g, '');

  const expectedHeaders = CONFIG.HEADERS.map(normalizeHeader);

  const dateString = value => {
    if (value instanceof Date && !isNaN(value.getTime())) {
      return Utilities.formatDate(value, tz_(), 'yyyy-MM-dd');
    }
    if (typeof value === 'number' && isFinite(value)) {
      const serialDate = new Date(Date.UTC(1899, 11, 30) + Math.round(value) * 86400000);
      return Utilities.formatDate(serialDate, tz_(), 'yyyy-MM-dd');
    }
    const text = clean_(value);
    if (/^\d{4}-\d{2}-\d{2}$/.test(text)) return text;
    const m = text.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
    if (m) return m[3] + '-' + String(m[1]).padStart(2, '0') + '-' + String(m[2]).padStart(2, '0');
    throw new Error('Unrecognized purchase date: ' + text);
  };

  const quantityValue = value => {
    if (typeof value === 'number' && isFinite(value)) return Math.round(value);
    const nums = String(value == null ? '' : value).match(/\d+(?:\.\d+)?/g) || [];
    return Math.round(nums.reduce((sum, n) => sum + Number(n), 0));
  };

  const amountValue = value => {
    if (typeof value === 'number' && isFinite(value)) return value;
    const raw = clean_(value);
    if (!raw) return 0;
    // The source has one USD purchase. Never silently convert USD into PHP.
    if (raw.indexOf('$') >= 0 && raw.indexOf('₱') < 0 && !/PHP/i.test(raw)) return 0;

    return raw.split(/[;\n]/).reduce((sum, part) => {
      const parenthesized = part.match(/\(([^()]*)\)/);
      const parseNumbers = text => (text.match(/(?:₱|PHP|P)\s*[\d,]+(?:\.\d{1,2})?/gi) || [])
        .map(token => {
          const number = token.replace(/^[^0-9]*/, '').replace(/,/g, '');
          return Number(number) || 0;
        });

      if (parenthesized) {
        const before = parseNumbers(part.slice(0, part.indexOf('(')));
        const total = parseNumbers(parenthesized[1]);
        const base = before.length > 1 ? before.slice(0, -1).reduce((a, b) => a + b, 0) : 0;
        return sum + base + (total.length ? total[total.length - 1] : 0);
      }
      return sum + parseNumbers(part).reduce((a, b) => a + b, 0);
    }, 0);
  };

  ss.getSheets().forEach(sh => {
    const yearName = sh.getName();
    if (!isYearName_(yearName)) return;

    const header = sh.getRange(1, 1, 1, NCOLS).getValues()[0].map(normalizeHeader);
    if (expectedHeaders.some((name, i) => header[i] !== name)) return;

    const year = Number(yearName);
    const last = sh.getLastRow();
    if (last < 2) return;

    for (let rowNum = 2; rowNum <= last; rowNum++) {
      const sourceRow = sh.getRange(rowNum, 1, 1, NCOLS).getValues()[0];
      if (!sourceRow.some(cell => String(cell == null ? '' : cell).trim() !== '')) continue;

      const oldId = clean_(sourceRow[COL.ID]);
      if (ID_RE.test(oldId)) continue;

      // Ignore incomplete rows before attempting date parsing. A single blank or
      // malformed date must never prevent the entire recorder from opening.
      const store = clean_(sourceRow[COL.STORE]);
      const description = clean_(sourceRow[COL.DESC]);
      const destination = clean_(sourceRow[COL.DEST]);
      if (!store || !description || !destination) continue;

      let normalizedDate;
      try {
        normalizedDate = dateString(sourceRow[COL.DATE]);
      } catch (err) {
        skippedInvalidDate++;
        skippedDateRows.push(yearName + '!row ' + rowNum);
        console.warn(
          '[migration] Skipped ' + yearName + '!row ' + rowNum +
          ' because its purchase date is blank or unrecognized. ' +
          'The original row was preserved. ' + (err && err.message ? err.message : '')
        );
        continue;
      }

      const rawAmount = sourceRow[COL.AMOUNT];
      const rawAmountText = clean_(rawAmount);
      const isUsd = rawAmountText.indexOf('$') >= 0
        && rawAmountText.indexOf('₱') < 0 && !/PHP/i.test(rawAmountText);
      const remarks = clean_(sourceRow[COL.REMARKS]);

      const data = {
        date: normalizedDate,
        store: store,
        check: clean_(sourceRow[COL.CHECK]),
        si: clean_(sourceRow[COL.SI]),
        description: description,
        quantity: quantityValue(sourceRow[COL.QTY]),
        amount: amountValue(rawAmount),
        destination: destination,
        remarks: isUsd
          ? [remarks, 'Source amount ' + rawAmountText + ' (USD); PHP equivalent was not provided, so no conversion was assumed.'].filter(Boolean).join('; ')
          : remarks,
        spread: clean_(sourceRow[COL.SPREAD]),
        cr1: clean_(sourceRow[COL.CR1]),
        cr2: clean_(sourceRow[COL.CR2])
      };

      const v = validate_(data);
      if (isClosed_(year)) throw new Error('Cannot normalize imported records because ' + year + ' is closed.');

      const id = nextId_(year, existing);
      const normalizedRow = toRow_(id, v);
      const targetRange = sh.getRange(rowNum, 1, 1, NCOLS);
      formatRows_(targetRange);
      targetRange.setValues([normalizedRow]);

      existing.push({ r: normalizedRow, rowNum: rowNum, sheet: sh, year: year, closed: false });
      migrated++;
    }
  });

  if (migrated) {
    console.log('[migration] Normalized ' + migrated + ' existing purchase rows in the annual sheet(s).');
  }
  if (skippedInvalidDate) {
    console.warn(
      '[migration] ' + skippedInvalidDate +
      ' imported row(s) were left unchanged because their purchase date is blank or unrecognized: ' +
      skippedDateRows.join(', ')
    );
  }
  return {
    migrated: migrated,
    skippedInvalidDate: skippedInvalidDate,
    skippedDateRows: skippedDateRows.slice(0, 10)
  };
}
function statusSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(CONFIG.SETTINGS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SETTINGS_SHEET);
    sh.getRange(1, 1, 1, CONFIG.STATUS_HEADERS.length).setValues([CONFIG.STATUS_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.hideSheet();
  }
  return sh;
}

/** {2025: {status:'Closed', closedOn:'…', closedBy:'…', count, total, row}} */
let STATUS_CACHE_ = null;
function yearStatusMap_() {
  if (STATUS_CACHE_) return STATUS_CACHE_;
  const sh = statusSheet_();
  const last = sh.getLastRow();
  const map = {};
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, CONFIG.STATUS_HEADERS.length).getValues().forEach((r, i) => {
      const y = String(r[0]).trim();
      if (!y) return;
      map[y] = {
        status: String(r[1] || 'Open'),
        closedOn: r[2] instanceof Date ? Utilities.formatDate(r[2], tz_(), 'MMM d, yyyy h:mm a') : String(r[2] || ''),
        closedBy: String(r[3] || ''),
        count: Number(r[4]) || 0,
        total: Number(r[5]) || 0,
        row: i + 2
      };
    });
  }
  return (STATUS_CACHE_ = map);
}

function isClosed_(year) {
  const s = yearStatusMap_()[String(year)];
  return !!s && s.status === 'Closed';
}

function parseDate_(str) {
  if (!str) throw new Error('Date Purchased is required.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(str))) throw new Error('Invalid date: ' + str);
  return Utilities.parseDate(str + ' 12:00', tz_(), 'yyyy-MM-dd HH:mm');
}

function yearOf_(d) {
  return d instanceof Date ? Number(Utilities.formatDate(d, tz_(), 'yyyy')) : null;
}

function clean_(v) { return v == null ? '' : String(v).trim(); }

/** Converts a sheet row into a plain object that google.script.run can return (no Date objects). */
function rowToObj_(r, rowNum, year) {
  const d = r[COL.DATE];
  return {
    row: rowNum,
    id: String(r[COL.ID]),
    date: d instanceof Date ? Utilities.formatDate(d, tz_(), 'yyyy-MM-dd') : String(d || ''),
    dateDisplay: d instanceof Date ? Utilities.formatDate(d, tz_(), CONFIG.DATE_FORMAT) : String(d || ''),
    year: year || yearOf_(d),
    store: String(r[COL.STORE]), check: String(r[COL.CHECK]), si: String(r[COL.SI]),
    description: String(r[COL.DESC]), quantity: Number(r[COL.QTY]) || 0, amount: Number(r[COL.AMOUNT]) || 0,
    destination: String(r[COL.DEST]), remarks: String(r[COL.REMARKS]), spread: String(r[COL.SPREAD]),
    cr1: String(r[COL.CR1]), cr2: String(r[COL.CR2])
  };
}

/** Every record row in every year tab: {r, rowNum, sheet, year, closed}. */
function readAll_(includeClosed) {
  const status = yearStatusMap_();
  const out = [];
  ss_().getSheets().forEach(sh => {
    const name = sh.getName();
    if (!isYearName_(name)) return;
    const closed = !!status[name] && status[name].status === 'Closed';
    if (closed && !includeClosed) return;
    const last = sh.getLastRow();
    if (last < 2) return;
    sh.getRange(2, 1, last - 1, NCOLS).getValues().forEach((r, i) => {
      if (ID_RE.test(String(r[COL.ID]))) out.push({ r: r, rowNum: i + 2, sheet: sh, year: Number(name), closed: closed });
    });
  });
  return out;
}

function validate_(data) {
  const out = {
    date: parseDate_(data.date),
    store: clean_(data.store), check: clean_(data.check), si: clean_(data.si),
    description: clean_(data.description), destination: clean_(data.destination),
    remarks: clean_(data.remarks), spread: clean_(data.spread), cr1: clean_(data.cr1), cr2: clean_(data.cr2),
    quantity: Number(data.quantity), amount: Number(data.amount)
  };
  const missing = [];
  if (!out.store) missing.push('Store Name');
  if (!out.description) missing.push('Description');
  if (!out.destination) missing.push('Destination');
  if (missing.length) throw new Error('Please fill in: ' + missing.join(', '));
  if (!isFinite(out.quantity) || out.quantity <= 0) throw new Error('Quantity must be greater than 0.');
  if (!isFinite(out.amount) || out.amount < 0) throw new Error('Amount must be a valid number.');
  return out;
}

function toRow_(id, v) {
  const r = new Array(NCOLS).fill('');
  r[COL.ID] = id; r[COL.DATE] = v.date; r[COL.STORE] = v.store; r[COL.CHECK] = v.check;
  r[COL.SI] = v.si; r[COL.DESC] = v.description; r[COL.QTY] = v.quantity;
  r[COL.AMOUNT] = v.amount; r[COL.DEST] = v.destination; r[COL.REMARKS] = v.remarks;
  r[COL.SPREAD] = v.spread; r[COL.CR1] = v.cr1; r[COL.CR2] = v.cr2;
  return r;
}

function formatRows_(range) {
  const n = range.getNumRows();
  if (n < 1) return;
  range.setNumberFormats(Array.from({ length: n }, () => CONFIG.ROW_FORMATS.slice()))
       .setVerticalAlignment('top').setWrap(true);
}

function appendRow_(sh, row) {
  const rowNum = Math.max(sh.getLastRow(), 1) + 1;
  const range = sh.getRange(rowNum, 1, 1, NCOLS);
  formatRows_(range);
  range.setValues([row]);
  return rowNum;
}

/**
 * Keeps a year tab in the same order as the web app (Date Purchased, then Record ID), so a
 * back-dated record sits beside the others from that date instead of at the bottom.
 * The record is already saved at this point, so a sorting problem is logged and never fails the save.
 */
function sortYearSheet_(sh) {
  try {
    const last = sh.getLastRow();
    if (last < 3) return;
    // Rows without a Record ID (notes, totals, unfinished imports) must stay where they are.
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    if (ids.some(r => !ID_RE.test(String(r[0])))) return;
    sh.getRange(2, 1, last - 1, NCOLS).sort([
      { column: COL.DATE + 1, ascending: true },
      { column: COL.ID + 1, ascending: true }
    ]);
  } catch (err) {
    console.warn('[sort] ' + sh.getName() + ' was not sorted: ' + (err && err.message ? err.message : err));
  }
}

function nextId_(year, rows) {
  const prefix = CONFIG.ID_PREFIX + '-' + year + '-';
  let max = 0;
  rows.forEach(x => {
    const id = String(x.r[COL.ID]);
    if (id.indexOf(prefix) === 0) max = Math.max(max, Number(id.slice(prefix.length)) || 0);
  });
  return prefix + String(max + 1).padStart(4, '0');
}

function findDuplicates_(v, rows, excludeId) {
  const hits = [];
  rows.forEach(x => {
    const o = rowToObj_(x.r, x.rowNum, x.year);
    if (excludeId && o.id === excludeId) return;
    const sameStore = o.store.toLowerCase() === v.store.toLowerCase();
    if (v.si && o.si && o.si.toLowerCase() === v.si.toLowerCase() && sameStore) hits.push(o.id + ' (same Sales Invoice #)');
  });
  return hits;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('The sheet is busy. Please try again in a few seconds.');
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ───────────────────────── API called from the web app ───────────────────────── */

function getInitData() {
  assertUser_();
  const migration = withLock_(() => ensureSetup_());
  const status = yearStatusMap_();
  const rows = readAll_(false);
  const records = rows.map(x => rowToObj_(x.r, x.rowNum, x.year));
  const nowYear = currentYear_();

  const years = {};
  const touch = y => { if (y && !years[y]) years[y] = { year: y, status: 'Open', count: 0, total: 0, closedOn: '', closedBy: '' }; };
  ss_().getSheets().forEach(sh => { if (isYearName_(sh.getName())) touch(Number(sh.getName())); });
  if (!isClosed_(nowYear)) touch(nowYear);
  records.forEach(o => { touch(o.year); years[o.year].count++; years[o.year].total += o.amount; });
  Object.keys(status).forEach(y => {
    const s = status[y];
    if (s.status !== 'Closed') return;
    touch(Number(y));
    Object.assign(years[Number(y)], { status: 'Closed', count: s.count, total: s.total, closedOn: s.closedOn, closedBy: s.closedBy });
  });

  // Suggestions for Store / Destination from every year tab
  const stores = new Set(), dests = new Set();
  readAll_(true).forEach(x => {
    if (x.r[COL.STORE]) stores.add(String(x.r[COL.STORE]));
    if (x.r[COL.DEST]) dests.add(String(x.r[COL.DEST]));
  });

  return {
    records: records,
    years: Object.keys(years).map(k => years[k]).sort((a, b) => b.year - a.year),
    stores: Array.from(stores).sort(),
    destinations: Array.from(dests).sort(),
    today: Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'),
    sheetUrl: ss_().getUrl(),
    migration: migration || { migrated: 0, skippedInvalidDate: 0, skippedDateRows: [] }
  };
}

function submitRecord(data, force) {
  assertUser_();
  return withLock_(() => {
    const v = validate_(data);
    const year = yearOf_(v.date);
    if (isClosed_(year)) throw new Error(year + ' is already closed. No more entries can be added for that year.');
    const rows = readAll_(true);
    if (!force) {
      const dup = findDuplicates_(v, rows);
      if (dup.length) return { duplicate: true, matches: dup };
    }
    const id = nextId_(year, rows);
    const sheet = yearSheet_(year, true);
    appendRow_(sheet, toRow_(id, v));
    sortYearSheet_(sheet);
    return { ok: true, id: id };
  });
}

function updateRecord(id, data, force) {
  assertUser_();
  return withLock_(() => {
    const v = validate_(data);
    const rows = readAll_(true);
    const hit = rows.find(x => String(x.r[COL.ID]) === id);
    if (!hit) throw new Error('Record ' + id + ' was not found.');
    const newYear = yearOf_(v.date);
    if (hit.closed || isClosed_(newYear)) throw new Error('That year is closed. Closed records can no longer be edited.');
    if (!force) {
      const dup = findDuplicates_(v, rows, id);
      if (dup.length) return { duplicate: true, matches: dup };
    }
    if (newYear === hit.year) {
      const range = hit.sheet.getRange(hit.rowNum, 1, 1, NCOLS);
      formatRows_(range);
      range.setValues([toRow_(id, v)]); // keeps the original Record ID
      sortYearSheet_(hit.sheet);
    } else {
      // Date moved to another year: move the row to that year's tab (Record ID stays the same)
      const target = yearSheet_(newYear, true);
      appendRow_(target, toRow_(id, v));
      hit.sheet.deleteRow(hit.rowNum);
      sortYearSheet_(target);
    }
    return { ok: true, id: id };
  });
}

function deleteRecord(id) {
  assertUser_();
  return withLock_(() => {
    const hit = readAll_(true).find(x => String(x.r[COL.ID]) === id);
    if (!hit) throw new Error('Record ' + id + ' was not found.');
    if (hit.closed) throw new Error('That year is closed.');
    hit.sheet.deleteRow(hit.rowNum);
    return { ok: true, id: id };
  });
}

/** Marks a year as done: adds a TOTAL row to its tab, locks the tab, and blocks changes for that year. */
function closeYear(year) {
  assertUser_();
  year = Number(year);
  if (!year || year < 2000 || year > 2100) throw new Error('Invalid year.');
  return withLock_(() => {
    if (isClosed_(year)) throw new Error(year + ' is already closed.');
    const tab = yearSheet_(year, true);
    const recs = readAll_(true).filter(x => x.year === year);
    const total = recs.reduce((s, x) => s + (Number(x.r[COL.AMOUNT]) || 0), 0);

    // 1) TOTAL row right under the data
    const last = Math.max(tab.getLastRow(), 1);
    const totalRow = last + 1;
    const totalRange = tab.getRange(totalRow, 1, 1, NCOLS);
    totalRange.clearContent().setNumberFormat('@');
    tab.getRange(totalRow, COL.DESC + 1).setValue('TOTAL');
    tab.getRange(totalRow, COL.QTY + 1).setNumberFormat('0').setFormula(last >= 2 ? '=SUM(' + colLetter_(COL.QTY) + '2:' + colLetter_(COL.QTY) + last + ')' : '=0');
    tab.getRange(totalRow, COL.AMOUNT + 1).setNumberFormat(CONFIG.AMOUNT_FORMAT).setFormula(last >= 2 ? '=SUM(' + colLetter_(COL.AMOUNT) + '2:' + colLetter_(COL.AMOUNT) + last + ')' : '=0');
    totalRange.setFontWeight('bold').setBackground(CONFIG.TOTAL_BG);
    tab.getRange(totalRow + 2, 1).setNumberFormat('@')
       .setValue('Closed on ' + Utilities.formatDate(new Date(), tz_(), 'MMM d, yyyy h:mm a') + ' — records are locked.')
       .setFontStyle('italic').setFontColor('#777777').setWrap(false);

    // 2) Lock the tab
    const prot = tab.protect().setDescription('Closed year ' + year);
    const me = Session.getEffectiveUser();
    prot.addEditor(me);
    prot.removeEditors(prot.getEditors().filter(u => u.getEmail() !== me.getEmail()));
    if (prot.canDomainEdit()) prot.setDomainEdit(false);
    tab.setTabColor('#9aa5a0');

    // 3) Record status
    const st = statusSheet_();
    const map = yearStatusMap_();
    const by = Session.getActiveUser().getEmail() || me.getEmail();
    const target = map[String(year)] ? map[String(year)].row : st.getLastRow() + 1;
    st.getRange(target, 1, 1, CONFIG.STATUS_HEADERS.length).setValues([[String(year), 'Closed', new Date(), by, recs.length, total]]);
    STATUS_CACHE_ = null;

    // Prepare the next accounting year immediately after closing this one.
    // Existing next-year tabs are preserved; closed next years are not reopened.
    const nextYear = year + 1;
    const nextYearCreated = !isClosed_(nextYear) && !ss_().getSheetByName(String(nextYear));
    if (!isClosed_(nextYear)) yearSheet_(nextYear, true);

    return {
      ok: true,
      year: year,
      count: recs.length,
      total: total,
      nextYear: nextYear,
      nextYearCreated: nextYearCreated
    };
  });
}

function reopenYear_(year) {
  year = Number(year);
  return withLock_(() => {
    const map = yearStatusMap_();
    if (!map[String(year)] || map[String(year)].status !== 'Closed') throw new Error(year + ' is not closed.');
    const tab = yearSheet_(year, false);
    if (tab) {
      tab.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
      tab.setTabColor(null);
      // Remove the TOTAL row and the "Closed on …" note (rows with no Record ID at the bottom)
      const last = tab.getLastRow();
      if (last >= 2) {
        const vals = tab.getRange(2, 1, last - 1, NCOLS).getValues();
        for (let i = vals.length - 1; i >= 0; i--) {
          const isTotal = !String(vals[i][COL.ID]) && String(vals[i][COL.DESC]) === 'TOTAL';
          const isNote = /^Closed on /.test(String(vals[i][COL.ID]));
          if (isTotal || isNote) tab.deleteRow(i + 2);
        }
      }
    }
    statusSheet_().getRange(map[String(year)].row, 2, 1, 3).setValues([['Open', '', '']]);
    STATUS_CACHE_ = null;
    return { year: year };
  });
}
