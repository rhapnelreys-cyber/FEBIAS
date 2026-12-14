/**
 * Finance Asset Register — Purchase Recorder (Google Apps Script web app)
 *
 * Sheet layout (Sheet1):
 * A Record ID | B Date Purchased | C Store Name | D Check # | E Sales Invoice # | F OR # |
 * G Description | H Quantity | I Amount | J Destination | K Remarks | L Spread Sheet | M CR #1 | N CR #2
 *
 * "Close Year" moves every record of that year into its own tab (e.g. "2026"),
 * adds a total row, locks the tab, and blocks any new entries dated in that year.
 */

const CONFIG = {
  SPREADSHEET_ID: '1SjLjVz8w5LzCPGTesLE44c96DNd-n_-jVvt8iQeZCm4',
  MAIN_SHEET: 'Sheet1',
  SETTINGS_SHEET: '_YearStatus',
  ID_PREFIX: 'FA',
  HEADERS: ['Record ID', 'Date Purchased', 'Store Name', 'Check #', 'Sales Invoice #', 'OR #',
            'Description', 'Quantity', 'Amount', 'Destination', 'Remarks', 'Spread Sheet', 'CR #1', 'CR #2'],
  STATUS_HEADERS: ['Year', 'Status', 'Closed On', 'Closed By', 'Records', 'Total Amount'],
  DATE_FORMAT: 'MM-dd-yyyy',
  AMOUNT_FORMAT: '"₱"#,##0.00',
  // column index (0-based) -> number format for each data row
  ROW_FORMATS: ['@', 'MM-dd-yyyy', '@', '@', '@', '@', '@', '0', '"₱"#,##0.00', '@', '@', '@', '@', '@']
};

const COL = { ID: 0, DATE: 1, STORE: 2, CHECK: 3, SI: 4, OR: 5, DESC: 6, QTY: 7, AMOUNT: 8,
              DEST: 9, REMARKS: 10, SPREAD: 11, CR1: 12, CR2: 13 };
const NCOLS = CONFIG.HEADERS.length;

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

function menuShowApiKey() {
  const key = getApiKey_();
  const html = '<div style="font-family:Arial;font-size:13px">' +
    '<p>Paste this into the <b>API_KEY</b> setting of the Render web service:</p>' +
    '<input style="width:100%;padding:8px;font-family:monospace" readonly value="' + key + '" onclick="this.select()">' +
    '<p style="color:#777">Keep it private. Anyone with this key and the Apps Script link can read and write records.</p></div>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(520).setHeight(170), 'API key for Render');
}

function menuResetApiKey() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Reset API key?', 'The Render site will stop working until you paste the new key into Render.', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  PropertiesService.getScriptProperties().deleteProperty('API_KEY');
  menuShowApiKey();
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Purchase App')
    .addItem('Show web app link', 'menuShowLink')
    .addItem('Show API key for Render', 'menuShowApiKey')
    .addItem('Reset API key', 'menuResetApiKey')
    .addSeparator()
    .addItem('Reopen a closed year…', 'menuReopenYear')
    .addToUi();
}

/* ───────────────────────── Helpers ───────────────────────── */

function ss_() { return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID); }
function tz_() { return ss_().getSpreadsheetTimeZone() || 'Asia/Manila'; }

function mainSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(CONFIG.MAIN_SHEET);
  if (!sh) {
    sh = ss.getSheets().find(s => String(s.getRange(1, 1).getValue()).trim() === 'Record ID');
  }
  if (!sh) {
    sh = ss.insertSheet(CONFIG.MAIN_SHEET, 0);
  }
  const head = sh.getRange(1, 1, 1, NCOLS).getValues()[0];
  if (head.join('|') !== CONFIG.HEADERS.join('|')) {
    sh.getRange(1, 1, 1, NCOLS).setValues([CONFIG.HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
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
function yearStatusMap_() {
  const sh = statusSheet_();
  const last = sh.getLastRow();
  const map = {};
  if (last < 2) return map;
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
  return map;
}

function isClosed_(year) {
  const s = yearStatusMap_()[String(year)];
  return !!s && s.status === 'Closed';
}

function parseDate_(str) {
  if (!str) throw new Error('Date Purchased is required.');
  const m = String(str).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) throw new Error('Invalid date: ' + str);
  return Utilities.parseDate(str + ' 12:00', tz_(), 'yyyy-MM-dd HH:mm');
}

function yearOf_(d) {
  return d instanceof Date ? Number(Utilities.formatDate(d, tz_(), 'yyyy')) : null;
}

function clean_(v) { return v == null ? '' : String(v).trim(); }

/** Converts a sheet row into a plain object that google.script.run can return (no Date objects). */
function rowToObj_(r, rowNum) {
  const d = r[COL.DATE];
  return {
    row: rowNum,
    id: String(r[COL.ID]),
    date: d instanceof Date ? Utilities.formatDate(d, tz_(), 'yyyy-MM-dd') : String(d || ''),
    dateDisplay: d instanceof Date ? Utilities.formatDate(d, tz_(), CONFIG.DATE_FORMAT) : String(d || ''),
    year: yearOf_(d),
    store: String(r[COL.STORE]), check: String(r[COL.CHECK]), si: String(r[COL.SI]), or: String(r[COL.OR]),
    description: String(r[COL.DESC]), quantity: Number(r[COL.QTY]) || 0, amount: Number(r[COL.AMOUNT]) || 0,
    destination: String(r[COL.DEST]), remarks: String(r[COL.REMARKS]), spread: String(r[COL.SPREAD]),
    cr1: String(r[COL.CR1]), cr2: String(r[COL.CR2])
  };
}

function readMain_() {
  const sh = mainSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, NCOLS).getValues()
    .map((r, i) => ({ r, rowNum: i + 2 }))
    .filter(x => String(x.r[COL.ID]).trim() !== '' || x.r[COL.DATE] !== '');
}

function validate_(data) {
  const d = parseDate_(data.date);
  const out = {
    date: d,
    store: clean_(data.store), check: clean_(data.check), si: clean_(data.si), or: clean_(data.or),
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
  r[COL.SI] = v.si; r[COL.OR] = v.or; r[COL.DESC] = v.description; r[COL.QTY] = v.quantity;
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
    const o = rowToObj_(x.r, x.rowNum);
    if (excludeId && o.id === excludeId) return;
    const sameStore = o.store.toLowerCase() === v.store.toLowerCase();
    if (v.si && o.si && o.si.toLowerCase() === v.si.toLowerCase() && sameStore) hits.push(o.id + ' (same Sales Invoice #)');
    else if (v.or && o.or && o.or.toLowerCase() === v.or.toLowerCase() && sameStore) hits.push(o.id + ' (same OR #)');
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
  const rows = readMain_();
  const status = yearStatusMap_();
  const records = rows.map(x => rowToObj_(x.r, x.rowNum));
  const nowYear = Number(Utilities.formatDate(new Date(), tz_(), 'yyyy'));

  const years = {};
  const touch = y => { if (y && !years[y]) years[y] = { year: y, status: 'Open', count: 0, total: 0, closedOn: '', closedBy: '' }; };
  touch(nowYear);
  records.forEach(o => { touch(o.year); if (o.year) { years[o.year].count++; years[o.year].total += o.amount; } });
  Object.keys(status).forEach(y => {
    const s = status[y];
    touch(Number(y));
    if (s.status === 'Closed') Object.assign(years[Number(y)], { status: 'Closed', count: s.count, total: s.total, closedOn: s.closedOn, closedBy: s.closedBy });
  });

  // Suggestions for Store / Destination from every sheet in this file
  const stores = new Set(), dests = new Set();
  records.forEach(o => { if (o.store) stores.add(o.store); if (o.destination) dests.add(o.destination); });
  ss_().getSheets().forEach(sh => {
    if (!/^\d{4}$/.test(sh.getName()) || sh.getLastRow() < 2) return;
    sh.getRange(2, COL.STORE + 1, sh.getLastRow() - 1, 1).getValues().forEach(r => r[0] && r[0] !== 'TOTAL' && stores.add(String(r[0])));
    sh.getRange(2, COL.DEST + 1, sh.getLastRow() - 1, 1).getValues().forEach(r => r[0] && dests.add(String(r[0])));
  });

  return {
    records: records,
    years: Object.keys(years).map(k => years[k]).sort((a, b) => b.year - a.year),
    stores: Array.from(stores).sort(),
    destinations: Array.from(dests).sort(),
    today: Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'),
    sheetUrl: ss_().getUrl()
  };
}

function submitRecord(data, force) {
  assertUser_();
  return withLock_(() => {
    const v = validate_(data);
    const year = yearOf_(v.date);
    if (isClosed_(year)) throw new Error(year + ' is already closed. No more entries can be added for that year.');
    const rows = readMain_();
    if (!force) {
      const dup = findDuplicates_(v, rows);
      if (dup.length) return { duplicate: true, matches: dup };
    }
    const sh = mainSheet_();
    const id = nextId_(year, rows);
    const rowNum = Math.max(sh.getLastRow(), 1) + 1;
    const range = sh.getRange(rowNum, 1, 1, NCOLS);
    formatRows_(range);
    range.setValues([toRow_(id, v)]);
    return { ok: true, id: id };
  });
}

function updateRecord(id, data, force) {
  assertUser_();
  return withLock_(() => {
    const v = validate_(data);
    const rows = readMain_();
    const hit = rows.find(x => String(x.r[COL.ID]) === id);
    if (!hit) throw new Error('Record ' + id + ' was not found (its year may already be closed).');
    const oldYear = yearOf_(hit.r[COL.DATE]);
    const newYear = yearOf_(v.date);
    if (isClosed_(oldYear) || isClosed_(newYear)) throw new Error('That year is closed. Closed records can no longer be edited.');
    if (!force) {
      const dup = findDuplicates_(v, rows, id);
      if (dup.length) return { duplicate: true, matches: dup };
    }
    const range = mainSheet_().getRange(hit.rowNum, 1, 1, NCOLS);
    formatRows_(range);
    range.setValues([toRow_(id, v)]); // keeps the original Record ID
    return { ok: true, id: id };
  });
}

function deleteRecord(id) {
  assertUser_();
  return withLock_(() => {
    const hit = readMain_().find(x => String(x.r[COL.ID]) === id);
    if (!hit) throw new Error('Record ' + id + ' was not found.');
    if (isClosed_(yearOf_(hit.r[COL.DATE]))) throw new Error('That year is closed.');
    mainSheet_().deleteRow(hit.rowNum);
    return { ok: true, id: id };
  });
}

/** Marks a year as done: archives its records into a locked tab named after the year. */
function closeYear(year) {
  assertUser_();
  year = Number(year);
  if (!year || year < 2000 || year > 2100) throw new Error('Invalid year.');
  return withLock_(() => {
    if (isClosed_(year)) throw new Error(year + ' is already closed.');
    const ss = ss_();
    const main = mainSheet_();
    const all = readMain_();
    const take = all.filter(x => yearOf_(x.r[COL.DATE]) === year)
                    .sort((a, b) => a.r[COL.DATE] - b.r[COL.DATE] || String(a.r[COL.ID]).localeCompare(String(b.r[COL.ID])));
    const keep = all.filter(x => yearOf_(x.r[COL.DATE]) !== year);
    const total = take.reduce((s, x) => s + (Number(x.r[COL.AMOUNT]) || 0), 0);

    // 1) Write the year tab
    let tab = ss.getSheetByName(String(year));
    if (tab) {
      tab.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
      tab.clear();
    } else {
      tab = ss.insertSheet(String(year), ss.getSheets().length);
    }
    tab.getRange(1, 1, 1, NCOLS).setValues([CONFIG.HEADERS])
       .setFontWeight('bold').setBackground('#22523c').setFontColor('#ffffff').setWrap(true);
    tab.setFrozenRows(1);
    if (take.length) {
      const body = tab.getRange(2, 1, take.length, NCOLS);
      formatRows_(body);
      body.setValues(take.map(x => x.r));
    }
    const totalRow = take.length + 2;
    tab.getRange(totalRow, COL.DESC + 1).setValue('TOTAL');
    tab.getRange(totalRow, COL.QTY + 1).setFormula(take.length ? '=SUM(H2:H' + (totalRow - 1) + ')' : '0');
    tab.getRange(totalRow, COL.AMOUNT + 1).setFormula(take.length ? '=SUM(I2:I' + (totalRow - 1) + ')' : '0')
       .setNumberFormat(CONFIG.AMOUNT_FORMAT);
    tab.getRange(totalRow, 1, 1, NCOLS).setFontWeight('bold').setBackground('#eaf5f1');
    tab.getRange(totalRow + 2, 1).setValue('Closed on ' + Utilities.formatDate(new Date(), tz_(), 'MMM d, yyyy h:mm a') +
                                           ' — records are locked.').setFontStyle('italic').setFontColor('#777777');
    [110, 105, 200, 110, 120, 100, 300, 75, 120, 200, 160, 140, 90, 90].forEach((w, i) => tab.setColumnWidth(i + 1, w));

    // 2) Lock it
    const prot = tab.protect().setDescription('Closed year ' + year);
    const me = Session.getEffectiveUser();
    prot.addEditor(me);
    prot.removeEditors(prot.getEditors().filter(u => u.getEmail() !== me.getEmail()));
    if (prot.canDomainEdit()) prot.setDomainEdit(false);

    // 3) Remove those rows from the working sheet (rewrite the rest)
    const last = main.getLastRow();
    if (last >= 2) main.getRange(2, 1, last - 1, NCOLS).clearContent();
    if (keep.length) {
      const r = main.getRange(2, 1, keep.length, NCOLS);
      formatRows_(r);
      r.setValues(keep.map(x => x.r));
    }

    // 4) Record status
    const st = statusSheet_();
    const map = yearStatusMap_();
    const by = Session.getActiveUser().getEmail() || me.getEmail();
    const rowVals = [[String(year), 'Closed', new Date(), by, take.length, total]];
    const target = map[String(year)] ? map[String(year)].row : st.getLastRow() + 1;
    st.getRange(target, 1, 1, CONFIG.STATUS_HEADERS.length).setValues(rowVals);

    return { ok: true, year: year, count: take.length, total: total };
  });
}

/* ───────────────────────── Spreadsheet menu (owner tools) ───────────────────────── */

function menuShowLink() {
  const url = ScriptApp.getService().getUrl();
  const html = url
    ? '<p style="font-family:Arial">Web app link:</p><p><a href="' + url + '" target="_blank" style="font-family:Arial">' + url + '</a></p>'
    : '<p style="font-family:Arial">The web app is not deployed yet. Use Deploy → New deployment → Web app in the Apps Script editor.</p>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(520).setHeight(140), 'Purchase App');
}

function menuReopenYear() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('Reopen a closed year', 'Type the year to reopen (its records go back to Sheet1 and can be edited again):', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  try {
    const out = reopenYear_(res.getResponseText().trim());
    ui.alert(out.year + ' reopened. ' + out.count + ' record(s) moved back to ' + CONFIG.MAIN_SHEET + '.');
  } catch (e) {
    ui.alert('Could not reopen: ' + e.message);
  }
}

function reopenYear_(year) {
  year = Number(year);
  return withLock_(() => {
    const map = yearStatusMap_();
    if (!map[String(year)] || map[String(year)].status !== 'Closed') throw new Error(year + ' is not closed.');
    const ss = ss_();
    const tab = ss.getSheetByName(String(year));
    let rows = [];
    if (tab && tab.getLastRow() >= 2) {
      rows = tab.getRange(2, 1, tab.getLastRow() - 1, NCOLS).getValues()
                .filter(r => /^[A-Z]+-\d{4}-\d+$/.test(String(r[COL.ID])));
    }
    if (rows.length) {
      const main = mainSheet_();
      const r = main.getRange(main.getLastRow() + 1, 1, rows.length, NCOLS);
      formatRows_(r);
      r.setValues(rows);
    }
    if (tab) {
      tab.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
      ss.deleteSheet(tab);
    }
    statusSheet_().getRange(map[String(year)].row, 2, 1, 3).setValues([['Open', '', '']]);
    return { year: year, count: rows.length };
  });
}
