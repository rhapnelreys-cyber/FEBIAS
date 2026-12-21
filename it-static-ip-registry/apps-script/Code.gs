'use strict';

/**
 * FEBIAS IT Static IP Assignment Registry
 * Google Apps Script backend for the IT network inventory web app.
 *
 * FIRST RUN:
 * 1. Open the registry spreadsheet, choose Extensions > Apps Script, and paste
 *    this file, Index.html and appsscript.json into that project.
 * 2. Run setup() once from the editor and authorize it.
 * 3. Deploy as a Web app, executing as the deploying account.
 *
 * The app uses the spreadsheet the script is attached to. A standalone script
 * creates a new spreadsheet instead. Either way its ID is kept in Script
 * Properties.
 *
 * WHO CAN OPEN THE PAGE: the spreadsheet's owner and the people it is shared
 * with as editors. Everyone else gets a short message and no data.
 */

const CONFIG = Object.freeze({
  APP_TITLE: 'FEBIAS IT · Static IP Assignment Registry',
  DATA_SHEET: 'IP Assignments',
  AUDIT_SHEET: 'Activity Log',
  SPREADSHEET_PROPERTY: 'IT_IP_REGISTRY_SPREADSHEET_ID',
  ID_COUNTER_PREFIX: 'IT_IP_REGISTRY_NEXT_ID_',
  HEADERS: [
    'Record ID', 'Date Assigned', 'Name', 'Static IP', 'Department',
    'Device / Hostname', 'Location / Office', 'MAC Address', 'Status',
    'Remarks', 'Created At', 'Updated At'
  ],
  AUDIT_HEADERS: ['Timestamp', 'Action', 'Record ID', 'Name', 'Static IP', 'Details'],
  DEPARTMENTS: [
    'Information Technology', 'Administration', 'Academic Department',
    'Business Office', 'Registrar', 'Library', 'Student Affairs',
    'Maintenance', 'Security', 'Other'
  ],
  STATUSES: ['Assigned', 'Reserved', 'Maintenance', 'Released'],
  HEADER_BG: '#1f513d',
  GOLD: '#d7aa36'
});

const COL = Object.freeze({
  ID: 0, DATE: 1, NAME: 2, IP: 3, DEPARTMENT: 4, DEVICE: 5,
  LOCATION: 6, MAC: 7, STATUS: 8, REMARKS: 9, CREATED: 10, UPDATED: 11
});

/**
 * Spreadsheet editors get the registry page. Anyone else, including anonymous
 * visitors of the API deployment, gets plain JSON without registry data. It is
 * not an HTML page, so google.script.run is not available to them.
 */
function doGet() {
  if (isAuthorizedUser_()) {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle(CONFIG.APP_TITLE)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return ContentService.createTextOutput(JSON.stringify({
    ok: true,
    service: CONFIG.APP_TITLE,
    message: 'Online. Ask the IT team to share the registry spreadsheet with your FEBIAS account to use this app.'
  })).setMimeType(ContentService.MimeType.JSON);
}

/** True only while doPost runs a request that carried the correct API key. */
let API_CALL_ = false;

/** The spreadsheet's owner and editors, or a keyed API call from Render. */
function isAuthorizedUser_() {
  if (API_CALL_) return true;
  const email = activeEmail_();
  if (!email) return false;
  if (email === ownerEmail_()) return true;
  return getSpreadsheet_().getEditors()
    .some(user => String(user.getEmail() || '').toLowerCase() === email);
}

function activeEmail_() {
  return String(Session.getActiveUser().getEmail() || '').toLowerCase();
}

function ownerEmail_() {
  return String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
}

function assertUser_() {
  if (!isAuthorizedUser_()) throw new Error('You do not have access to this registry. Ask the IT team to share the spreadsheet with you.');
}

/** For functions that must run only from the owner's editor or menu. */
function assertOwner_() {
  const email = activeEmail_();
  if (!email || email !== ownerEmail_()) throw new Error('Only the owner of this script can do this.');
}

/** Spreadsheet menu. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('IT Registry')
    .addItem('Show web app link', 'menuShowLink')
    .addItem('Number the rows I typed', 'menuNumberRows')
    .addSeparator()
    .addItem('Show API key for Render', 'menuShowRenderApiKey')
    .addItem('Reset API key for Render', 'menuResetRenderApiKey')
    .addToUi();
}

function menuShowLink() {
  const ui = SpreadsheetApp.getUi();
  const url = ScriptApp.getService().getUrl();
  ui.alert('Static IP Registry', url ? 'Web app link:\n\n' + url
    : 'The web app is not deployed yet. In Apps Script choose Deploy > New deployment > Web app.', ui.ButtonSet.OK);
}

function menuNumberRows() {
  const count = withLock_(() => adoptTypedRows_(getSpreadsheet_().getSheetByName(CONFIG.DATA_SHEET)));
  SpreadsheetApp.getUi().alert(count ? count + ' row(s) numbered.' : 'Every row already has a Record ID.');
}

function getRenderApiKey_() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('RENDER_API_KEY');
  if (!key) {
    key = (Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    props.setProperty('RENDER_API_KEY', key);
  }
  return key;
}

/**
 * Run this function manually from the Apps Script editor after setup().
 * Copy the printed key into Render's API_KEY environment variable.
 */
function showRenderApiKey() {
  assertOwner_();
  const key = getRenderApiKey_();
  Logger.log('Copy this value into Render → Environment → API_KEY (keep it private):');
  Logger.log(key);
  return key;
}

function menuShowRenderApiKey() {
  assertOwner_();
  const key = getRenderApiKey_();
  SpreadsheetApp.getUi().alert(
    'API key for Render',
    'Copy this key into the API_KEY environment variable of the FEBIAS IT Registry Render service. Keep it private:\n\n' + key,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function menuResetRenderApiKey() {
  assertOwner_();
  const ui = SpreadsheetApp.getUi();
  const choice = ui.alert('Reset Render API key?', 'The Render app will stop connecting until its API_KEY environment variable is updated.', ui.ButtonSet.OK_CANCEL);
  if (choice !== ui.Button.OK) return;
  PropertiesService.getScriptProperties().deleteProperty('RENDER_API_KEY');
  menuShowRenderApiKey();
}

/** Server-to-server API endpoint. The key is never sent to browser code. */
function doPost(e) {
  let response;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const expectedKey = PropertiesService.getScriptProperties().getProperty('RENDER_API_KEY');
    if (!expectedKey || !constantTimeEquals_(body.key, expectedKey)) {
      throw new Error('Unauthorized API request. Check the API_KEY setting in Render.');
    }
    const actions = {
      getInitialData: getInitialData,
      saveAssignment: saveAssignment,
      deleteAssignment: deleteAssignment,
      getSpreadsheetUrl: getSpreadsheetUrl
    };
    const handler = actions[body.fn];
    if (typeof handler !== 'function') throw new Error('Unknown API action.');
    const args = Array.isArray(body.args) ? body.args : [];
    API_CALL_ = true;
    response = { ok: true, result: handler.apply(null, args) };
  } catch (error) {
    response = { ok: false, error: error && error.message ? error.message : String(error) };
  } finally {
    API_CALL_ = false;
  }
  return ContentService.createTextOutput(JSON.stringify(response))
    .setMimeType(ContentService.MimeType.JSON);
}

function constantTimeEquals_(provided, expected) {
  const a = String(provided == null ? '' : provided);
  const b = String(expected == null ? '' : expected);
  if (a.length !== b.length) return false;
  let mismatch = 0;
  for (let i = 0; i < a.length; i++) mismatch |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return mismatch === 0;
}

/** Run once manually in the editor to authorize and prepare the spreadsheet. */
function setup() {
  assertOwner_();
  const ss = getSpreadsheet_();
  formatDataSheet_(ss.getSheetByName(CONFIG.DATA_SHEET));
  formatAuditSheet_(ss.getSheetByName(CONFIG.AUDIT_SHEET));
  Logger.log('Ready: ' + ss.getName() + ' ' + ss.getUrl());
  return {
    success: true,
    spreadsheetName: ss.getName(),
    spreadsheetUrl: ss.getUrl(),
    message: 'FEBIAS IT Static IP Assignment Registry is ready.'
  };
}

let SS_CACHE_ = null;
function getSpreadsheet_() {
  return SS_CACHE_ || (SS_CACHE_ = ensureDatabase_());
}

/** Saved spreadsheet first, then the one this script is attached to, then a new one. */
function openSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(CONFIG.SPREADSHEET_PROPERTY);
  // A saved spreadsheet that cannot be opened is an error. Creating another one
  // here would split the records between two files.
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.getActiveSpreadsheet() ||
    SpreadsheetApp.create('FEBIAS IT - Static IP Assignment Registry');
  props.setProperty(CONFIG.SPREADSHEET_PROPERTY, ss.getId());
  return ss;
}

function ensureDatabase_() {
  const ss = openSpreadsheet_();

  let data = ss.getSheetByName(CONFIG.DATA_SHEET);
  if (!data) {
    const first = ss.getSheets()[0];
    data = first.getLastRow() === 0 ? first.setName(CONFIG.DATA_SHEET) : ss.insertSheet(CONFIG.DATA_SHEET, 0);
  }
  if (data.getLastRow() === 0) {
    data.getRange(1, 1, 1, CONFIG.HEADERS.length).setValues([CONFIG.HEADERS]);
    formatDataSheet_(data);
  } else {
    const existing = data.getRange(1, 1, 1, CONFIG.HEADERS.length).getDisplayValues()[0];
    const wrong = CONFIG.HEADERS.findIndex((header, index) => String(existing[index]).trim() !== header);
    if (wrong >= 0) {
      throw new Error('Column ' + String.fromCharCode(65 + wrong) + ' of the ' + CONFIG.DATA_SHEET +
        ' tab should be "' + CONFIG.HEADERS[wrong] + '". Restore the original column order before continuing.');
    }
  }

  let audit = ss.getSheetByName(CONFIG.AUDIT_SHEET);
  if (!audit) audit = ss.insertSheet(CONFIG.AUDIT_SHEET);
  if (audit.getLastRow() === 0) {
    audit.getRange(1, 1, 1, CONFIG.AUDIT_HEADERS.length).setValues([CONFIG.AUDIT_HEADERS]);
    formatAuditSheet_(audit);
  }
  return ss;
}

function formatDataSheet_(sheet) {
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, CONFIG.HEADERS.length)
    .setBackground(CONFIG.HEADER_BG).setFontColor('#ffffff').setFontWeight('bold')
    .setWrap(true).setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);
  const widths = [130, 120, 210, 140, 190, 180, 180, 150, 120, 260, 150, 150];
  widths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
  formatRows_(sheet, 2, Math.max(sheet.getMaxRows() - 1, 1));
}

/** IDs, IPs and MACs stay text; dates are real dates so they sort correctly. */
function formatRows_(sheet, row, count) {
  [COL.ID, COL.IP, COL.MAC].forEach(col => sheet.getRange(row, col + 1, count, 1).setNumberFormat('@'));
  sheet.getRange(row, COL.DATE + 1, count, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(row, COL.CREATED + 1, count, 2).setNumberFormat('yyyy-mm-dd hh:mm');
}

function formatAuditSheet_(sheet) {
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, CONFIG.AUDIT_HEADERS.length)
    .setBackground(CONFIG.HEADER_BG).setFontColor('#ffffff').setFontWeight('bold');
  [170, 130, 150, 210, 140, 320].forEach((width, index) => sheet.setColumnWidth(index + 1, width));
}

/** True for a row someone typed into the sheet that has no Record ID yet. */
function isTypedRow_(row) {
  return !clean_(row[COL.ID]) && !!(clean_(row[COL.NAME]) || clean_(row[COL.IP]));
}

/**
 * Gives rows typed straight into the sheet a Record ID, so the app lists them
 * and checks them for duplicate IPs. Call it while holding the script lock.
 */
function adoptTypedRows_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const values = sheet.getRange(2, 1, last - 1, CONFIG.HEADERS.length).getValues();
  let count = 0;
  values.forEach((row, index) => {
    if (!isTypedRow_(row)) return;
    const rowNumber = index + 2;
    const id = nextRecordId_(readRecords_(sheet));
    const now = new Date();
    formatRows_(sheet, rowNumber, 1);
    sheet.getRange(rowNumber, COL.ID + 1).setValue(id);
    if (!clean_(row[COL.STATUS])) sheet.getRange(rowNumber, COL.STATUS + 1).setValue('Assigned');
    if (!row[COL.CREATED]) sheet.getRange(rowNumber, COL.CREATED + 1).setValue(now);
    sheet.getRange(rowNumber, COL.UPDATED + 1).setValue(now);
    writeAudit_('ASSIGNED', id, clean_(row[COL.NAME]), clean_(row[COL.IP]), 'Row typed directly in the spreadsheet.');
    count++;
  });
  return count;
}

/** Returns all data needed by the browser UI. */
function getInitialData() {
  assertUser_();
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(CONFIG.DATA_SHEET);
  const last = sheet.getLastRow();
  if (last > 1 && sheet.getRange(2, 1, last - 1, CONFIG.HEADERS.length).getValues().some(isTypedRow_)) {
    withLock_(() => adoptTypedRows_(sheet));
  }
  const records = readRecords_(sheet);
  const counts = { total: records.length, assigned: 0, reserved: 0, maintenance: 0, released: 0 };
  const departments = new Set(CONFIG.DEPARTMENTS);
  records.forEach(record => {
    const key = String(record.status || 'Assigned').toLowerCase();
    if (Object.prototype.hasOwnProperty.call(counts, key)) counts[key]++;
    if (record.department) departments.add(record.department);
  });
  return {
    records: records,
    stats: counts,
    departments: Array.from(departments).sort(),
    statuses: CONFIG.STATUSES,
    today: Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Manila', 'yyyy-MM-dd'),
    spreadsheetUrl: ss.getUrl()
  };
}

function readRecords_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const values = sheet.getRange(2, 1, last - 1, CONFIG.HEADERS.length).getValues();
  return values.map((row, index) => ({
    row: index + 2,
    id: String(row[COL.ID] || ''),
    dateAssigned: normalizeDate_(row[COL.DATE]),
    name: String(row[COL.NAME] || ''),
    ip: clean_(row[COL.IP]),
    department: String(row[COL.DEPARTMENT] || ''),
    device: String(row[COL.DEVICE] || ''),
    location: String(row[COL.LOCATION] || ''),
    mac: String(row[COL.MAC] || ''),
    status: String(row[COL.STATUS] || 'Assigned'),
    remarks: String(row[COL.REMARKS] || '')
  })).filter(record => record.id);
}

function normalizeDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, getSpreadsheet_().getSpreadsheetTimeZone() || 'Asia/Manila', 'yyyy-MM-dd');
  }
  return String(value || '').trim();
}

/** Create or update an IP assignment. Pass id to update an existing record. */
function saveAssignment(payload, id) {
  assertUser_();
  return withLock_(() => {
    const data = validateAssignment_(payload);
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(CONFIG.DATA_SHEET);
    adoptTypedRows_(sheet);
    const rows = readRecords_(sheet);

    const duplicate = rows.find(record =>
      record.id !== String(id || '') &&
      record.ip.toLowerCase() === data.ip.toLowerCase() &&
      record.status !== 'Released'
    );
    if (duplicate) {
      throw new Error('This IP address is already in use by ' + duplicate.name + ' (' + duplicate.department + '). Release that assignment first or choose another IP.');
    }

    let rowNumber = -1;
    let existing = null;
    if (id) {
      existing = rows.find(record => record.id === String(id));
      if (!existing) throw new Error('The selected assignment could not be found. Refresh the page and try again.');
      rowNumber = existing.row;
    }

    const now = new Date();
    const recordId = existing ? existing.id : nextRecordId_(rows);
    const createdAt = existing ? sheet.getRange(rowNumber, COL.CREATED + 1).getValue() : now;
    const row = [[
      recordId, data.dateAssigned, data.name, data.ip, data.department,
      data.device, data.location, data.mac, data.status, data.remarks,
      createdAt || now, now
    ]];

    const target = existing ? rowNumber : sheet.getLastRow() + 1;
    if (target > sheet.getMaxRows()) sheet.insertRowAfter(sheet.getMaxRows());
    formatRows_(sheet, target, 1); // before writing, so IPs and IDs are stored as text
    sheet.getRange(target, 1, 1, CONFIG.HEADERS.length).setValues(row);

    writeAudit_(existing ? 'UPDATED' : 'ASSIGNED', recordId, data.name, data.ip,
      existing ? 'Assignment details updated.' : 'New static IP assignment created.');
    return { success: true, id: recordId, message: existing ? 'Assignment updated.' : 'Assignment created.' };
  });
}

function validateAssignment_(payload) {
  const p = payload || {};
  const data = {
    dateAssigned: String(p.dateAssigned || '').trim(),
    name: clean_(p.name),
    ip: clean_(p.ip),
    department: clean_(p.department),
    device: clean_(p.device),
    location: clean_(p.location),
    mac: normalizeMac_(p.mac),
    status: clean_(p.status) || 'Assigned',
    remarks: clean_(p.remarks)
  };
  if (!data.name) throw new Error('Name is required.');
  if (!data.department) throw new Error('Department is required.');
  if (!isValidIPv4_(data.ip)) throw new Error('Enter a valid IPv4 address, for example 192.168.1.25.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(data.dateAssigned)) throw new Error('Choose a valid assignment date.');
  if (CONFIG.STATUSES.indexOf(data.status) < 0) throw new Error('Choose a valid assignment status.');
  return data;
}

function isValidIPv4_(ip) {
  const parts = String(ip || '').trim().split('.');
  if (parts.length !== 4) return false;
  const nums = parts.map(part => {
    if (!/^\d{1,3}$/.test(part)) return NaN;
    return Number(part);
  });
  if (nums.some(n => !Number.isInteger(n) || n < 0 || n > 255)) return false;
  // Do not allow unspecified, loopback, multicast, or limited-broadcast addresses.
  if (nums[0] === 0 || nums[0] === 127 || nums[0] >= 224) return false;
  if (nums.every(n => n === 255)) return false;
  return true;
}

function normalizeMac_(value) {
  const raw = clean_(value);
  if (!raw) return '';
  const hex = raw.replace(/[.\-:\s]/g, '');
  if (!/^[0-9a-fA-F]{12}$/.test(hex)) throw new Error('MAC address must contain 12 hexadecimal characters.');
  return hex.toUpperCase().match(/.{2}/g).join(':');
}

function clean_(value) {
  return value == null ? '' : String(value).trim();
}

function nextRecordId_(records) {
  const year = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Manila', 'yyyy');
  const prefix = 'ITIP-' + year + '-';
  const propertyKey = CONFIG.ID_COUNTER_PREFIX + year;
  const props = PropertiesService.getScriptProperties();
  const stored = Number(props.getProperty(propertyKey)) || 0;
  const max = records.reduce((highest, record) => {
    if (record.id.indexOf(prefix) !== 0) return highest;
    const number = Number(record.id.slice(prefix.length));
    return Number.isFinite(number) ? Math.max(highest, number) : highest;
  }, stored);
  const next = max + 1;
  // Persist the counter so deleted records never cause an ID to be reused.
  props.setProperty(propertyKey, String(next));
  return prefix + String(next).padStart(4, '0');
}

function deleteAssignment(id) {
  assertUser_();
  return withLock_(() => {
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(CONFIG.DATA_SHEET);
    const record = readRecords_(sheet).find(item => item.id === String(id));
    if (!record) throw new Error('The selected assignment could not be found.');
    writeAudit_('DELETED', record.id, record.name, record.ip, 'Assignment record deleted.');
    sheet.deleteRow(record.row);
    return { success: true, message: record.id + ' deleted.' };
  });
}

function writeAudit_(action, id, name, ip, details) {
  const sheet = getSpreadsheet_().getSheetByName(CONFIG.AUDIT_SHEET);
  sheet.appendRow([new Date(), action, id, name, ip, details]);
}

function getSpreadsheetUrl() {
  assertUser_();
  return getSpreadsheet_().getUrl();
}

function withLock_(callback) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('The registry is busy. Please try again in a few seconds.');
  try { return callback(); }
  finally { lock.releaseLock(); }
}
