'use strict';

/**
 * FEBIAS IT Static IP Assignment Registry
 * Google Apps Script backend for the IT network inventory web app.
 *
 * FIRST RUN:
 * 1. Run setup() once from the Apps Script editor and authorize it.
 * 2. Deploy as a Web app, executing as the deploying account.
 * 3. Restrict access to users in your FEBIAS Google Workspace domain.
 *
 * The first setup creates the Google spreadsheet and stores its ID in
 * Script Properties. The spreadsheet URL is shown in the web app header.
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
 * Public GET response is intentionally informational only. Registry data is
 * available only through the keyed POST API used by the Render server.
 */
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({
    ok: true,
    service: CONFIG.APP_TITLE,
    message: 'API endpoint is online. Open the authorized Render application to use the registry.'
  })).setMimeType(ContentService.MimeType.JSON);
}

/** Menu for issuing and rotating the Render server-to-server API key. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('IT Registry')
    .addItem('Show API key for Render', 'menuShowRenderApiKey')
    .addItem('Reset API key for Render', 'menuResetRenderApiKey')
    .addToUi();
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
  const key = getRenderApiKey_();
  Logger.log('Copy this value into Render → Environment → API_KEY (keep it private):');
  Logger.log(key);
  return key;
}

function menuShowRenderApiKey() {
  const key = getRenderApiKey_();
  SpreadsheetApp.getUi().alert(
    'API key for Render',
    'Copy this key into the API_KEY environment variable of the FEBIAS IT Registry Render service. Keep it private:\n\n' + key,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function menuResetRenderApiKey() {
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
    response = { ok: true, result: handler.apply(null, args) };
  } catch (error) {
    response = { ok: false, error: error && error.message ? error.message : String(error) };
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

/** Run once manually in the editor to authorize and create the database. */
function setup() {
  const ss = ensureDatabase_();
  return {
    success: true,
    spreadsheetName: ss.getName(),
    spreadsheetUrl: ss.getUrl(),
    message: 'FEBIAS IT Static IP Assignment Registry is ready.'
  };
}

function ensureDatabase_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(CONFIG.SPREADSHEET_PROPERTY);
  let ss;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); }
    catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('FEBIAS IT - Static IP Assignment Registry');
    props.setProperty(CONFIG.SPREADSHEET_PROPERTY, ss.getId());
  }

  let data = ss.getSheetByName(CONFIG.DATA_SHEET);
  if (!data) data = ss.getSheets()[0].setName(CONFIG.DATA_SHEET);
  if (data.getLastRow() === 0) data.getRange(1, 1, 1, CONFIG.HEADERS.length).setValues([CONFIG.HEADERS]);
  else {
    const existing = data.getRange(1, 1, 1, CONFIG.HEADERS.length).getDisplayValues()[0];
    if (existing[0] !== CONFIG.HEADERS[0]) {
      throw new Error('The configured IP Assignments sheet has unexpected headers. Please check the spreadsheet before continuing.');
    }
  }
  formatDataSheet_(data);

  let audit = ss.getSheetByName(CONFIG.AUDIT_SHEET);
  if (!audit) audit = ss.insertSheet(CONFIG.AUDIT_SHEET);
  if (audit.getLastRow() === 0) audit.getRange(1, 1, 1, CONFIG.AUDIT_HEADERS.length).setValues([CONFIG.AUDIT_HEADERS]);
  formatAuditSheet_(audit);
  return ss;
}

function getSpreadsheet_() {
  return ensureDatabase_();
}

function formatDataSheet_(sheet) {
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, CONFIG.HEADERS.length)
    .setBackground(CONFIG.HEADER_BG).setFontColor('#ffffff').setFontWeight('bold')
    .setWrap(true).setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);
  const widths = [150, 120, 210, 140, 190, 180, 180, 150, 120, 260, 170, 170];
  widths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
  const rows = Math.max(sheet.getMaxRows() - 1, 1);
  sheet.getRange(2, COL.ID + 1, rows, 1).setNumberFormat('@');
  sheet.getRange(2, COL.DATE + 1, rows, 1).setNumberFormat('@');
  sheet.getRange(2, COL.IP + 1, rows, 1).setNumberFormat('@');
  sheet.getRange(2, COL.MAC + 1, rows, 1).setNumberFormat('@');
}

function formatAuditSheet_(sheet) {
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, CONFIG.AUDIT_HEADERS.length)
    .setBackground(CONFIG.HEADER_BG).setFontColor('#ffffff').setFontWeight('bold');
  [170, 130, 150, 210, 140, 320].forEach((width, index) => sheet.setColumnWidth(index + 1, width));
}

/** Returns all data needed by the browser UI. */
function getInitialData() {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(CONFIG.DATA_SHEET);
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
    ip: String(row[COL.IP] || ''),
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
    return Utilities.formatDate(value, Session.getScriptTimeZone() || 'Asia/Manila', 'yyyy-MM-dd');
  }
  return String(value || '').trim();
}

/** Create or update an IP assignment. Pass id to update an existing record. */
function saveAssignment(payload, id) {
  return withLock_(() => {
    const data = validateAssignment_(payload);
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(CONFIG.DATA_SHEET);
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
    sheet.getRange(target, 1, 1, CONFIG.HEADERS.length).setValues(row);
    sheet.getRange(target, COL.ID + 1).setNumberFormat('@');
    sheet.getRange(target, COL.DATE + 1).setNumberFormat('@');
    sheet.getRange(target, COL.IP + 1).setNumberFormat('@');
    sheet.getRange(target, COL.MAC + 1).setNumberFormat('@');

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
  return getSpreadsheet_().getUrl();
}

function withLock_(callback) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('The registry is busy. Please try again in a few seconds.');
  try { return callback(); }
  finally { lock.releaseLock(); }
}