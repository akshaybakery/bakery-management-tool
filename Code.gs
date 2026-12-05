/**
 * Akshay Bakery Ops — Google Apps Script backend (app.akshaybakery.com)
 *
 * Hardened version 2.0. The web API is unchanged, so the existing front end keeps working.
 * What's new underneath:
 *  - A script lock around every write, so two people saving at the same time can't
 *    delete or overwrite each other's rows.
 *  - Nothing is ever lost: replaced or deleted rows are copied to the "DeletedEntries" tab
 *    first, and "delete all" makes a backup tab before wiping.
 *  - "AuditLog" tab: who changed what, and when.
 *  - "ErrorLog" tab: every server error, so problems can be traced.
 *  - PINs: salted + peppered hashes (pepper kept in Script Properties, not in the sheet).
 *    Old hashes upgrade automatically on the next successful login. No default PINs in code.
 *  - Escalating login lockout.
 *  - Attendance: server checks that the employee exists and is active, computes the distance
 *    from the shop on the server, blocks double-taps and spam, and never fails because a
 *    selfie is too big.
 *  - Text starting with = + - @ is saved as plain text (blocks formula injection).
 *  - Optional free daily backup of the whole spreadsheet to Google Drive (run setupDailyBackup once).
 *
 * Owner-only helpers you can run from the Apps Script editor (Run ▶):
 *  - setupDailyBackup()            create the 2 AM daily Drive backup (keeps the last 30)
 *  - resetRolePin()                edit the two values inside, run, then clear them
 *  - restoreEntryById()            edit the id inside, run: restores the last archived copy
 *  - healthCheck()                 shows row counts and setup status in the log
 */

const VERSION = '2.0.0';
const SHEET_NAME = 'Entries';
const CONFIG_SHEET = 'Config';
const AUDIT_SHEET = 'AuditLog';
const ARCHIVE_SHEET = 'DeletedEntries';
const ERROR_SHEET = 'ErrorLog';
const BACKUP_FOLDER_NAME = 'Akshay Ops Backups';

const MAX_ENTRY_SIZE = 500000;
const MAX_CELL_CHARS = 49000;          // Google Sheets hard limit is 50,000 per cell
const DROPPABLE_FIELDS = ['selfie', 'photo', 'photoUrl']; // dropped (not fatal) if too large
const AUTH_TOKEN_TTL_SEC = 24 * 60 * 60;   // login lasts 24 h (stored durably, not just in cache)
const CACHE_MAX_SEC = 21600;               // Apps Script cache can hold values for 6 h at most
const MAX_ACTIVE_TOKENS = 300;
const MAX_PIN_LENGTH = 128;
const LOCK_WAIT_MS = 30000;
const PIN_HASH_ROUNDS = 300;
const PIN_MAX_FAILS = 5;
const ATTENDANCE_DUPLICATE_SEC = 120;
const ATTENDANCE_MAX_PER_10_MIN = 6;
const ARCHIVE_MAX_ROWS = 20000;
const AUDIT_MAX_ROWS = 50000;
const ERROR_MAX_ROWS = 2000;
const DELETE_ALL_BACKUPS_KEPT = 3;
const DAILY_BACKUPS_KEPT = 30;

const JSON_FIELDS = ['openingCash', 'closingCash', 'expenses', 'vendorPayments', 'goodsInward', 'productOrders', 'ingredients', 'method', 'materials'];
const NUMBER_FIELDS = ['shop', 'openingTotal', 'closingTotal', 'upiReceived', 'totalBilled', 'walkIns', 'totalExpenses', 'totalVendorPayments', 'totalGoodsInward', 'cashRetained', 'qty', 'lat', 'lng', 'gpsAccuracy', 'distanceFromShop', 'monthlySalary', 'totalAdvances', 'pendingPay', 'paidAmount', 'days', 'radiusMeters', 'leaveBalance', 'annualLeave'];
const ROLE_ROWS = { owner: 1, highway: 2, mainroad: 3, production: 4, ordering: 5, hr: 6 };
const ALL_ROLES = ['owner', 'highway', 'mainroad', 'production', 'ordering', 'hr'];

// ─── Entry point ──────────────────────────────────────────────────────────────

function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  var params = (e && e.parameter) || {};
  var action = String(params.action || '');
  var body = null;
  var result;

  try {
    // Also accept {"action": "...", "body": {...}} sent as the POST body.
    var envelope = null;
    if (!action) {
      envelope = readEnvelope_(e);
      if (envelope) action = envelope.action;
    }

    if (action === 'save' || action === 'changePin' || action === 'saveAttendance') {
      body = envelope ? envelope.body : getPayloadObject(e);
    }

    switch (action) {
      case 'ping':
        result = { success: true, version: VERSION };
        break;
      case 'getAll':
        result = getAllEntries(params);
        break;
      case 'save':
        body = sanitizePayload(body);
        var validationError = validateEntry(body);
        result = validationError
          ? { success: false, error: validationError }
          : withLock_(function () { return saveEntry(body, params); });
        break;
      case 'delete':
        result = withLock_(function () { return deleteEntry(params.id, params); });
        break;
      case 'deleteAll':
        result = withLock_(function () { return deleteAllEntries(params); });
        break;
      case 'verifyPin':
        result = withLock_(function () { return verifyPin(params.pin, params.role); });
        break;
      case 'changePin':
        result = withLock_(function () { return changePin(sanitizePayload(body), params); });
        break;
      case 'logout':
        result = logout(params);
        break;
      case 'getEmployees':
        result = getEmployeeList();
        break;
      case 'saveAttendance':
        body = sanitizePayload(body);
        var attError = validateEntry(body);
        result = attError
          ? { success: false, error: attError }
          : withLock_(function () { return saveAttendancePublic(body); });
        break;
      case 'getAttendanceToday':
        result = getAttendanceToday();
        break;
      default:
        result = { success: false, error: 'Unknown action: ' + action };
    }
  } catch (err) {
    logError_(action, err);
    result = { success: false, error: friendlyError_(err) };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function readEnvelope_(e) {
  if (!e || !e.postData || !e.postData.contents) return null;
  try {
    var raw = JSON.parse(e.postData.contents);
    if (raw && typeof raw.action === 'string' && raw.action) {
      return { action: raw.action, body: raw.body || {} };
    }
  } catch (err) { /* not an envelope */ }
  return null;
}

function friendlyError_(err) {
  var msg = err && err.message ? err.message : String(err);
  if (/Lock timeout|lock/i.test(msg) && /timeout|timed out/i.test(msg)) {
    return 'Server is busy. Please wait a few seconds and try again.';
  }
  return msg;
}

// ─── Locking ──────────────────────────────────────────────────────────────────

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_WAIT_MS)) {
    throw new Error('Server is busy (lock timeout). Please wait a few seconds and try again.');
  }
  try {
    return fn();
  } finally {
    try { SpreadsheetApp.flush(); } catch (err) { /* ignore */ }
    lock.releaseLock();
  }
}

// ─── Input handling ───────────────────────────────────────────────────────────

function getPayloadObject(e) {
  if (e && e.parameter && e.parameter.payload) {
    try {
      return JSON.parse(decodeURIComponent(String(e.parameter.payload).replace(/\+/g, ' ')));
    } catch (err) {
      return JSON.parse(e.parameter.payload);
    }
  }
  if (e && e.postData && e.postData.contents) {
    return JSON.parse(e.postData.contents);
  }
  return {};
}

function validateEntry(entry) {
  if (!entry || typeof entry !== 'object' || Array.isArray(entry)) return 'Invalid entry data';
  var json = JSON.stringify(entry);
  if (!json || json.length > MAX_ENTRY_SIZE) return 'Entry too large (max 500KB)';
  if (entry.date && !/^\d{4}-\d{2}-\d{2}$/.test(String(entry.date))) return 'Invalid date format';
  if (entry.deliveryDate && !/^\d{4}-\d{2}-\d{2}$/.test(String(entry.deliveryDate))) return 'Invalid delivery date format';
  if (entry.shop !== undefined && entry.shop !== null && entry.shop !== '' &&
      [0, 1, '0', '1', -1, '-1', 2, '2'].indexOf(entry.shop) === -1) return 'Invalid shop value';
  if (entry.type !== undefined && !/^[A-Za-z]{0,40}$/.test(String(entry.type))) return 'Invalid record type';
  if (entry.id !== undefined && String(entry.id).length > 200) return 'Invalid id';
  return null;
}

function sanitizePayload(payload) {
  if (!payload || typeof payload !== 'object') return {};
  var clean = JSON.parse(JSON.stringify(payload));
  delete clean.token;
  return clean;
}

/** Text that starts like a formula is stored as plain text, never executed. */
function guardText_(value) {
  if (typeof value !== 'string') return value;
  if (/^[=+\-@]/.test(value) && !/^[+-]?\d+(\.\d+)?$/.test(value)) return "'" + value;
  return value;
}

function toCell_(header, value) {
  var v;
  if (JSON_FIELDS.indexOf(header) >= 0) {
    v = JSON.stringify(value || []);
  } else {
    v = value !== undefined ? value : '';
  }
  if (typeof v === 'string' && v.length > MAX_CELL_CHARS) {
    if (DROPPABLE_FIELDS.indexOf(header) >= 0) return '';
    throw new Error('"' + header + '" is too large to save (' + v.length + ' characters). Please shorten it.');
  }
  return guardText_(v);
}

function buildRow_(headers, entry) {
  return headers.map(function (header) { return toCell_(header, entry[header]); });
}

// ─── Roles & permissions (unchanged rules) ────────────────────────────────────

function normalizeRole(role) {
  return String(role || '').toLowerCase().trim();
}

function createAuthToken(role) {
  var token = Utilities.getUuid() + '.' + Date.now();
  var now = Date.now();
  var json = JSON.stringify({ role: role, issuedAt: now, exp: now + AUTH_TOKEN_TTL_SEC * 1000 });
  // Durable copy in Script Properties (survives cache eviction), fast copy in cache.
  PropertiesService.getScriptProperties().setProperty('tok:' + token, json);
  CacheService.getScriptCache().put('auth:' + token, json, CACHE_MAX_SEC);
  pruneTokens_();
  return token;
}

function getAuthContext(params, body) {
  var token = '';
  if (params && params.token) token = String(params.token);
  if (!token && body && body.token) token = String(body.token);
  if (!token || token.length > 200) return null;
  var cache = CacheService.getScriptCache();
  var stored = cache.get('auth:' + token);
  if (!stored) {
    stored = PropertiesService.getScriptProperties().getProperty('tok:' + token);
    if (!stored) return null;
  }
  try {
    var auth = JSON.parse(stored);
    if (auth.exp && auth.exp < Date.now()) {
      revokeToken_(token);
      return null;
    }
    if (auth.exp) {
      var remaining = Math.floor((auth.exp - Date.now()) / 1000);
      if (remaining > 0) cache.put('auth:' + token, stored, Math.min(CACHE_MAX_SEC, remaining));
    }
    auth.token = token;
    return auth;
  } catch (err) {
    return null;
  }
}

function revokeToken_(token) {
  try { CacheService.getScriptCache().remove('auth:' + token); } catch (err) { /* ignore */ }
  PropertiesService.getScriptProperties().deleteProperty('tok:' + token);
}

/** Removes expired logins and keeps at most MAX_ACTIVE_TOKENS. */
function pruneTokens_() {
  var props = PropertiesService.getScriptProperties();
  var now = Date.now();
  var live = [];
  props.getKeys().forEach(function (k) {
    if (k.indexOf('tok:') !== 0) return;
    var rec = null;
    try { rec = JSON.parse(props.getProperty(k)); } catch (err) { rec = null; }
    if (!rec || !rec.exp || rec.exp < now) props.deleteProperty(k);
    else live.push({ key: k, issuedAt: rec.issuedAt || 0 });
  });
  if (live.length > MAX_ACTIVE_TOKENS) {
    live.sort(function (a, b) { return a.issuedAt - b.issuedAt; });
    live.slice(0, live.length - MAX_ACTIVE_TOKENS).forEach(function (t) { props.deleteProperty(t.key); });
  }
}

function logout(params) {
  var auth = getAuthContext(params, null);
  if (auth) revokeToken_(auth.token);
  return { success: true };
}

function requireAuth(params, body, allowedRoles) {
  var auth = getAuthContext(params, body);
  if (!auth || !auth.role) throw new Error('Authentication required. Please log in again.');
  if (allowedRoles && allowedRoles.length && allowedRoles.indexOf(auth.role) === -1) {
    throw new Error('You do not have permission for this action.');
  }
  return auth;
}

function canAccessShop(auth, shop) {
  if (!auth) return false;
  if (auth.role === 'owner' || auth.role === 'production' || auth.role === 'ordering' || auth.role === 'hr') return true;
  if (auth.role === 'highway') return String(shop) === '0';
  if (auth.role === 'mainroad') return String(shop) === '1';
  return false;
}

function canSaveEntryForRole(auth, entry) {
  var type = String((entry && entry.type) || '');
  if (type === 'activityLog') return true;
  if (auth.role === 'owner') return true;
  if (auth.role === 'highway' || auth.role === 'mainroad') {
    return canAccessShop(auth, entry.shop) && (type === '' || type === 'productOrder' || type === 'wastage' || type === 'staffLog' || type === 'attendance' || type === 'leaveRequest');
  }
  if (auth.role === 'production') {
    return type === 'rawMaterial' || type === 'recipe' || type === 'wastage';
  }
  if (auth.role === 'ordering') {
    return type === 'productOrder' || type === 'goodsInward' || type === 'advanceOrder' || type === 'wastage';
  }
  if (auth.role === 'hr') {
    return type === 'employee' || type === 'attendance' || type === 'leaveRequest' || type === 'salaryRecord' || type === 'shopLocation';
  }
  return false;
}

function canDeleteEntryForRole(auth, record) {
  var type = String((record && record.type) || '');
  if (auth.role === 'owner') return true;
  if (auth.role === 'highway' || auth.role === 'mainroad') {
    return canAccessShop(auth, record.shop) && (type === '' || type === 'productOrder' || type === 'wastage' || type === 'staffLog');
  }
  if (auth.role === 'production') {
    return type === 'rawMaterial' || type === 'recipe' || type === 'wastage';
  }
  if (auth.role === 'ordering') {
    return type === 'productOrder' || type === 'goodsInward' || type === 'advanceOrder' || type === 'wastage';
  }
  if (auth.role === 'hr') {
    return type === 'employee' || type === 'attendance' || type === 'leaveRequest' || type === 'salaryRecord' || type === 'shopLocation';
  }
  return false;
}

// ─── Sheet helpers ────────────────────────────────────────────────────────────

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function getSheetHeaders(sheet, entry) {
  var baseHeaders = ['id', 'type', 'shop', 'date', 'deliveryDate', 'customer', 'product', 'qty', 'unit', 'category',
    'openingCash', 'closingCash', 'openingTotal', 'closingTotal', 'upiReceived', 'totalBilled', 'walkIns',
    'expenses', 'vendorPayments', 'totalExpenses', 'totalVendorPayments', 'goodsInward', 'totalGoodsInward',
    'productOrders', 'cashRetained', 'notes', 'savedAt', 'savedBy'];

  if (sheet.getLastRow() === 0) {
    var initial = baseHeaders.slice();
    Object.keys(entry || {}).forEach(function (k) { if (initial.indexOf(k) === -1) initial.push(k); });
    sheet.getRange(1, 1, 1, initial.length).setValues([initial]).setFontWeight('bold');
    return initial;
  }
  return ensureHeaderList_(sheet, Object.keys(entry || {}));
}

/** Makes sure every name in `required` is a header; returns the full header list. */
function ensureHeaderList_(sheet, required) {
  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    sheet.getRange(1, 1, 1, required.length).setValues([required]).setFontWeight('bold');
    return required.slice();
  }
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(function (h) { return String(h); });
  var added = false;
  for (var i = 0; i < required.length; i++) {
    if (required[i] && headers.indexOf(required[i]) === -1) {
      headers.push(required[i]);
      added = true;
    }
  }
  if (added) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  }
  return headers;
}

function cellDateString_(value) {
  return value instanceof Date
    ? Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd')
    : String(value).substring(0, 10);
}

/** Keeps a log-style sheet under `maxRows` data rows by removing the oldest (top) rows. */
function pruneSheet_(sheet, maxRows) {
  var dataRows = sheet.getLastRow() - 1;
  if (dataRows > maxRows) {
    var excess = dataRows - maxRows + Math.floor(maxRows * 0.1);
    sheet.deleteRows(2, Math.min(excess, dataRows));
  }
}

/** Copies rows (as read from Entries) into DeletedEntries before they are removed. */
function archiveRows_(ss, headers, rows, reason, role) {
  if (!rows || !rows.length) return;
  var sheet = getOrCreateSheet_(ss, ARCHIVE_SHEET);
  var archHeaders = ensureHeaderList_(sheet, ['archivedAt', 'archiveReason', 'archivedBy'].concat(headers));
  var now = new Date().toISOString();
  var out = rows.map(function (r) {
    var obj = { archivedAt: now, archiveReason: reason, archivedBy: role || '' };
    for (var i = 0; i < headers.length; i++) obj[headers[i]] = r[i];
    return archHeaders.map(function (h) {
      var v = obj[h];
      if (v === undefined || v === null) return '';
      return guardText_(v);
    });
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, out.length, archHeaders.length).setValues(out);
  pruneSheet_(sheet, ARCHIVE_MAX_ROWS);
}

function audit_(ss, role, action, entry, detail) {
  try {
    var sheet = getOrCreateSheet_(ss, AUDIT_SHEET);
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, 8).setValues([['timestamp', 'role', 'action', 'type', 'id', 'shop', 'date', 'detail']]).setFontWeight('bold');
    }
    entry = entry || {};
    sheet.appendRow([
      new Date().toISOString(), role || '', action,
      guardText_(String(entry.type || '')), guardText_(String(entry.id || '')),
      entry.shop !== undefined ? String(entry.shop) : '',
      entry.date ? String(entry.date) : '', guardText_(String(detail || ''))
    ]);
    pruneSheet_(sheet, AUDIT_MAX_ROWS);
  } catch (err) {
    logError_('audit', err);
  }
}

function logError_(action, err) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = getOrCreateSheet_(ss, ERROR_SHEET);
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, 4).setValues([['timestamp', 'action', 'message', 'stack']]).setFontWeight('bold');
    }
    var msg = err && err.message ? err.message : String(err);
    var stack = err && err.stack ? String(err.stack).substring(0, 2000) : '';
    sheet.appendRow([new Date().toISOString(), String(action || ''), guardText_(msg.substring(0, 2000)), guardText_(stack)]);
    pruneSheet_(sheet, ERROR_MAX_ROWS);
  } catch (ignore) { /* logging must never break a request */ }
}

// ─── Reads ────────────────────────────────────────────────────────────────────

function getAllEntries(params) {
  var auth = requireAuth(params, null, ALL_ROLES);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet || sheet.getLastRow() < 2) {
    return { success: true, data: [] };
  }

  var data = sheet.getDataRange().getValues();
  var headers = data[0].map(function (h) { return String(h); });
  var entries = [];
  var jsonIdx = {};
  var numIdx = {};
  var dateIdx = headers.indexOf('date');
  var cutoffStr = '';
  var applyRecentStaffFilter = auth.role === 'highway' || auth.role === 'mainroad';

  for (var h = 0; h < headers.length; h++) {
    if (JSON_FIELDS.indexOf(headers[h]) >= 0) jsonIdx[h] = true;
    if (NUMBER_FIELDS.indexOf(headers[h]) >= 0) numIdx[h] = true;
  }

  if (applyRecentStaffFilter) {
    var cutoff = new Date();
    cutoff.setDate(cutoff.getDate() - 2);
    cutoffStr = Utilities.formatDate(cutoff, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }

  for (var i = 1; i < data.length; i++) {
    if (applyRecentStaffFilter && dateIdx >= 0) {
      if (cellDateString_(data[i][dateIdx]) < cutoffStr) continue;
    }

    var row = {};
    for (var j = 0; j < headers.length; j++) {
      var val = data[i][j];
      if (jsonIdx[j]) {
        try {
          val = JSON.parse(val);
        } catch (err) {
          val = headers[j].indexOf('Cash') >= 0 ? [0, 0, 0, 0, 0, 0, 0] : [];
        }
      } else if (numIdx[j]) {
        val = Number(val) || 0;
      }
      row[headers[j]] = val;
    }

    if ((auth.role === 'highway' || auth.role === 'mainroad') && !canAccessShop(auth, row.shop)) {
      continue;
    }

    entries.push(row);
  }

  return { success: true, data: entries };
}

// ─── Writes (always called inside withLock_) ──────────────────────────────────

function saveEntry(entry, params) {
  var auth = requireAuth(params, entry, ALL_ROLES);
  if (!canSaveEntryForRole(auth, entry)) {
    return { success: false, error: 'You do not have permission to save this record type' };
  }

  entry.savedBy = auth.role;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet_(ss, SHEET_NAME);

  if (entry.type === 'attendance') addServerGeoCheck_(ss, sheet, entry, null);

  var headers = getSheetHeaders(sheet, entry);
  var newRow = buildRow_(headers, entry); // build first: if anything is invalid, nothing is deleted
  var replaced = 0;

  if (sheet.getLastRow() > 1) {
    var data = sheet.getDataRange().getValues();
    var idCol = headers.indexOf('id');
    var typeCol = headers.indexOf('type');
    var shopCol = headers.indexOf('shop');
    var dateCol = headers.indexOf('date');
    var rowsToDelete = [];

    for (var i = 1; i < data.length; i++) {
      var sheetDate = dateCol >= 0 ? cellDateString_(data[i][dateCol]) : '';
      var rowType = typeCol >= 0 ? String(data[i][typeCol] || '') : '';
      var sameId = idCol >= 0 && entry.id !== undefined && entry.id !== '' && String(data[i][idCol]) === String(entry.id);

      if (entry.type === 'activityLog' || entry.type === 'staffLog' || entry.type === 'attendance') {
        continue;
      } else if (entry.type === 'shopLocation') {
        if (rowType === 'shopLocation' && String(data[i][shopCol]) === String(entry.shop)) rowsToDelete.push(i);
      } else if (entry.type === 'employee' || entry.type === 'leaveRequest' || entry.type === 'salaryRecord') {
        if (sameId) rowsToDelete.push(i);
      } else if (entry.type === 'advanceOrder' || entry.type === 'recipe' || entry.type === 'rawMaterial' || entry.type === 'goodsInward') {
        if (sameId) rowsToDelete.push(i);
      } else if (entry.type === 'productOrder' || entry.type === 'wastage') {
        if (rowType === entry.type && String(data[i][shopCol]) === String(entry.shop) && sheetDate === entry.date) rowsToDelete.push(i);
      } else if (!entry.type) {
        if (!rowType && String(data[i][shopCol]) === String(entry.shop) && sheetDate === entry.date) rowsToDelete.push(i);
      }
    }

    if (rowsToDelete.length) {
      var currentHeaders = data[0].map(function (h) { return String(h); });
      archiveRows_(ss, currentHeaders, rowsToDelete.map(function (idx) { return data[idx]; }), 'replaced', auth.role);
      for (var d = rowsToDelete.length - 1; d >= 0; d--) {
        sheet.deleteRow(rowsToDelete[d] + 1);
      }
      replaced = rowsToDelete.length;
    }
  }

  sheet.appendRow(newRow);

  if (!entry.type) {
    var logEntry = {};
    Object.keys(entry).forEach(function (k) { logEntry[k] = entry[k]; });
    logEntry.type = 'staffLog';
    logEntry.id = entry.id + '_log_' + Date.now();
    JSON_FIELDS.forEach(function (f) { logEntry[f] = []; });
    sheet.appendRow(buildRow_(headers, logEntry));
  }

  if (sheet.getLastRow() > 2) {
    var sortDateIdx = headers.indexOf('date');
    if (sortDateIdx >= 0) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn())
        .sort({ column: sortDateIdx + 1, ascending: false });
    }
  }

  if (entry.type !== 'activityLog') {
    audit_(ss, auth.role, replaced ? 'update' : 'create', entry, replaced ? 'replaced ' + replaced + ' row(s)' : '');
  }

  return { success: true, message: 'Entry saved' };
}

function deleteEntry(id, params) {
  var auth = requireAuth(params, null, ALL_ROLES);
  if (id === undefined || id === null || String(id) === '') {
    return { success: false, error: 'Missing id' };
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet || sheet.getLastRow() < 2) {
    return { success: false, error: 'No entries found' };
  }

  var data = sheet.getDataRange().getValues();
  var headers = data[0].map(function (h) { return String(h); });
  var idCol = headers.indexOf('id');
  var typeCol = headers.indexOf('type');
  var shopCol = headers.indexOf('shop');
  var dateCol = headers.indexOf('date');

  for (var i = data.length - 1; i >= 1; i--) {
    if (idCol >= 0 && String(data[i][idCol]) === String(id)) {
      var record = {
        id: String(id),
        type: typeCol >= 0 ? String(data[i][typeCol] || '') : '',
        shop: shopCol >= 0 ? data[i][shopCol] : '',
        date: dateCol >= 0 ? cellDateString_(data[i][dateCol]) : ''
      };
      if (!canDeleteEntryForRole(auth, record)) {
        return { success: false, error: 'You do not have permission to delete this record' };
      }
      archiveRows_(ss, headers, [data[i]], 'deleted', auth.role);
      sheet.deleteRow(i + 1);
      audit_(ss, auth.role, 'delete', record, '');
      return { success: true, message: 'Deleted' };
    }
  }

  return { success: false, error: 'Entry not found' };
}

function deleteAllEntries(params) {
  var auth = requireAuth(params, null, ['owner']);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (sheet && sheet.getLastRow() > 1) {
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    var backup = sheet.copyTo(ss);
    backup.setName('Backup_Entries_' + stamp);
    pruneDeleteAllBackups_(ss);
    var count = sheet.getLastRow() - 1;
    sheet.deleteRows(2, count);
    audit_(ss, auth.role, 'deleteAll', {}, count + ' rows; backup tab Backup_Entries_' + stamp);
  }
  return { success: true, message: 'All entries deleted' };
}

function pruneDeleteAllBackups_(ss) {
  var backups = ss.getSheets().filter(function (s) { return s.getName().indexOf('Backup_Entries_') === 0; });
  backups.sort(function (a, b) { return a.getName() < b.getName() ? -1 : 1; });
  while (backups.length > DELETE_ALL_BACKUPS_KEPT) {
    ss.deleteSheet(backups.shift());
  }
}

// ─── PINs ─────────────────────────────────────────────────────────────────────

function hashSecret(value) {
  // Legacy format (unsalted). Only used to recognise old stored hashes.
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value));
  return 'sha256:' + Utilities.base64EncodeWebSafe(digest);
}

function getPepper_() {
  var props = PropertiesService.getScriptProperties();
  var pepper = props.getProperty('PIN_PEPPER');
  if (!pepper) {
    pepper = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('PIN_PEPPER', pepper);
  }
  return pepper;
}

function hashPinV2_(pin, salt) {
  var pepper = getPepper_();
  var h = Utilities.computeHmacSha256Signature(salt + ':' + String(pin), pepper);
  for (var i = 0; i < PIN_HASH_ROUNDS; i++) {
    h = Utilities.computeHmacSha256Signature(Utilities.base64Encode(h) + salt, pepper);
  }
  return Utilities.base64EncodeWebSafe(h);
}

function makePinHash_(pin) {
  var salt = Utilities.getUuid().replace(/-/g, '');
  return 'v2:' + salt + ':' + hashPinV2_(pin, salt);
}

function safeEquals_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function isStoredSecretMatch(input, storedValue) {
  var inputStr = String(input || '');
  var stored = String(storedValue || '');
  if (!stored || !inputStr) return { matched: false, needsUpgrade: false };
  if (stored.indexOf('v2:') === 0) {
    var parts = stored.split(':');
    if (parts.length !== 3) return { matched: false, needsUpgrade: false };
    return { matched: safeEquals_(hashPinV2_(inputStr, parts[1]), parts[2]), needsUpgrade: false };
  }
  if (stored.indexOf('sha256:') === 0) {
    var ok = safeEquals_(hashSecret(inputStr), stored);
    return { matched: ok, needsUpgrade: ok };
  }
  var plainOk = safeEquals_(inputStr, stored);
  return { matched: plainOk, needsUpgrade: plainOk };
}

/**
 * No PINs are written in code any more. Existing PINs in the Config tab keep working.
 * On a brand-new sheet, set the Script Property BOOTSTRAP_OWNER_PIN (8+ characters),
 * log in as owner, then set every other role's password from Settings.
 */
function ensureConfigRows(config) {
  var names = ['owner_pin', 'highway_pin', 'mainroad_pin', 'production_pin', 'ordering_pin', 'hr_pin'];
  for (var i = 0; i < names.length; i++) {
    var label = String(config.getRange('A' + (i + 1)).getValue());
    if (!label) config.getRange('A' + (i + 1)).setValue(names[i]);
  }
  var ownerVal = String(config.getRange('B1').getValue());
  if (!ownerVal || ownerVal === 'undefined' || ownerVal === 'null') {
    var bootstrap = PropertiesService.getScriptProperties().getProperty('BOOTSTRAP_OWNER_PIN');
    if (bootstrap && bootstrap.length >= 8) config.getRange('B1').setValue(makePinHash_(bootstrap));
  }
}

function verifyPin(pin, role) {
  if (!pin || String(pin).length > MAX_PIN_LENGTH) {
    return { success: true, valid: false };
  }

  var normalizedRole = normalizeRole(role);
  if (!ROLE_ROWS[normalizedRole]) {
    // Old behaviour fell back to the owner row for unknown roles; that is no longer allowed.
    return { success: true, valid: false };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = getOrCreateSheet_(ss, CONFIG_SHEET);
  ensureConfigRows(config);

  var props = PropertiesService.getScriptProperties();
  var failKey = 'pin_fails_' + normalizedRole;
  var lockKey = 'pin_lock_' + normalizedRole;
  var streakKey = 'pin_lockstreak_' + normalizedRole;
  var lockUntil = parseInt(props.getProperty(lockKey) || '0', 10);
  if (lockUntil > Date.now()) {
    var waitSec = Math.ceil((lockUntil - Date.now()) / 1000);
    return { success: true, valid: false, locked: true, message: 'Too many attempts. Try again in ' + waitSec + 's' };
  }

  var row = ROLE_ROWS[normalizedRole];
  var storedPin = String(config.getRange('B' + row).getValue());
  var match = isStoredSecretMatch(pin, storedPin);

  if (match.matched) {
    if (match.needsUpgrade) {
      config.getRange('B' + row).setValue(makePinHash_(pin));
    }
    props.deleteProperty(failKey);
    props.deleteProperty(lockKey);
    props.deleteProperty(streakKey);
    return { success: true, valid: true, token: createAuthToken(normalizedRole), role: normalizedRole };
  }

  var fails = parseInt(props.getProperty(failKey) || '0', 10) + 1;
  props.setProperty(failKey, String(fails));
  if (fails >= PIN_MAX_FAILS) {
    // 1 min, then 2, 4, 8, capped at 15 min for repeated lockouts.
    var streak = parseInt(props.getProperty(streakKey) || '0', 10);
    var lockMs = Math.min(15, Math.pow(2, streak)) * 60000;
    props.setProperty(lockKey, String(Date.now() + lockMs));
    props.setProperty(streakKey, String(streak + 1));
    props.setProperty(failKey, '0');
    audit_(ss, normalizedRole, 'loginLocked', {}, fails + ' wrong PINs; locked ' + (lockMs / 60000) + ' min');
  }
  return { success: true, valid: false };
}

function changePin(data, params) {
  var auth = requireAuth(params, data, ['owner']);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = getOrCreateSheet_(ss, CONFIG_SHEET);
  ensureConfigRows(config);

  var ownerPin = String(config.getRange('B1').getValue());
  if (!isStoredSecretMatch(data.currentPin, ownerPin).matched) {
    return { success: false, error: 'Owner password is wrong' };
  }
  var newPin = data.newPin === undefined || data.newPin === null ? '' : String(data.newPin);
  if (newPin.length < 8 || newPin.length > MAX_PIN_LENGTH) {
    return { success: false, error: 'Password must be at least 8 characters' };
  }

  var role = normalizeRole(data.role || 'owner');
  if (!ROLE_ROWS[role]) {
    return { success: false, error: 'Unknown role: ' + role };
  }

  config.getRange('B' + ROLE_ROWS[role]).setValue(makePinHash_(newPin));
  audit_(ss, auth.role, 'changePin', {}, 'password changed for ' + role);
  return { success: true, message: role + ' password updated' };
}

// ─── Attendance ───────────────────────────────────────────────────────────────

function haversineMeters_(lat1, lng1, lat2, lng2) {
  var R = 6371000;
  var toRad = function (d) { return d * Math.PI / 180; };
  var dLat = toRad(lat2 - lat1);
  var dLng = toRad(lng2 - lng1);
  var a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return 2 * R * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

function isValidCoord_(lat, lng) {
  return typeof lat === 'number' && typeof lng === 'number' && isFinite(lat) && isFinite(lng) &&
    Math.abs(lat) <= 90 && Math.abs(lng) <= 180 && !(lat === 0 && lng === 0);
}

function readRows_(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return { headers: [], rows: [] };
  var data = sheet.getDataRange().getValues();
  var headers = data[0].map(function (h) { return String(h); });
  var rows = [];
  for (var i = 1; i < data.length; i++) {
    var obj = {};
    for (var j = 0; j < headers.length; j++) obj[headers[j]] = data[i][j];
    rows.push(obj);
  }
  return { headers: headers, rows: rows };
}

/**
 * Adds serverDistance (metres) and geoVerified ("yes"/"no"/"no location"/"no gps")
 * computed on the server. If onlyShop is given, measures against that shop; otherwise the nearest.
 */
function addServerGeoCheck_(ss, sheet, entry, onlyShop, preloadedRows) {
  var rows = preloadedRows || readRows_(sheet).rows;
  var locations = rows.filter(function (r) {
    return String(r.type) === 'shopLocation' && (onlyShop === null || onlyShop === undefined || String(r.shop) === String(onlyShop));
  });
  var lat = Number(entry.lat), lng = Number(entry.lng);
  if (entry.lat === undefined || entry.lat === '' || !isValidCoord_(lat, lng)) {
    entry.geoVerified = 'no gps';
    return null;
  }
  var best = null;
  locations.forEach(function (l) {
    var llat = Number(l.lat), llng = Number(l.lng);
    if (!isValidCoord_(llat, llng)) return;
    var d = haversineMeters_(lat, lng, llat, llng);
    if (!best || d < best.distance) best = { distance: d, radius: Number(l.radiusMeters) || 200, shop: l.shop };
  });
  if (!best) {
    entry.geoVerified = 'no location';
    return null;
  }
  entry.serverDistance = Math.round(best.distance);
  var accuracy = Math.max(0, Math.min(Number(entry.gpsAccuracy) || 0, 100)); // allow up to 100 m GPS error
  entry.geoVerified = best.distance <= best.radius + accuracy ? 'yes' : 'no';
  return best;
}

function getEmployeeList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  var employees = [];
  readRows_(sheet).rows.forEach(function (row) {
    if (String(row.type) === 'employee' && row.status !== 'inactive') {
      employees.push({ id: row.id, name: String(row.name || ''), shop: row.shop });
    }
  });
  return { success: true, data: employees };
}

function saveAttendancePublic(entry) {
  if (!entry || !entry.empId || !entry.action) {
    return { success: false, error: 'Missing required attendance fields' };
  }
  if (entry.action !== 'clockIn' && entry.action !== 'clockOut') {
    return { success: false, error: 'Invalid action' };
  }

  var empId = String(entry.empId);
  var cache = CacheService.getScriptCache();
  var rateKey = 'att_rate:' + empId;
  var recent = parseInt(cache.get(rateKey) || '0', 10);
  if (recent >= ATTENDANCE_MAX_PER_10_MIN) {
    return { success: false, error: 'Too many attendance attempts. Please wait 10 minutes.' };
  }
  cache.put(rateKey, String(recent + 1), 600);

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet_(ss, SHEET_NAME);
  var all = readRows_(sheet).rows;

  // The employee must exist and be active. Use the server's copy of name and shop.
  var employee = null;
  for (var i = 0; i < all.length; i++) {
    if (String(all[i].type) === 'employee' && String(all[i].id) === empId) { employee = all[i]; break; }
  }
  if (!employee || employee.status === 'inactive') {
    return { success: false, error: 'Employee not found or inactive' };
  }

  // Double-tap / retry protection: same person, same action within 2 minutes.
  var now = Date.now();
  for (var k = 0; k < all.length; k++) {
    var r = all[k];
    if (String(r.type) === 'attendance' && String(r.empId) === empId && r.action === entry.action) {
      var t = r.savedAt instanceof Date ? r.savedAt.getTime() : Date.parse(String(r.savedAt));
      if (t && now - t < ATTENDANCE_DUPLICATE_SEC * 1000) {
        return { success: true, message: 'Attendance already recorded', duplicate: true };
      }
    }
  }

  entry.empName = String(employee.name || entry.empName || '');
  entry.shop = employee.shop !== '' && employee.shop !== undefined ? employee.shop : entry.shop;
  entry.type = 'attendance';
  entry.savedBy = 'self';
  entry.id = Utilities.getUuid(); // never trust a client-supplied id on a public endpoint
  entry.date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  entry.savedAt = new Date().toISOString();
  delete entry.distanceFromShop;
  delete entry.isWithinGeofence;

  var geo = addServerGeoCheck_(ss, sheet, entry, entry.shop, all);
  if (geo) entry.distanceFromShop = Math.round(geo.distance);

  var headers = getSheetHeaders(sheet, entry);
  sheet.appendRow(buildRow_(headers, entry));
  audit_(ss, 'self', 'attendance', entry, entry.action + ' ' + entry.empName + ' geo=' + entry.geoVerified);
  return { success: true, message: 'Attendance saved', geoVerified: entry.geoVerified };
}

function getAttendanceToday() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return { success: true, data: [] };
  var todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var data = sheet.getDataRange().getValues();
  var headers = data[0].map(function (h) { return String(h); });
  var typeCol = headers.indexOf('type');
  var dateCol = headers.indexOf('date');
  var hidden = ['selfie', 'photo', 'photoUrl', 'lat', 'lng']; // public endpoint: no photos or exact location
  var records = [];
  for (var i = 1; i < data.length; i++) {
    if (typeCol >= 0 && String(data[i][typeCol]) === 'attendance') {
      if (cellDateString_(data[i][dateCol]) === todayStr) {
        var row = {};
        for (var j = 0; j < headers.length; j++) {
          if (hidden.indexOf(headers[j]) >= 0) continue;
          var val = data[i][j];
          if (NUMBER_FIELDS.indexOf(headers[j]) >= 0) val = Number(val) || 0;
          row[headers[j]] = val;
        }
        records.push(row);
      }
    }
  }
  return { success: true, data: records };
}

// ─── Owner tools (run from the Apps Script editor) ────────────────────────────

/** Run once: creates a free daily 2 AM backup of the whole spreadsheet in Google Drive. */
function setupDailyBackup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(2).create();
  dailyBackup();
  Logger.log('Daily backup scheduled for 2 AM. First backup created in Drive folder "' + BACKUP_FOLDER_NAME + '".');
}

function dailyBackup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var folders = DriveApp.getFoldersByName(BACKUP_FOLDER_NAME);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(BACKUP_FOLDER_NAME);
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HHmm');
  DriveApp.getFileById(ss.getId()).makeCopy(ss.getName() + ' backup ' + stamp, folder);

  var files = [];
  var it = folder.getFiles();
  while (it.hasNext()) files.push(it.next());
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  for (var i = DAILY_BACKUPS_KEPT; i < files.length; i++) files[i].setTrashed(true);
}

/** Emergency PIN reset. Fill in ROLE and NEW_PIN, run, then clear them again. */
function resetRolePin() {
  var ROLE = '';     // owner, highway, mainroad, production, ordering or hr
  var NEW_PIN = '';  // at least 8 characters
  if (!ROLE_ROWS[ROLE] || NEW_PIN.length < 8) throw new Error('Set ROLE and an 8+ character NEW_PIN inside resetRolePin first.');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = getOrCreateSheet_(ss, CONFIG_SHEET);
  ensureConfigRows(config);
  config.getRange('B' + ROLE_ROWS[ROLE]).setValue(makePinHash_(NEW_PIN));
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty('pin_lock_' + ROLE);
  props.deleteProperty('pin_fails_' + ROLE);
  props.deleteProperty('pin_lockstreak_' + ROLE);
  audit_(ss, 'editor', 'resetPin', {}, 'reset for ' + ROLE);
  Logger.log('PIN reset for ' + ROLE + '. Now clear NEW_PIN from the code.');
}

/** Puts back the most recently archived copy of a record. Fill in ID and run. */
function restoreEntryById() {
  var ID = '';
  if (!ID) throw new Error('Set ID inside restoreEntryById first.');
  return withLock_(function () {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var archive = ss.getSheetByName(ARCHIVE_SHEET);
    var arch = readRows_(archive);
    var found = null;
    for (var i = arch.rows.length - 1; i >= 0; i--) {
      if (String(arch.rows[i].id) === String(ID)) { found = arch.rows[i]; break; }
    }
    if (!found) throw new Error('No archived copy found for id ' + ID);
    var entry = {};
    Object.keys(found).forEach(function (k) {
      if (k !== 'archivedAt' && k !== 'archiveReason' && k !== 'archivedBy') entry[k] = found[k];
    });
    var sheet = getOrCreateSheet_(ss, SHEET_NAME);
    var headers = getSheetHeaders(sheet, entry);
    var row = headers.map(function (h) {
      var v = entry[h];
      return v === undefined || v === null ? '' : guardText_(v);
    });
    sheet.appendRow(row);
    audit_(ss, 'editor', 'restore', entry, 'restored from ' + found.archiveReason + ' at ' + found.archivedAt);
    Logger.log('Restored ' + ID + '. If a newer version also exists, delete the one you do not want.');
  });
}

function healthCheck() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var report = { version: VERSION };
  [SHEET_NAME, CONFIG_SHEET, AUDIT_SHEET, ARCHIVE_SHEET, ERROR_SHEET].forEach(function (n) {
    var s = ss.getSheetByName(n);
    report[n] = s ? Math.max(0, s.getLastRow() - 1) + ' rows' : 'missing';
  });
  var config = ss.getSheetByName(CONFIG_SHEET);
  if (config) {
    Object.keys(ROLE_ROWS).forEach(function (role) {
      var v = String(config.getRange('B' + ROLE_ROWS[role]).getValue());
      report['pin_' + role] = !v ? 'NOT SET' : v.indexOf('v2:') === 0 ? 'secure' : 'old format (upgrades on next login)';
    });
  }
  report.dailyBackup = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'dailyBackup'; })
    ? 'on' : 'OFF — run setupDailyBackup';
  Logger.log(JSON.stringify(report, null, 2));
  return report;
}
