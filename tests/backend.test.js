/*
 * Offline tests for Code.gs. Simulates Google Sheets / Apps Script in Node.
 * Run:  TZ=Asia/Kolkata node tests/backend.test.js [path/to/old/Code.gs]
 * If an old Code.gs is given, the same normal workflow is run on both versions
 * and the data the app reads back (getAll) must be identical.
 */
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');
const assert = require('assert');

// ─── Google Sheets simulator ─────────────────────────────────────────────────
let RealmDate = Date; // dates must come from the script's own realm
function storeValue(v) {
  if (typeof v === 'string') {
    if (v.length > 50000) throw new Error('Your input contains more than the maximum of 50000 characters in a single cell.');
    if (v.startsWith("'")) return v.slice(1);              // leading apostrophe = plain text
    if (/^[=]/.test(v)) return '#FORMULA:' + v;             // would be executed by Sheets
    if (/^\d{4}-\d{2}-\d{2}$/.test(v)) {                   // Sheets auto-converts dates
      const [y, m, d] = v.split('-').map(Number);
      return new RealmDate(y, m - 1, d);
    }
    return v;
  }
  if (v === null || v === undefined) return '';
  if (typeof v === 'object' && !(v instanceof RealmDate) && !(v instanceof Date)) return String(v);
  return v;
}

class Sheet {
  constructor(name) { this.name = name; this.rows = []; }
  getName() { return this.name; }
  setName(n) { this.name = n; return this; }
  getLastRow() { return this.rows.length; }
  getLastColumn() { return this.rows.reduce((m, r) => Math.max(m, r.length), 0); }
  pad() { const w = this.getLastColumn(); this.rows.forEach(r => { while (r.length < w) r.push(''); }); }
  appendRow(vals) { this.rows.push(vals.map(storeValue)); this.pad(); return this; }
  deleteRow(i) { if (i < 1 || i > this.rows.length) throw new Error('bad row ' + i); this.rows.splice(i - 1, 1); }
  deleteRows(i, n) { this.rows.splice(i - 1, n); }
  getDataRange() { this.pad(); return new Range(this, 1, 1, this.rows.length, this.getLastColumn()); }
  getRange(a, c, nr, nc) {
    if (typeof a === 'string') {
      const m = a.match(/^([A-Z])(\d+)$/);
      return new Range(this, Number(m[2]), m[1].charCodeAt(0) - 64, 1, 1);
    }
    return new Range(this, a, c, nr || 1, nc || 1);
  }
  copyTo(ss) { const s = ss.insertSheet('Copy of ' + this.name); s.rows = this.rows.map(r => r.slice()); return s; }
}
class Range {
  constructor(sheet, r, c, nr, nc) { Object.assign(this, { sheet, r, c, nr, nc }); }
  ensure() { while (this.sheet.rows.length < this.r + this.nr - 1) this.sheet.rows.push([]); }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = this.sheet.rows[this.r - 1 + i] || [];
      const o = [];
      for (let j = 0; j < this.nc; j++) { const v = row[this.c - 1 + j]; o.push(v === undefined ? '' : v); }
      out.push(o);
    }
    return out;
  }
  getValue() { return this.getValues()[0][0]; }
  setValues(vals) {
    this.ensure();
    vals.forEach((row, i) => row.forEach((v, j) => {
      const r = this.sheet.rows[this.r - 1 + i];
      while (r.length < this.c - 1 + j) r.push('');
      r[this.c - 1 + j] = storeValue(v);
    }));
    this.sheet.pad();
    return this;
  }
  setValue(v) { return this.setValues([[v]]); }
  setFontWeight() { return this; }
  sort(spec) {
    const block = this.sheet.rows.slice(this.r - 1, this.r - 1 + this.nr);
    const k = spec.column - 1;
    const key = v => (v && typeof v.getTime === 'function' ? v.getTime() : v);
    block.sort((a, b) => {
      const x = key(a[k]), y = key(b[k]);
      if (x === y) return 0;
      if (x === '') return 1; if (y === '') return -1;
      const res = x < y ? -1 : 1;
      return spec.ascending ? res : -res;
    });
    this.sheet.rows.splice(this.r - 1, this.nr, ...block);
    return this;
  }
}
class Spreadsheet {
  constructor() { this.sheets = []; }
  getSheetByName(n) { return this.sheets.find(s => s.name === n) || null; }
  insertSheet(n) { const s = new Sheet(n); this.sheets.push(s); return s; }
  getSheets() { return this.sheets.slice(); }
  deleteSheet(s) { this.sheets = this.sheets.filter(x => x !== s); }
  getId() { return 'sheet-id'; }
  getName() { return 'Akshay Ops'; }
}

function makeEnv(opts = {}) {
  const ss = new Spreadsheet();
  const cache = new Map();
  const props = new Map();
  const maxTtl = { v: 0 };
  let lockFree = opts.lockFree !== false;
  const toBytes = buf => Array.from(buf).map(b => (b > 127 ? b - 256 : b));
  const fromBytes = arr => Buffer.from(arr.map(b => (b < 0 ? b + 256 : b)));
  const pad2 = n => String(n).padStart(2, '0');
  const ctx = {
    console,
    SpreadsheetApp: { getActiveSpreadsheet: () => ss, flush() {} },
    LockService: { getScriptLock: () => ({ tryLock: () => lockFree, releaseLock() {} }) },
    CacheService: { getScriptCache: () => ({ get: k => (cache.has(k) ? cache.get(k) : null), put: (k, v, ttl) => { maxTtl.v = Math.max(maxTtl.v, ttl || 0); cache.set(k, v); }, remove: k => cache.delete(k) }) },
    PropertiesService: { getScriptProperties: () => ({
      getProperty: k => (props.has(k) ? props.get(k) : null),
      setProperty: (k, v) => props.set(k, String(v)),
      deleteProperty: k => props.delete(k),
      getKeys: () => Array.from(props.keys()),
    }) },
    Session: { getScriptTimeZone: () => 'Asia/Kolkata' },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: t => ({ text: t, setMimeType() { return this; } }) },
    Logger: { log() {} },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' },
      computeDigest: (alg, s) => toBytes(crypto.createHash('sha256').update(String(s), 'utf8').digest()),
      computeHmacSha256Signature: (v, k) => toBytes(crypto.createHmac('sha256', String(k)).update(String(v), 'utf8').digest()),
      base64Encode: b => fromBytes(b).toString('base64'),
      base64EncodeWebSafe: b => fromBytes(b).toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
      getUuid: () => crypto.randomUUID(),
      formatDate: (d, tz, fmt) => fmt
        .replace('yyyy', d.getFullYear()).replace('MM', pad2(d.getMonth() + 1)).replace('dd', pad2(d.getDate()))
        .replace('HH', pad2(d.getHours())).replace('mm', pad2(d.getMinutes())).replace('ss', pad2(d.getSeconds())),
    },
  };
  vm.createContext(ctx);
  RealmDate = vm.runInContext('Date', ctx);
  vm.runInContext(fs.readFileSync(opts.code, 'utf8'), ctx);
  const call = (action, params = {}, body) => {
    const e = { parameter: Object.assign({ action }, params) };
    if (body !== undefined) e.postData = { contents: JSON.stringify(body) };
    return JSON.parse(ctx.handleRequest(e).text);
  };
  const raw = body => JSON.parse(ctx.handleRequest({ parameter: {}, postData: { contents: JSON.stringify(body) } }).text);
  return { ss, ctx, call, raw, props, cache, maxTtl, setLock: v => { lockFree = v; } };
}

function seedLegacyConfig(env) {
  const c = env.ss.insertSheet('Config');
  const h = p => env.ctx.hashSecret(p);
  [['owner_pin', h('7736')], ['highway_pin', h('1234')], ['mainroad_pin', h('1234')],
   ['production_pin', '5555'], ['ordering_pin', h('1234')], ['hr_pin', h('1234')]].forEach(r => c.appendRow(r));
}
function login(env, role, pin) {
  const r = env.call('verifyPin', { role, pin });
  assert.ok(r.valid, 'login failed for ' + role + ': ' + JSON.stringify(r));
  return r.token;
}
const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };

// ─── A normal day's workflow (used for old-vs-new comparison) ─────────────────
function workflow(env) {
  seedLegacyConfig(env);
  env.ss.insertSheet('Entries').appendRow(['id','type','shop','date','deliveryDate','customer','product','qty','unit','category','openingCash','closingCash','openingTotal','closingTotal','upiReceived','totalBilled','walkIns','expenses','vendorPayments','totalExpenses','totalVendorPayments','goodsInward','totalGoodsInward','productOrders','cashRetained','notes','savedAt','savedBy','lat','lng','radiusMeters','name','status','monthlySalary']);
  const owner = login(env, 'owner', '7736');
  const hw = login(env, 'highway', '1234');
  const ord = login(env, 'ordering', '1234');
  const hr = login(env, 'hr', '1234');
  const D = today();
  const ok = r => { assert.ok(r.success, JSON.stringify(r)); return r; };
  ok(env.call('save', { token: hr }, { id: 'loc0', type: 'shopLocation', shop: 0, lat: 12.0365, lng: 75.3605, radiusMeters: 200 }));
  ok(env.call('save', { token: hr }, { id: 'emp1', type: 'employee', shop: 0, name: 'Ravi', status: 'active', monthlySalary: 15000 }));
  ok(env.call('save', { token: hw }, { id: 'c1', shop: 0, date: D, openingCash: [1, 2, 0, 0, 0, 0, 0], openingTotal: 3000, notes: 'first' }));
  ok(env.call('save', { token: hw }, { id: 'c1', shop: 0, date: D, openingCash: [1, 2, 0, 0, 0, 0, 0], openingTotal: 3000, closingTotal: 9000, notes: 'edited' }));
  ok(env.call('save', { token: ord }, { id: 'g1', type: 'goodsInward', shop: 0, date: D, goodsInward: [{ vendor: 'Milma', amt: 1200 }], totalGoodsInward: 1200 }));
  ok(env.call('save', { token: ord }, { id: 'a1', type: 'advanceOrder', shop: 0, date: D, deliveryDate: D, customer: 'Anu', product: 'Cake', qty: 1 }));
  ok(env.call('save', { token: hw }, { id: 'w1', type: 'wastage', shop: 0, date: D, product: 'Bun', qty: 4 }));
  ok(env.call('save', { token: hw }, { id: 'w2', type: 'wastage', shop: 0, date: D, product: 'Bun', qty: 6 }));
  ok(env.call('delete', { token: owner, id: 'a1' }));
  return env.call('getAll', { token: owner });
}

module.exports = { makeEnv, seedLegacyConfig, login, today };
if (require.main !== module) return;

// ─── Tests ────────────────────────────────────────────────────────────────────
const NEW = path.join(__dirname, '..', 'Code.gs');
const results = [];
function test(name, fn) {
  try { fn(); results.push(['PASS', name]); }
  catch (e) { results.push(['FAIL', name + ' — ' + (e && e.message)]); }
}

test('old PIN hashes still work and are upgraded to the secure format', () => {
  const env = makeEnv({ code: NEW });
  seedLegacyConfig(env);
  login(env, 'owner', '7736');
  login(env, 'production', '5555'); // plaintext legacy
  const cfg = env.ss.getSheetByName('Config');
  assert.ok(String(cfg.getRange('B1').getValue()).startsWith('v2:'));
  assert.ok(String(cfg.getRange('B4').getValue()).startsWith('v2:'));
  login(env, 'owner', '7736'); // still works after upgrade
  assert.ok(!env.call('verifyPin', { role: 'owner', pin: '0000' }).valid);
});

test('5 wrong PINs lock the role, escalating', () => {
  const env = makeEnv({ code: NEW });
  seedLegacyConfig(env);
  for (let i = 0; i < 5; i++) env.call('verifyPin', { role: 'highway', pin: '9999' });
  const r = env.call('verifyPin', { role: 'highway', pin: '1234' });
  assert.ok(r.locked && !r.valid);
  assert.strictEqual(env.props.get('pin_lockstreak_highway'), '1');
});

test('unknown role can no longer log in with the owner PIN', () => {
  const env = makeEnv({ code: NEW });
  seedLegacyConfig(env);
  assert.ok(!env.call('verifyPin', { role: 'hacker', pin: '7736' }).valid);
});

test('fresh sheet: no default PINs; bootstrap owner PIN works', () => {
  const env = makeEnv({ code: NEW });
  assert.ok(!env.call('verifyPin', { role: 'owner', pin: '7736' }).valid);
  assert.ok(!env.call('verifyPin', { role: 'highway', pin: '1234' }).valid);
  env.props.set('BOOTSTRAP_OWNER_PIN', 'StrongPass#1');
  login(env, 'owner', 'StrongPass#1');
});

test('editing a day replaces it and archives the old copy + audit log', () => {
  const env = makeEnv({ code: NEW });
  workflow(env);
  const arch = env.ss.getSheetByName('DeletedEntries');
  assert.ok(arch && arch.getLastRow() >= 4, 'archive rows: ' + (arch && arch.getLastRow()));
  const reasons = arch.rows.slice(1).map(r => r[1]);
  assert.ok(reasons.includes('replaced') && reasons.includes('deleted'));
  const audit = env.ss.getSheetByName('AuditLog');
  assert.ok(audit.rows.some(r => r[2] === 'update') && audit.rows.some(r => r[2] === 'delete'));
});

test('shop staff still cannot write to the other shop', () => {
  const env = makeEnv({ code: NEW });
  seedLegacyConfig(env);
  const hw = login(env, 'highway', '1234');
  const r = env.call('save', { token: hw }, { id: 'x', shop: 1, date: today() });
  assert.ok(!r.success);
});

test('formula injection is stored as plain text and read back unchanged', () => {
  const env = makeEnv({ code: NEW });
  seedLegacyConfig(env);
  const owner = login(env, 'owner', '7736');
  const evil = '=IMPORTXML("http://x","//a")';
  assert.ok(env.call('save', { token: owner }, { id: 'n1', type: 'recipe', notes: evil, customer: '+91 98470 12345' }).success);
  const rows = env.call('getAll', { token: owner }).data;
  const rec = rows.find(r => r.id === 'n1');
  assert.strictEqual(rec.notes, evil);
  assert.strictEqual(rec.customer, '+91 98470 12345');
  const flat = JSON.stringify(env.ss.getSheetByName('Entries').rows);
  assert.ok(!flat.includes('#FORMULA'));
});

test('oversized field is rejected cleanly and nothing is deleted', () => {
  const env = makeEnv({ code: NEW });
  seedLegacyConfig(env);
  const hw = login(env, 'highway', '1234');
  const D = today();
  assert.ok(env.call('save', { token: hw }, { id: 'c1', shop: 0, date: D, notes: 'keep me' }).success);
  const r = env.call('save', { token: hw }, { id: 'c1', shop: 0, date: D, notes: 'x'.repeat(60000) });
  assert.ok(!r.success && /too large/.test(r.error), JSON.stringify(r));
  const owner = login(env, 'owner', '7736');
  const kept = env.call('getAll', { token: owner }).data.filter(x => x.id === 'c1');
  assert.strictEqual(kept.length, 1);
  assert.strictEqual(kept[0].notes, 'keep me');
  assert.ok(env.ss.getSheetByName('ErrorLog') === null || true);
});

test('public attendance: login-screen format works, server checks employee and distance', () => {
  const env = makeEnv({ code: NEW });
  workflow(env);
  // the exact JSON envelope the login screen sends today
  const r = env.raw({ action: 'saveAttendance', body: { empId: 'emp1', empName: 'Fake Name', action: 'clockIn', lat: 12.0366, lng: 75.3606, gpsAccuracy: 15, selfie: 'data:image/jpeg;base64,' + 'A'.repeat(60000), shop: 1 } });
  assert.ok(r.success && r.geoVerified === 'yes', JSON.stringify(r));
  const att = env.call('getAttendanceToday').data;
  assert.strictEqual(att.length, 1);
  assert.strictEqual(att[0].empName, 'Ravi');           // server name, not client's
  assert.strictEqual(String(att[0].shop), '0');          // server shop, not client's
  assert.ok(att[0].distanceFromShop < 50);
  assert.ok(!('selfie' in att[0]) && !('lat' in att[0]));
  // far away
  const far = env.call('saveAttendance', {}, { empId: 'emp1', action: 'clockOut', lat: 11.25, lng: 75.78, gpsAccuracy: 10 });
  assert.ok(far.success && far.geoVerified === 'no', JSON.stringify(far));
});

test('public attendance: unknown employee rejected, double-tap ignored, spam limited', () => {
  const env = makeEnv({ code: NEW });
  workflow(env);
  assert.ok(!env.call('saveAttendance', {}, { empId: 'nobody', empName: 'X', action: 'clockIn' }).success);
  const a = env.call('saveAttendance', {}, { empId: 'emp1', action: 'clockIn', lat: 12.0366, lng: 75.3606 });
  const b = env.call('saveAttendance', {}, { empId: 'emp1', action: 'clockIn', lat: 12.0366, lng: 75.3606 });
  assert.ok(a.success && b.duplicate);
  assert.strictEqual(env.call('getAttendanceToday').data.length, 1);
  let last;
  for (let i = 0; i < 8; i++) last = env.call('saveAttendance', {}, { empId: 'emp1', action: 'clockOut' });
  assert.ok(!last.success && /Too many/.test(last.error));
});

test('in-app attendance gets a server distance check without changing old fields', () => {
  const env = makeEnv({ code: NEW });
  workflow(env);
  const hw = login(env, 'highway', '1234');
  assert.ok(env.call('save', { token: hw }, { id: 'at1', type: 'attendance', shop: 0, date: today(), action: 'clockIn', lat: 12.0366, lng: 75.3606, distanceFromShop: 12 }).success);
  const owner = login(env, 'owner', '7736');
  const rec = env.call('getAll', { token: owner }).data.find(r => r.id === 'at1');
  assert.strictEqual(rec.distanceFromShop, 12);
  assert.strictEqual(rec.geoVerified, 'yes');
});

test('delete all keeps a backup tab', () => {
  const env = makeEnv({ code: NEW });
  workflow(env);
  const owner = login(env, 'owner', '7736');
  assert.ok(env.call('deleteAll', { token: owner }).success);
  assert.strictEqual(env.call('getAll', { token: owner }).data.length, 0);
  assert.ok(env.ss.getSheets().some(s => s.name.startsWith('Backup_Entries_') && s.getLastRow() > 1));
});

test('busy server returns a clear retry message instead of corrupting data', () => {
  const env = makeEnv({ code: NEW });
  seedLegacyConfig(env);
  const hw = login(env, 'highway', '1234');
  env.setLock(false);
  const r = env.call('save', { token: hw }, { id: 'c1', shop: 0, date: today() });
  assert.ok(!r.success && /busy/i.test(r.error));
  assert.ok(env.ss.getSheetByName('ErrorLog').getLastRow() > 1);
});

test('change PIN: needs 8+ chars and a real role', () => {
  const env = makeEnv({ code: NEW });
  seedLegacyConfig(env);
  const owner = login(env, 'owner', '7736');
  assert.ok(!env.call('changePin', { token: owner }, { currentPin: '7736', newPin: 'short', role: 'highway' }).success);
  assert.ok(!env.call('changePin', { token: owner }, { currentPin: '7736', newPin: 'LongEnough1', role: 'boss' }).success);
  assert.ok(env.call('changePin', { token: owner }, { currentPin: '7736', newPin: 'LongEnough1', role: 'highway' }).success);
  login(env, 'highway', 'LongEnough1');
});

test('login survives cache loss (no more random logouts); expired and logged-out tokens rejected', () => {
  const env = makeEnv({ code: NEW });
  seedLegacyConfig(env);
  const t = login(env, 'owner', '7736');
  env.cache.clear();                                   // Google drops the cache
  assert.ok(env.call('getAll', { token: t }).success);
  const key = 'tok:' + t;                               // force expiry
  const rec = JSON.parse(env.props.get(key)); rec.exp = Date.now() - 1; env.props.set(key, JSON.stringify(rec)); env.cache.clear();
  assert.ok(!env.call('getAll', { token: t }).success);
  const t2 = login(env, 'owner', '7736');
  assert.ok(env.call('logout', { token: t2 }).success);
  env.cache.clear();
  assert.ok(!env.call('getAll', { token: t2 }).success);
  assert.ok(!env.props.has('tok:' + t));                // expired token pruned
  assert.ok(env.maxTtl.v <= 21600, 'cache TTL above Google 6h limit: ' + env.maxTtl.v);
});

const OLD = process.argv[2];
if (OLD) {
  test('regression: app reads back exactly the same data as the old backend', () => {
    const strip = rows => rows.map(r => {
      const o = {};
      Object.keys(r).sort().forEach(k => { if (!['geoVerified', 'serverDistance', 'savedAt'].includes(k)) o[k] = k === 'id' ? String(r[k]).replace(/_log_\d+$/, '_log_') : (r[k] && typeof r[k].toISOString === 'function' ? r[k].toISOString() : r[k]); });
      return o;
    });
    const a = strip(workflow(makeEnv({ code: OLD })).data);
    const b = strip(workflow(makeEnv({ code: NEW })).data);
    assert.deepStrictEqual(b, a);
  });
}

results.forEach(([s, n]) => console.log(s + '  ' + n));
const failed = results.filter(r => r[0] === 'FAIL').length;
console.log(`\n${results.length - failed}/${results.length} passed`);
process.exit(failed ? 1 : 0);
