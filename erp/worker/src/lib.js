// Shared helpers: HTTP, validation, dates, passwords, sessions, roles, audit.

export class HttpError extends Error {
  constructor(status, message) {
    super(message);
    this.status = status;
  }
}

export function json(data, status = 200, headers = {}) {
  return new Response(JSON.stringify(data), {
    status,
    headers: { 'content-type': 'application/json; charset=utf-8', ...headers },
  });
}

// ─── Dates (business dates are IST) ─────────────────────────────────────────
export function istToday() {
  return new Date(Date.now() + 5.5 * 3600e3).toISOString().slice(0, 10);
}
export function addDays(day, n) {
  const d = new Date(day + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}
export function weekday(day) {
  return new Date(day + 'T00:00:00Z').getUTCDay(); // 0 = Sunday
}
export function daysBetween(a, b) {
  return Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 86400e3);
}

// ─── Validation ─────────────────────────────────────────────────────────────
const bad = (msg) => { throw new HttpError(400, msg); };

export const v = {
  day(x, name = 'date') {
    if (typeof x !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(x) || Number.isNaN(Date.parse(x + 'T00:00:00Z'))) bad(`Invalid ${name}`);
    return x;
  },
  optDay(x, name) { return x === undefined || x === null || x === '' ? null : v.day(x, name); },
  time(x, name = 'time') {
    if (x === undefined || x === null || x === '') return null;
    if (typeof x !== 'string' || !/^([01]\d|2[0-3]):[0-5]\d$/.test(x)) bad(`Invalid ${name} (use HH:MM)`);
    return x;
  },
  int(x, name, { min = -Infinity, max = Infinity } = {}) {
    const n = typeof x === 'string' && x.trim() !== '' ? Number(x) : x;
    if (!Number.isInteger(n) || n < min || n > max) bad(`Invalid ${name}`);
    return n;
  },
  optInt(x, name, opts) { return x === undefined || x === null || x === '' ? null : v.int(x, name, opts); },
  num(x, name, { min = -Infinity, max = Infinity } = {}) {
    const n = typeof x === 'string' && x.trim() !== '' ? Number(x) : x;
    if (typeof n !== 'number' || !Number.isFinite(n) || n < min || n > max) bad(`Invalid ${name}`);
    return Math.round(n * 10000) / 10000;
  },
  optNum(x, name, opts) { return x === undefined || x === null || x === '' ? null : v.num(x, name, opts); },
  paise(x, name) { return v.int(x, name, { min: 0, max: 1e11 }); },
  str(x, name, { max = 200, min = 1 } = {}) {
    if (typeof x !== 'string') bad(`Invalid ${name}`);
    const s = x.trim();
    if (s.length < min || s.length > max) bad(min > 0 && !s.length ? `${name} is required` : `${name} is too long`);
    return s;
  },
  optStr(x, name, opts = {}) {
    if (x === undefined || x === null || (typeof x === 'string' && x.trim() === '')) return null;
    return v.str(x, name, { ...opts, min: 0 });
  },
  oneOf(x, list, name) {
    if (!list.includes(x)) bad(`Invalid ${name}`);
    return x;
  },
  bool(x) { return x === true || x === 1 || x === '1' || x === 'true' ? 1 : 0; },
  arr(x, name, { max = 500, min = 0 } = {}) {
    if (!Array.isArray(x) || x.length < min || x.length > max) bad(`Invalid ${name}`);
    return x;
  },
  noDuplicates(list, key, name) {
    const seen = new Set();
    for (const it of list) {
      const k = String(it[key]);
      if (seen.has(k)) bad(`${name} appears twice`);
      seen.add(k);
    }
  },
};

// ─── Passwords & tokens ─────────────────────────────────────────────────────
// PBKDF2-SHA256. Iterations kept moderate so login fits the Workers free CPU budget;
// brute force is stopped by the per-user lockout below.
export const PASSWORD_ITERATIONS = 10000;
const enc = new TextEncoder();

function b64url(bytes) {
  let s = '';
  for (const b of new Uint8Array(bytes)) s += String.fromCharCode(b);
  return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
function fromB64url(str) {
  const s = atob(str.replace(/-/g, '+').replace(/_/g, '/'));
  return Uint8Array.from(s, (c) => c.charCodeAt(0));
}

export async function hashPassword(password, saltB64 = null, iterations = PASSWORD_ITERATIONS) {
  const salt = saltB64 ? fromB64url(saltB64) : crypto.getRandomValues(new Uint8Array(16));
  const key = await crypto.subtle.importKey('raw', enc.encode(password), 'PBKDF2', false, ['deriveBits']);
  const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt, iterations }, key, 256);
  return { hash: b64url(bits), salt: b64url(salt), iterations };
}

export function safeEqual(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

export function randomToken() {
  return b64url(crypto.getRandomValues(new Uint8Array(32)));
}

export async function sha256(text) {
  return b64url(await crypto.subtle.digest('SHA-256', enc.encode(text)));
}

export function checkPasswordStrength(pw) {
  if (typeof pw !== 'string' || pw.length < 8) bad('Password must be at least 8 characters');
  if (pw.length > 128) bad('Password is too long');
  if (/^(.)\1+$/.test(pw) || /^(12345678|password|akshay123|00000000)$/i.test(pw)) bad('Password is too easy to guess');
  return pw;
}

// ─── Sessions ───────────────────────────────────────────────────────────────
export const SESSION_HOURS = 24;

export async function authenticate(request, env) {
  const h = request.headers.get('authorization') || '';
  const m = h.match(/^Bearer ([A-Za-z0-9_-]{20,100})$/);
  if (!m) throw new HttpError(401, 'Please log in.');
  const tokenHash = await sha256(m[1]);
  const user = await env.DB.prepare(
    `SELECT u.id, u.username, u.display_name, u.role, u.shop_id, s.expires_at, s.token_hash
       FROM sessions s JOIN users u ON u.id = s.user_id
      WHERE s.token_hash = ? AND s.expires_at > ? AND u.active = 1`
  ).bind(tokenHash, Date.now()).first();
  if (!user) throw new HttpError(401, 'Your login has expired. Please log in again.');
  return user;
}

// ─── Roles ──────────────────────────────────────────────────────────────────
export function requireRole(user, ...roles) {
  if (!roles.includes(user.role)) throw new HttpError(403, 'You do not have permission for this.');
}

export function canSeeShop(user, shopId) {
  if (['owner', 'production', 'ordering'].includes(user.role)) return true;
  if (user.role === 'shop') return Number(shopId) === Number(user.shop_id);
  return false;
}

export function assertShop(user, shopId) {
  if (!canSeeShop(user, shopId)) throw new HttpError(403, 'You do not have access to this shop.');
}

/** For list endpoints: shop staff are always pinned to their own shop. */
export function scopedShop(user, requested) {
  if (user.role === 'shop') return user.shop_id;
  if (requested === undefined || requested === null || requested === '') return null;
  const id = v.int(requested, 'shop');
  assertShop(user, id);
  return id;
}

// ─── Audit ──────────────────────────────────────────────────────────────────
export function auditStmt(env, user, table, rowId, action, detail) {
  return env.DB.prepare(
    'INSERT INTO audit_log (user_id, username, table_name, row_id, action, detail) VALUES (?, ?, ?, ?, ?, ?)'
  ).bind(user ? user.id : null, user ? user.username : 'system', table, rowId === undefined || rowId === null ? null : String(rowId),
    action, detail === undefined ? null : JSON.stringify(detail).slice(0, 20000));
}

export function uuid() {
  return crypto.randomUUID();
}

/** Turns SQLite constraint errors into messages staff can act on. */
export function friendlyDbError(err) {
  const msg = String((err && err.message) || err);
  const raised = msg.match(/(?:SQLITE_CONSTRAINT[^:]*: )?((?:Enter|Stock|A recorded|A received|No recipe|The audit)[^:]*?\.)(?::|$| at )/);
  if (raised) return new HttpError(409, raised[1]);
  if (/UNIQUE constraint failed: (\w+)\.(\w+)/.test(msg)) return new HttpError(409, 'That name already exists.');
  if (/FOREIGN KEY constraint failed/.test(msg)) return new HttpError(400, 'Something referred to does not exist (check the product, ingredient, supplier or shop).');
  if (/CHECK constraint failed/.test(msg)) return new HttpError(400, 'A value is out of range: ' + (msg.match(/CHECK constraint failed: (.*?)(?::|$)/) || [])[1]);
  return null;
}
