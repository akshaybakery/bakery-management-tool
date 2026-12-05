// Akshay Bakery ERP — Cloudflare Worker API.
// The only thing allowed to read or write the D1 database. Every request is checked for
// login, role and shop; every change is written to audit_log in the same transaction.
import {
  HttpError, json, v, istToday, addDays, hashPassword, safeEqual, randomToken, sha256, checkPasswordStrength,
  authenticate, requireRole, assertShop, scopedShop, canSeeShop, auditStmt, uuid, friendlyDbError,
  SESSION_HOURS, PASSWORD_ITERATIONS,
} from './lib.js';
import { forecastDemand, productionPlan, rawMaterialPlan } from './forecast.js';

const ROLES = ['owner', 'shop', 'production', 'ordering', 'hr'];
const ALL_STAFF = ['owner', 'shop', 'production', 'ordering'];
const MANAGERS = ['owner', 'production', 'ordering'];

// ─── Router ─────────────────────────────────────────────────────────────────
const routes = [];
const route = (method, pattern, handler, { auth = true } = {}) => {
  const keys = [];
  const re = new RegExp('^' + pattern.replace(/:(\w+)/g, (_, k) => { keys.push(k); return '([^/]+)'; }) + '$');
  routes.push({ method, re, keys, handler, auth });
};

export default {
  async fetch(request, env) {
    const cors = corsHeaders(request, env);
    if (request.method === 'OPTIONS') return new Response(null, { status: 204, headers: cors });
    const url = new URL(request.url);
    try {
      for (const r of routes) {
        if (r.method !== request.method) continue;
        const m = url.pathname.match(r.re);
        if (!m) continue;
        const params = Object.fromEntries(r.keys.map((k, i) => [k, decodeURIComponent(m[i + 1])]));
        const ctx = { request, env, url, params, q: Object.fromEntries(url.searchParams) };
        if (r.auth) ctx.user = await authenticate(request, env);
        if (['POST', 'PUT', 'PATCH', 'DELETE'].includes(request.method)) ctx.body = await readBody(request);
        const result = await r.handler(ctx);
        return result instanceof Response ? addHeaders(result, cors) : json(result, 200, cors);
      }
      return json({ error: 'Not found' }, 404, cors);
    } catch (err) {
      const e = err instanceof HttpError ? err : friendlyDbError(err);
      if (e) return json({ error: e.message }, e.status, cors);
      console.error(err && err.stack ? err.stack : err);
      return json({ error: 'Something went wrong on the server. Please try again.' }, 500, cors);
    }
  },
};

function corsHeaders(request, env) {
  const origin = request.headers.get('origin') || '';
  const allowed = String(env.ALLOWED_ORIGINS || '').split(',').map((s) => s.trim()).filter(Boolean);
  const ok = allowed.includes(origin);
  return ok ? {
    'access-control-allow-origin': origin,
    'access-control-allow-methods': 'GET, POST, PUT, DELETE, OPTIONS',
    'access-control-allow-headers': 'authorization, content-type, x-setup-key',
    'access-control-max-age': '86400',
    vary: 'origin',
  } : { vary: 'origin' };
}
function addHeaders(res, headers) {
  const r = new Response(res.body, res);
  for (const [k, val] of Object.entries(headers)) r.headers.set(k, val);
  return r;
}
async function readBody(request) {
  const text = await request.text();
  if (!text) return {};
  if (text.length > 1_000_000) throw new HttpError(413, 'Request too large');
  try {
    const b = JSON.parse(text);
    if (!b || typeof b !== 'object' || Array.isArray(b)) throw new Error();
    return b;
  } catch {
    throw new HttpError(400, 'Invalid JSON');
  }
}
const all = async (stmt) => (await stmt.all()).results;

// ─── Health & setup ─────────────────────────────────────────────────────────
route('GET', '/api/health', async ({ env }) => {
  const r = await env.DB.prepare('SELECT count(*) AS n FROM users').first();
  return { ok: true, today: istToday(), users: r.n };
}, { auth: false });

// First owner account. Works only while there are no users, and only with the SETUP_KEY secret.
route('POST', '/api/setup', async ({ env, body, request }) => {
  if (!env.SETUP_KEY || !safeEqual(request.headers.get('x-setup-key') || '', env.SETUP_KEY)) throw new HttpError(403, 'Setup key required.');
  const n = await env.DB.prepare('SELECT count(*) AS n FROM users').first();
  if (n.n > 0) throw new HttpError(409, 'Setup is already done.');
  const username = v.str(body.username, 'username', { max: 40 }).toLowerCase();
  const pw = await hashPassword(checkPasswordStrength(body.password));
  await env.DB.batch([
    env.DB.prepare(`INSERT INTO users (username, display_name, role, pass_hash, pass_salt, pass_iter) VALUES (?, ?, 'owner', ?, ?, ?)`)
      .bind(username, v.str(body.display_name || 'Owner', 'name', { max: 60 }), pw.hash, pw.salt, pw.iterations),
    auditStmt(env, null, 'users', username, 'setup', { role: 'owner' }),
  ]);
  return { ok: true };
}, { auth: false });

// ─── Login ──────────────────────────────────────────────────────────────────
const DUMMY = { salt: 'AAAAAAAAAAAAAAAAAAAAAA', iter: PASSWORD_ITERATIONS };

route('POST', '/api/login', async ({ env, body }) => {
  const username = typeof body.username === 'string' ? body.username.trim().toLowerCase().slice(0, 60) : '';
  const password = typeof body.password === 'string' ? body.password.slice(0, 128) : '';
  const user = username
    ? await env.DB.prepare('SELECT * FROM users WHERE username = ?').bind(username).first()
    : null;
  const now = Date.now();
  if (user && user.locked_until > now) {
    throw new HttpError(429, `Too many wrong passwords. Try again in ${Math.ceil((user.locked_until - now) / 60000)} min.`);
  }
  const check = await hashPassword(password, user ? user.pass_salt : DUMMY.salt, user ? user.pass_iter : DUMMY.iter);
  const ok = user && user.active && safeEqual(check.hash, user.pass_hash);
  if (!ok) {
    if (user) {
      const fails = user.failed_logins + 1;
      if (fails >= 5) {
        const minutes = Math.min(15, 2 ** user.lock_streak);
        await env.DB.batch([
          env.DB.prepare('UPDATE users SET failed_logins = 0, lock_streak = lock_streak + 1, locked_until = ? WHERE id = ?')
            .bind(now + minutes * 60000, user.id),
          auditStmt(env, null, 'users', user.id, 'locked', { minutes }),
        ]);
      } else {
        await env.DB.prepare('UPDATE users SET failed_logins = ? WHERE id = ?').bind(fails, user.id).run();
      }
    }
    throw new HttpError(401, 'Wrong username or password.');
  }
  const token = randomToken();
  const expires = now + SESSION_HOURS * 3600e3;
  await env.DB.batch([
    env.DB.prepare('DELETE FROM sessions WHERE user_id = ? AND expires_at < ?').bind(user.id, now),
    env.DB.prepare('INSERT INTO sessions (token_hash, user_id, expires_at, created_at) VALUES (?, ?, ?, ?)')
      .bind(await sha256(token), user.id, expires, now),
    env.DB.prepare('UPDATE users SET failed_logins = 0, lock_streak = 0, locked_until = 0 WHERE id = ?').bind(user.id),
  ]);
  return {
    token, expires_at: expires,
    user: { id: user.id, username: user.username, display_name: user.display_name, role: user.role, shop_id: user.shop_id },
  };
}, { auth: false });

route('POST', '/api/logout', async ({ env, user }) => {
  await env.DB.prepare('DELETE FROM sessions WHERE token_hash = ?').bind(user.token_hash).run();
  return { ok: true };
});

route('GET', '/api/me', async ({ user }) => ({
  id: user.id, username: user.username, display_name: user.display_name, role: user.role, shop_id: user.shop_id, expires_at: user.expires_at,
}));

route('POST', '/api/me/password', async ({ env, user, body }) => {
  const u = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(user.id).first();
  const cur = await hashPassword(String(body.current_password || ''), u.pass_salt, u.pass_iter);
  if (!safeEqual(cur.hash, u.pass_hash)) throw new HttpError(400, 'Current password is wrong.');
  const pw = await hashPassword(checkPasswordStrength(body.new_password));
  await env.DB.batch([
    env.DB.prepare('UPDATE users SET pass_hash = ?, pass_salt = ?, pass_iter = ? WHERE id = ?').bind(pw.hash, pw.salt, pw.iterations, user.id),
    env.DB.prepare('DELETE FROM sessions WHERE user_id = ? AND token_hash <> ?').bind(user.id, user.token_hash),
    auditStmt(env, user, 'users', user.id, 'change_password'),
  ]);
  return { ok: true };
});

// ─── Users (owner) ──────────────────────────────────────────────────────────
route('GET', '/api/users', async ({ env, user }) => {
  requireRole(user, 'owner');
  return all(env.DB.prepare('SELECT id, username, display_name, role, shop_id, active, locked_until FROM users ORDER BY role, username'));
});

route('POST', '/api/users', async ({ env, user, body }) => {
  requireRole(user, 'owner');
  const role = v.oneOf(body.role, ROLES, 'role');
  const shopId = role === 'shop' ? v.int(body.shop_id, 'shop') : null;
  const username = v.str(body.username, 'username', { max: 40 }).toLowerCase();
  if (!/^[a-z0-9._-]{2,40}$/.test(username)) throw new HttpError(400, 'Username: 2–40 letters, numbers, dots or dashes.');
  const pw = await hashPassword(checkPasswordStrength(body.password));
  const r = await env.DB.batch([
    env.DB.prepare(`INSERT INTO users (username, display_name, role, shop_id, pass_hash, pass_salt, pass_iter) VALUES (?, ?, ?, ?, ?, ?, ?) RETURNING id`)
      .bind(username, v.str(body.display_name, 'name', { max: 60 }), role, shopId, pw.hash, pw.salt, pw.iterations),
    auditStmt(env, user, 'users', username, 'create', { role, shop_id: shopId }),
  ]);
  return { id: r[0].results[0].id };
});

route('PUT', '/api/users/:id', async ({ env, user, body, params }) => {
  requireRole(user, 'owner');
  const id = v.int(params.id, 'user');
  const u = await env.DB.prepare('SELECT * FROM users WHERE id = ?').bind(id).first();
  if (!u) throw new HttpError(404, 'User not found');
  const role = body.role !== undefined ? v.oneOf(body.role, ROLES, 'role') : u.role;
  const shopId = role === 'shop' ? v.int(body.shop_id ?? u.shop_id, 'shop') : null;
  const active = body.active !== undefined ? v.bool(body.active) : u.active;
  if (u.id === user.id && (role !== 'owner' || !active)) throw new HttpError(400, 'You cannot remove your own owner access.');
  const stmts = [
    env.DB.prepare('UPDATE users SET display_name = ?, role = ?, shop_id = ?, active = ?, locked_until = 0, failed_logins = 0 WHERE id = ?')
      .bind(body.display_name !== undefined ? v.str(body.display_name, 'name', { max: 60 }) : u.display_name, role, shopId, active, id),
  ];
  if (body.password !== undefined) {
    const pw = await hashPassword(checkPasswordStrength(body.password));
    stmts.push(env.DB.prepare('UPDATE users SET pass_hash = ?, pass_salt = ?, pass_iter = ? WHERE id = ?').bind(pw.hash, pw.salt, pw.iterations, id));
  }
  if (body.password !== undefined || !active || role !== u.role || shopId !== u.shop_id) {
    stmts.push(env.DB.prepare('DELETE FROM sessions WHERE user_id = ?').bind(id)); // force a fresh login
  }
  stmts.push(auditStmt(env, user, 'users', id, 'update', { role, shop_id: shopId, active, password_reset: body.password !== undefined }));
  await env.DB.batch(stmts);
  return { ok: true };
});

// ─── Masters ────────────────────────────────────────────────────────────────
route('GET', '/api/masters', async ({ env, user }) => {
  const db = env.DB;
  const today = istToday();
  const base = await db.batch([
    db.prepare('SELECT id, name, kind, lat, lng, radius_m, opens_at, closes_at, active FROM shops ORDER BY id'),
    db.prepare('SELECT * FROM product_categories ORDER BY sort_order, name'),
    db.prepare(`SELECT id, name, category_id, unit, price_paise, gst_rate, shelf_life_days, order_multiple, sold_at_shops, active
                  FROM products ${user.role === 'owner' ? '' : 'WHERE active = 1'} ORDER BY name`),
    db.prepare('SELECT * FROM calendar_days WHERE day BETWEEN ? AND ? ORDER BY day').bind(addDays(today, -400), addDays(today, 120)),
  ]);
  const out = { today, shops: base[0].results, categories: base[1].results, products: base[2].results, calendar: base[3].results };
  if (MANAGERS.includes(user.role)) {
    const more = await db.batch([
      db.prepare('SELECT * FROM ingredients ORDER BY name'),
      db.prepare('SELECT * FROM suppliers ORDER BY name'),
      db.prepare('SELECT * FROM recipes'),
      db.prepare('SELECT * FROM recipe_lines'),
      db.prepare('SELECT * FROM settings ORDER BY key'),
      db.prepare('SELECT * FROM product_aliases ORDER BY alias'),
    ]);
    const lines = more[3].results;
    Object.assign(out, {
      ingredients: more[0].results,
      suppliers: more[1].results,
      recipes: more[2].results.map((r) => ({ ...r, lines: lines.filter((l) => l.recipe_id === r.id) })),
      settings: more[4].results,
      aliases: more[5].results,
    });
  }
  return out;
});

route('POST', '/api/categories', async ({ env, user, body }) => {
  requireRole(user, 'owner');
  const name = v.str(body.name, 'category name', { max: 40 });
  const r = await env.DB.batch([
    env.DB.prepare('INSERT INTO product_categories (name, sort_order) VALUES (?, ?) RETURNING id').bind(name, v.optInt(body.sort_order, 'order') ?? 0),
    auditStmt(env, user, 'product_categories', name, 'create'),
  ]);
  return { id: r[0].results[0].id };
});

route('POST', '/api/products', async ({ env, user, body }) => {
  requireRole(user, 'owner');
  const p = {
    name: v.str(body.name, 'product name', { max: 80 }),
    category_id: v.int(body.category_id, 'category'),
    unit: v.oneOf(body.unit || 'pcs', ['pcs', 'kg', 'litre', 'packet', 'dozen', 'tray', 'box'], 'unit'),
    price_paise: v.paise(body.price_paise ?? 0, 'price'),
    gst_rate: v.num(body.gst_rate ?? 0, 'GST rate', { min: 0, max: 40 }),
    shelf_life_days: v.int(body.shelf_life_days ?? 1, 'shelf life', { min: 1, max: 365 }),
    order_multiple: v.num(body.order_multiple ?? 1, 'order multiple', { min: 0.001, max: 1000 }),
    sold_at_shops: body.sold_at_shops === undefined ? 1 : v.bool(body.sold_at_shops),
    active: body.active === undefined ? 1 : v.bool(body.active),
  };
  const id = v.optInt(body.id, 'product');
  const db = env.DB;
  if (id) {
    const old = await db.prepare('SELECT * FROM products WHERE id = ?').bind(id).first();
    if (!old) throw new HttpError(404, 'Product not found');
    await db.batch([
      db.prepare(`UPDATE products SET name = ?, category_id = ?, unit = ?, price_paise = ?, gst_rate = ?, shelf_life_days = ?, order_multiple = ?,
                  sold_at_shops = ?, active = ?, updated_at = datetime('now') WHERE id = ?`)
        .bind(p.name, p.category_id, p.unit, p.price_paise, p.gst_rate, p.shelf_life_days, p.order_multiple, p.sold_at_shops, p.active, id),
      auditStmt(env, user, 'products', id, 'update', { old, new: p }),
    ]);
    return { id };
  }
  const r = await db.batch([
    db.prepare(`INSERT INTO products (name, category_id, unit, price_paise, gst_rate, shelf_life_days, order_multiple, sold_at_shops, active)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?) RETURNING id`)
      .bind(p.name, p.category_id, p.unit, p.price_paise, p.gst_rate, p.shelf_life_days, p.order_multiple, p.sold_at_shops, p.active),
    auditStmt(env, user, 'products', p.name, 'create', p),
  ]);
  return { id: r[0].results[0].id };
});

route('POST', '/api/product-aliases', async ({ env, user, body }) => {
  requireRole(user, 'owner');
  const alias = v.str(body.alias, 'alias', { max: 80 }).toLowerCase();
  const pid = v.int(body.product_id, 'product');
  await env.DB.batch([
    env.DB.prepare('INSERT INTO product_aliases (alias, product_id) VALUES (?, ?) ON CONFLICT (alias) DO UPDATE SET product_id = excluded.product_id').bind(alias, pid),
    auditStmt(env, user, 'product_aliases', alias, 'set', { product_id: pid }),
  ]);
  return { ok: true };
});

route('POST', '/api/ingredients', async ({ env, user, body }) => {
  requireRole(user, 'owner', 'ordering');
  const i = {
    name: v.str(body.name, 'ingredient name', { max: 80 }),
    unit: v.oneOf(body.unit, ['kg', 'g', 'litre', 'ml', 'pcs', 'packet', 'tray', 'box', 'dozen'], 'unit'),
    reorder_level: v.num(body.reorder_level ?? 0, 'reorder level', { min: 0 }),
    reorder_qty: v.num(body.reorder_qty ?? 0, 'reorder quantity', { min: 0 }),
    lead_time_days: v.int(body.lead_time_days ?? 1, 'lead time', { min: 0, max: 60 }),
    active: body.active === undefined ? 1 : v.bool(body.active),
  };
  const id = v.optInt(body.id, 'ingredient');
  const db = env.DB;
  if (id) {
    await db.batch([
      db.prepare(`UPDATE ingredients SET name = ?, unit = ?, reorder_level = ?, reorder_qty = ?, lead_time_days = ?, active = ?, updated_at = datetime('now') WHERE id = ?`)
        .bind(i.name, i.unit, i.reorder_level, i.reorder_qty, i.lead_time_days, i.active, id),
      auditStmt(env, user, 'ingredients', id, 'update', i),
    ]);
    return { id };
  }
  const r = await db.batch([
    db.prepare('INSERT INTO ingredients (name, unit, reorder_level, reorder_qty, lead_time_days, active) VALUES (?, ?, ?, ?, ?, ?) RETURNING id')
      .bind(i.name, i.unit, i.reorder_level, i.reorder_qty, i.lead_time_days, i.active),
    auditStmt(env, user, 'ingredients', i.name, 'create', i),
  ]);
  return { id: r[0].results[0].id };
});

route('POST', '/api/suppliers', async ({ env, user, body }) => {
  requireRole(user, 'owner', 'ordering');
  const s = {
    name: v.str(body.name, 'supplier name', { max: 80 }),
    phone: v.optStr(body.phone, 'phone', { max: 20 }),
    gstin: v.optStr(body.gstin, 'GSTIN', { max: 15 }),
    address: v.optStr(body.address, 'address', { max: 300 }),
    active: body.active === undefined ? 1 : v.bool(body.active),
  };
  const id = v.optInt(body.id, 'supplier');
  const db = env.DB;
  if (id) {
    await db.batch([
      db.prepare('UPDATE suppliers SET name = ?, phone = ?, gstin = ?, address = ?, active = ? WHERE id = ?').bind(s.name, s.phone, s.gstin, s.address, s.active, id),
      auditStmt(env, user, 'suppliers', id, 'update', s),
    ]);
    return { id };
  }
  const r = await db.batch([
    db.prepare('INSERT INTO suppliers (name, phone, gstin, address, active) VALUES (?, ?, ?, ?, ?) RETURNING id').bind(s.name, s.phone, s.gstin, s.address, s.active),
    auditStmt(env, user, 'suppliers', s.name, 'create', s),
  ]);
  return { id: r[0].results[0].id };
});

route('POST', '/api/recipes', async ({ env, user, body }) => {
  requireRole(user, 'owner', 'production');
  const productId = v.int(body.product_id, 'product');
  const yieldQty = v.num(body.yield_qty, 'yield', { min: 0.001 });
  const scrap = v.num(body.scrap_pct ?? 3, 'scrap %', { min: 0, max: 50 });
  const lines = v.arr(body.lines, 'recipe lines', { min: 1, max: 60 }).map((l) => ({
    ingredient_id: v.int(l.ingredient_id, 'ingredient'),
    qty: v.num(l.qty, 'ingredient quantity', { min: 0.0001 }),
  }));
  v.noDuplicates(lines, 'ingredient_id', 'An ingredient');
  const db = env.DB;
  const existing = await db.prepare('SELECT id FROM recipes WHERE product_id = ?').bind(productId).first();
  const stmts = [];
  if (existing) {
    stmts.push(db.prepare(`UPDATE recipes SET yield_qty = ?, scrap_pct = ?, method = ?, updated_at = datetime('now') WHERE id = ?`)
      .bind(yieldQty, scrap, v.optStr(body.method, 'method', { max: 5000 }), existing.id));
    stmts.push(db.prepare('DELETE FROM recipe_lines WHERE recipe_id = ?').bind(existing.id));
  } else {
    stmts.push(db.prepare('INSERT INTO recipes (product_id, yield_qty, scrap_pct, method) VALUES (?, ?, ?, ?)')
      .bind(productId, yieldQty, scrap, v.optStr(body.method, 'method', { max: 5000 })));
  }
  for (const l of lines) {
    stmts.push(db.prepare('INSERT INTO recipe_lines (recipe_id, ingredient_id, qty) SELECT id, ?, ? FROM recipes WHERE product_id = ?')
      .bind(l.ingredient_id, l.qty, productId));
  }
  stmts.push(auditStmt(env, user, 'recipes', productId, existing ? 'update' : 'create', { yield_qty: yieldQty, scrap_pct: scrap, lines }));
  await db.batch(stmts);
  return { ok: true };
});

route('POST', '/api/calendar', async ({ env, user, body }) => {
  requireRole(user, 'owner');
  const day = v.day(body.day);
  const row = {
    is_holiday: v.bool(body.is_holiday),
    festival: v.optStr(body.festival, 'festival', { max: 60 }),
    weather: v.optStr(body.weather, 'weather', { max: 40 }),
    note: v.optStr(body.note, 'note', { max: 300 }),
  };
  await env.DB.batch([
    env.DB.prepare(`INSERT INTO calendar_days (day, is_holiday, festival, weather, note) VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT (day) DO UPDATE SET is_holiday = excluded.is_holiday, festival = excluded.festival,
                    weather = excluded.weather, note = excluded.note`).bind(day, row.is_holiday, row.festival, row.weather, row.note),
    auditStmt(env, user, 'calendar_days', day, 'set', row),
  ]);
  return { ok: true };
});

route('POST', '/api/settings', async ({ env, user, body }) => {
  requireRole(user, 'owner');
  const limits = { forecast_weeks: [2, 26], stockout_uplift: [1, 2], waste_target: [0, 0.5], safety_stock_days: [0, 14] };
  const key = v.oneOf(body.key, Object.keys(limits), 'setting');
  const value = v.num(body.value, key, { min: limits[key][0], max: limits[key][1] });
  await env.DB.batch([
    env.DB.prepare('UPDATE settings SET value = ? WHERE key = ?').bind(value, key),
    auditStmt(env, user, 'settings', key, 'update', { value }),
  ]);
  return { ok: true };
});

route('POST', '/api/shops/:id', async ({ env, user, body, params }) => {
  requireRole(user, 'owner');
  const id = v.int(params.id, 'shop');
  const s = {
    lat: v.optNum(body.lat, 'latitude', { min: -90, max: 90 }),
    lng: v.optNum(body.lng, 'longitude', { min: -180, max: 180 }),
    radius_m: v.int(body.radius_m ?? 200, 'radius', { min: 20, max: 5000 }),
    opens_at: v.time(body.opens_at, 'opening time') || '07:00',
    closes_at: v.time(body.closes_at, 'closing time') || '22:00',
  };
  await env.DB.batch([
    env.DB.prepare('UPDATE shops SET lat = ?, lng = ?, radius_m = ?, opens_at = ?, closes_at = ? WHERE id = ?').bind(s.lat, s.lng, s.radius_m, s.opens_at, s.closes_at, id),
    auditStmt(env, user, 'shops', id, 'update', s),
  ]);
  return { ok: true };
});

// ─── Daily production orders ────────────────────────────────────────────────
async function loadOrders(db, where, binds) {
  const orders = await all(db.prepare(`SELECT o.*, s.name AS shop FROM production_orders o JOIN shops s ON s.id = o.shop_id ${where} ORDER BY o.shop_id`).bind(...binds));
  if (!orders.length) return [];
  const lines = await all(db.prepare(`SELECT l.*, p.name AS product, p.unit FROM production_order_lines l JOIN products p ON p.id = l.product_id
                                       WHERE l.order_id IN (${orders.map(() => '?').join(',')}) ORDER BY p.name`).bind(...orders.map((o) => o.id)));
  return orders.map((o) => ({ ...o, lines: lines.filter((l) => l.order_id === o.id) }));
}

route('GET', '/api/production-orders', async ({ env, user, q }) => {
  requireRole(user, ...ALL_STAFF);
  const day = v.day(q.date);
  const shop = scopedShop(user, q.shop_id);
  return shop ? loadOrders(env.DB, 'WHERE o.for_date = ? AND o.shop_id = ?', [day, shop]) : loadOrders(env.DB, 'WHERE o.for_date = ?', [day]);
});

// Shops create/edit tomorrow's order (until production locks it).
route('PUT', '/api/production-orders', async ({ env, user, body }) => {
  requireRole(user, 'owner', 'shop', 'ordering');
  const shopId = v.int(body.shop_id, 'shop');
  assertShop(user, shopId);
  const day = v.day(body.for_date, 'order date');
  if (day < istToday() && user.role !== 'owner') throw new HttpError(400, 'Orders can only be placed for today or later.');
  const lines = v.arr(body.lines, 'order lines', { max: 300 }).map((l) => ({
    product_id: v.int(l.product_id, 'product'),
    requested_qty: v.num(l.requested_qty, 'quantity', { min: 0, max: 100000 }),
    forecast_qty: v.optNum(l.forecast_qty, 'forecast', { min: 0 }),
  }));
  v.noDuplicates(lines, 'product_id', 'A product');
  const submit = v.bool(body.submit);
  const db = env.DB;
  const existing = await db.prepare('SELECT * FROM production_orders WHERE shop_id = ? AND for_date = ?').bind(shopId, day).first();
  if (existing && existing.status === 'locked' && !['owner', 'production'].includes(user.role)) {
    throw new HttpError(409, 'Production has locked this order. Call the production unit for changes.');
  }
  const id = existing ? existing.id : uuid();
  const status = submit ? 'submitted' : existing ? existing.status : 'draft';
  const stmts = [
    existing
      ? db.prepare(`UPDATE production_orders SET status = ?, note = ?, submitted_at = CASE WHEN ? = 'submitted' AND submitted_at IS NULL THEN datetime('now') ELSE submitted_at END,
                    updated_at = datetime('now') WHERE id = ?`).bind(status, v.optStr(body.note, 'note', { max: 500 }), status, id)
      : db.prepare(`INSERT INTO production_orders (id, shop_id, for_date, status, note, created_by, submitted_at) VALUES (?, ?, ?, ?, ?, ?, CASE WHEN ? = 'submitted' THEN datetime('now') END)`)
        .bind(id, shopId, day, status, v.optStr(body.note, 'note', { max: 500 }), user.id, status),
    db.prepare('DELETE FROM production_order_lines WHERE order_id = ?').bind(id),
  ];
  for (const l of lines) {
    if (l.requested_qty <= 0) continue;
    stmts.push(db.prepare('INSERT INTO production_order_lines (order_id, product_id, requested_qty, forecast_qty) VALUES (?, ?, ?, ?)')
      .bind(id, l.product_id, l.requested_qty, l.forecast_qty));
  }
  stmts.push(auditStmt(env, user, 'production_orders', id, existing ? 'update' : 'create', { shop_id: shopId, for_date: day, status, lines }));
  await db.batch(stmts);
  return (await loadOrders(db, 'WHERE o.id = ?', [id]))[0];
});

// Production approves quantities and locks the order.
route('POST', '/api/production-orders/:id/approve', async ({ env, user, body, params }) => {
  requireRole(user, 'owner', 'production');
  const db = env.DB;
  const order = await db.prepare('SELECT * FROM production_orders WHERE id = ?').bind(params.id).first();
  if (!order) throw new HttpError(404, 'Order not found');
  const lines = v.arr(body.lines || [], 'lines', { max: 300 }).map((l) => ({
    product_id: v.int(l.product_id, 'product'),
    approved_qty: v.num(l.approved_qty, 'approved quantity', { min: 0, max: 100000 }),
  }));
  const stmts = lines.map((l) => db.prepare('UPDATE production_order_lines SET approved_qty = ? WHERE order_id = ? AND product_id = ?')
    .bind(l.approved_qty, order.id, l.product_id));
  if (v.bool(body.lock)) stmts.push(db.prepare(`UPDATE production_orders SET status = 'locked', updated_at = datetime('now') WHERE id = ?`).bind(order.id));
  stmts.push(auditStmt(env, user, 'production_orders', order.id, v.bool(body.lock) ? 'approve_lock' : 'approve', { lines }));
  await db.batch(stmts);
  return (await loadOrders(db, 'WHERE o.id = ?', [order.id]))[0];
});

route('GET', '/api/production-plan', async ({ env, user, q }) => {
  requireRole(user, ...MANAGERS);
  const day = v.day(q.date);
  const plan = await productionPlan(env.DB, day);
  const names = new Map((await all(env.DB.prepare('SELECT id, name, unit FROM products'))).map((p) => [p.id, p]));
  return plan.map((p) => ({ ...p, product: names.get(p.product_id)?.name, unit: names.get(p.product_id)?.unit }))
    .sort((a, b) => String(a.product).localeCompare(String(b.product)));
});

// ─── Dispatch ───────────────────────────────────────────────────────────────
route('POST', '/api/dispatches', async ({ env, user, body }) => {
  requireRole(user, 'owner', 'production');
  const shopId = v.int(body.shop_id, 'shop');
  const day = v.day(body.day || istToday());
  const lines = v.arr(body.lines, 'dispatch lines', { min: 1, max: 300 }).map((l) => ({
    product_id: v.int(l.product_id, 'product'), qty: v.num(l.qty, 'quantity', { min: 0.001, max: 100000 }),
  }));
  v.noDuplicates(lines, 'product_id', 'A product');
  const id = uuid();
  const db = env.DB;
  await db.batch([
    db.prepare('INSERT INTO dispatches (id, shop_id, day, note, created_by) VALUES (?, ?, ?, ?, ?)').bind(id, shopId, day, v.optStr(body.note, 'note', { max: 300 }), user.id),
    ...lines.map((l) => db.prepare('INSERT INTO dispatch_lines (dispatch_id, product_id, qty) VALUES (?, ?, ?)').bind(id, l.product_id, l.qty)),
    // keep an open (draft) closing count in step with what was sent
    db.prepare(`UPDATE closing_lines SET received = (
                  SELECT coalesce(sum(dl.qty), 0) FROM dispatch_lines dl JOIN dispatches d ON d.id = dl.dispatch_id
                   WHERE d.shop_id = ? AND d.day = ? AND dl.product_id = closing_lines.product_id)
                WHERE count_id = (SELECT id FROM closing_counts WHERE shop_id = ? AND day = ? AND status = 'draft')`).bind(shopId, day, shopId, day),
    auditStmt(env, user, 'dispatches', id, 'create', { shop_id: shopId, day, lines }),
  ]);
  return { id };
});

route('GET', '/api/dispatches', async ({ env, user, q }) => {
  requireRole(user, ...ALL_STAFF);
  const day = v.day(q.day || istToday());
  const shop = scopedShop(user, q.shop_id);
  const where = shop ? 'WHERE d.day = ? AND d.shop_id = ?' : 'WHERE d.day = ?';
  const binds = shop ? [day, shop] : [day];
  return all(env.DB.prepare(`SELECT d.id, d.shop_id, d.day, d.note, d.created_at, l.product_id, p.name AS product, l.qty
                               FROM dispatches d JOIN dispatch_lines l ON l.dispatch_id = d.id JOIN products p ON p.id = l.product_id
                              ${where} ORDER BY d.created_at, p.name`).bind(...binds));
});

// ─── Closing count ──────────────────────────────────────────────────────────
async function loadCount(db, id) {
  const count = await db.prepare('SELECT c.*, s.name AS shop FROM closing_counts c JOIN shops s ON s.id = c.shop_id WHERE c.id = ?').bind(id).first();
  if (!count) return null;
  count.lines = await all(db.prepare(`SELECT l.*, p.name AS product, p.unit, p.price_paise,
                                        max(l.carried_in + l.received - coalesce(l.leftover, 0) - l.wasted, 0) AS sold,
                                        (l.leftover IS NOT NULL AND l.carried_in + l.received - l.leftover - l.wasted < 0) AS mismatch
                                        FROM closing_lines l JOIN products p ON p.id = l.product_id
                                       WHERE l.count_id = ? ORDER BY p.name`).bind(id));
  return count;
}

// Opens (or refreshes) a day's count, pre-filled with what was received and carried over.
route('POST', '/api/closing/open', async ({ env, user, body }) => {
  requireRole(user, 'owner', 'shop');
  const shopId = v.int(body.shop_id ?? user.shop_id, 'shop');
  assertShop(user, shopId);
  const day = v.day(body.day || istToday());
  if (day > istToday()) throw new HttpError(400, 'You cannot count a future day.');
  const db = env.DB;
  let count = await db.prepare('SELECT * FROM closing_counts WHERE shop_id = ? AND day = ?').bind(shopId, day).first();
  if (count && count.status === 'submitted') return loadCount(db, count.id);
  const id = count ? count.id : uuid();
  const prev = addDays(day, -1);
  const [received, carried] = await db.batch([
    db.prepare(`SELECT dl.product_id, sum(dl.qty) AS qty FROM dispatch_lines dl JOIN dispatches d ON d.id = dl.dispatch_id
                 WHERE d.shop_id = ? AND d.day = ? GROUP BY dl.product_id`).bind(shopId, day),
    db.prepare(`SELECT cl.product_id, cl.leftover AS qty FROM closing_lines cl JOIN closing_counts cc ON cc.id = cl.count_id
                  JOIN products p ON p.id = cl.product_id
                 WHERE cc.shop_id = ? AND cc.day = ? AND p.shelf_life_days > 1 AND cl.leftover > 0`).bind(shopId, prev),
  ]);
  const map = new Map();
  for (const r of received.results) map.set(r.product_id, { received: r.qty, carried: 0 });
  for (const c of carried.results) map.set(c.product_id, { ...(map.get(c.product_id) || { received: 0 }), carried: c.qty });
  const stmts = [];
  if (!count) stmts.push(db.prepare('INSERT INTO closing_counts (id, shop_id, day) VALUES (?, ?, ?)').bind(id, shopId, day));
  for (const [pid, x] of map) {
    stmts.push(db.prepare(`INSERT INTO closing_lines (count_id, product_id, carried_in, received) VALUES (?, ?, ?, ?)
                           ON CONFLICT (count_id, product_id) DO UPDATE SET carried_in = excluded.carried_in, received = excluded.received`)
      .bind(id, pid, x.carried, x.received));
  }
  if (!count) stmts.push(auditStmt(env, user, 'closing_counts', id, 'open', { shop_id: shopId, day }));
  if (stmts.length) await db.batch(stmts);
  return loadCount(db, id);
});

route('GET', '/api/closing', async ({ env, user, q }) => {
  requireRole(user, ...ALL_STAFF);
  const shopId = scopedShop(user, q.shop_id) ?? v.int(q.shop_id, 'shop');
  const day = v.day(q.day || istToday());
  const c = await env.DB.prepare('SELECT id FROM closing_counts WHERE shop_id = ? AND day = ?').bind(shopId, day).first();
  return c ? loadCount(env.DB, c.id) : null;
});

route('PUT', '/api/closing/:id', async ({ env, user, body, params }) => {
  requireRole(user, 'owner', 'shop');
  const db = env.DB;
  const count = await db.prepare('SELECT * FROM closing_counts WHERE id = ?').bind(params.id).first();
  if (!count) throw new HttpError(404, 'Count not found');
  assertShop(user, count.shop_id);
  if (count.status === 'submitted' && user.role !== 'owner') throw new HttpError(409, 'This count is already submitted. Ask the owner to correct it.');
  const reasons = ['burnt', 'stale', 'damaged', 'defect', 'expired', 'other'];
  const lines = v.arr(body.lines, 'count lines', { min: 1, max: 300 }).map((l) => ({
    product_id: v.int(l.product_id, 'product'),
    leftover: v.optNum(l.leftover, 'leftover', { min: 0, max: 100000 }),
    wasted: v.num(l.wasted ?? 0, 'wasted', { min: 0, max: 100000 }),
    waste_reason: l.waste_reason ? v.oneOf(l.waste_reason, reasons, 'waste reason') : null,
    sold_out_at: v.time(l.sold_out_at, 'sold-out time'),
    received: l.received === undefined ? undefined : v.num(l.received, 'received', { min: 0, max: 100000 }),
  }));
  v.noDuplicates(lines, 'product_id', 'A product');
  for (const l of lines) if (l.wasted > 0 && !l.waste_reason) throw new HttpError(400, 'Choose a reason for every wasted item.');
  const stmts = lines.map((l) => db.prepare(
    `INSERT INTO closing_lines (count_id, product_id, received, leftover, wasted, waste_reason, sold_out_at) VALUES (?, ?, ?, ?, ?, ?, ?)
     ON CONFLICT (count_id, product_id) DO UPDATE SET leftover = excluded.leftover, wasted = excluded.wasted,
       waste_reason = excluded.waste_reason, sold_out_at = excluded.sold_out_at
       ${user.role === 'owner' ? ', received = CASE WHEN ? IS NULL THEN closing_lines.received ELSE excluded.received END' : ''}`)
    .bind(...[count.id, l.product_id, l.received ?? 0, l.leftover, l.wasted, l.waste_reason, l.sold_out_at, ...(user.role === 'owner' ? [l.received ?? null] : [])]));
  stmts.push(db.prepare(`UPDATE closing_counts SET updated_at = datetime('now') WHERE id = ?`).bind(count.id));
  stmts.push(auditStmt(env, user, 'closing_counts', count.id, count.status === 'submitted' ? 'owner_correction' : 'update', { lines }));
  await db.batch(stmts);
  return loadCount(db, count.id);
});

route('POST', '/api/closing/:id/submit', async ({ env, user, params }) => {
  requireRole(user, 'owner', 'shop');
  const db = env.DB;
  const count = await db.prepare('SELECT * FROM closing_counts WHERE id = ?').bind(params.id).first();
  if (!count) throw new HttpError(404, 'Count not found');
  assertShop(user, count.shop_id);
  if (count.status === 'submitted') return loadCount(db, count.id);
  await db.batch([
    db.prepare(`UPDATE closing_counts SET status = 'submitted', submitted_by = ?, submitted_at = datetime('now'), updated_at = datetime('now') WHERE id = ?`).bind(user.id, count.id),
    auditStmt(env, user, 'closing_counts', count.id, 'submit'),
  ]);
  return loadCount(db, count.id);
});

// ─── Advance orders ─────────────────────────────────────────────────────────
route('GET', '/api/advance-orders', async ({ env, user, q }) => {
  requireRole(user, ...ALL_STAFF);
  const from = v.day(q.from || istToday());
  const to = v.day(q.to || addDays(from, 30));
  const shop = scopedShop(user, q.shop_id);
  const where = `WHERE o.delivery_date BETWEEN ? AND ?${shop ? ' AND o.shop_id = ?' : ''}`;
  const orders = await all(env.DB.prepare(`SELECT o.*, s.name AS shop FROM advance_orders o JOIN shops s ON s.id = o.shop_id ${where} ORDER BY o.delivery_date, o.delivery_time`)
    .bind(...(shop ? [from, to, shop] : [from, to])));
  if (!orders.length) return [];
  const lines = await all(env.DB.prepare(`SELECT l.*, p.name AS product FROM advance_order_lines l LEFT JOIN products p ON p.id = l.product_id
                                           WHERE l.order_id IN (${orders.map(() => '?').join(',')})`).bind(...orders.map((o) => o.id)));
  return orders.map((o) => ({ ...o, lines: lines.filter((l) => l.order_id === o.id) }));
});

route('POST', '/api/advance-orders', async ({ env, user, body }) => {
  requireRole(user, 'owner', 'shop', 'ordering');
  const shopId = v.int(body.shop_id ?? user.shop_id, 'shop');
  assertShop(user, shopId);
  const o = {
    customer_name: v.str(body.customer_name, 'customer name', { max: 80 }),
    phone: v.optStr(body.phone, 'phone', { max: 20 }),
    delivery_date: v.day(body.delivery_date, 'delivery date'),
    delivery_time: v.time(body.delivery_time, 'delivery time'),
    advance_paid_paise: v.paise(body.advance_paid_paise ?? 0, 'advance'),
    note: v.optStr(body.note, 'note', { max: 500 }),
  };
  const lines = v.arr(body.lines, 'order items', { min: 1, max: 50 }).map((l) => {
    const productId = v.optInt(l.product_id, 'product');
    const custom = v.optStr(l.custom_item, 'item', { max: 200 });
    if (!productId && !custom) throw new HttpError(400, 'Each item needs a product or a description.');
    return { product_id: productId, custom_item: custom, qty: v.num(l.qty, 'quantity', { min: 0.001 }), price_paise: v.paise(l.price_paise ?? 0, 'price') };
  });
  const id = uuid();
  const db = env.DB;
  await db.batch([
    db.prepare(`INSERT INTO advance_orders (id, shop_id, customer_name, phone, delivery_date, delivery_time, advance_paid_paise, note, created_by)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`).bind(id, shopId, o.customer_name, o.phone, o.delivery_date, o.delivery_time, o.advance_paid_paise, o.note, user.id),
    ...lines.map((l) => db.prepare('INSERT INTO advance_order_lines (id, order_id, product_id, custom_item, qty, price_paise) VALUES (?, ?, ?, ?, ?, ?)')
      .bind(uuid(), id, l.product_id, l.custom_item, l.qty, l.price_paise)),
    auditStmt(env, user, 'advance_orders', id, 'create', { ...o, shop_id: shopId, lines }),
  ]);
  return { id };
});

route('POST', '/api/advance-orders/:id/status', async ({ env, user, body, params }) => {
  requireRole(user, ...ALL_STAFF);
  const db = env.DB;
  const o = await db.prepare('SELECT * FROM advance_orders WHERE id = ?').bind(params.id).first();
  if (!o) throw new HttpError(404, 'Order not found');
  assertShop(user, o.shop_id);
  const status = v.oneOf(body.status, ['placed', 'confirmed', 'ready', 'delivered', 'cancelled'], 'status');
  if (o.status === 'delivered' && user.role !== 'owner') throw new HttpError(409, 'This order is already delivered.');
  await db.batch([
    db.prepare(`UPDATE advance_orders SET status = ?, updated_at = datetime('now') WHERE id = ?`).bind(status, o.id),
    auditStmt(env, user, 'advance_orders', o.id, 'status', { from: o.status, to: status }),
  ]);
  return { ok: true };
});

// ─── Production batches ─────────────────────────────────────────────────────
route('POST', '/api/batches', async ({ env, user, body }) => {
  requireRole(user, 'owner', 'production');
  const b = {
    day: v.day(body.day || istToday()),
    product_id: v.int(body.product_id, 'product'),
    qty_produced: v.num(body.qty_produced, 'quantity produced', { min: 0.001, max: 100000 }),
    note: v.optStr(body.note, 'note', { max: 300 }),
  };
  const id = uuid();
  await env.DB.batch([
    env.DB.prepare('INSERT INTO production_batches (id, day, product_id, qty_produced, note, created_by) VALUES (?, ?, ?, ?, ?, ?)')
      .bind(id, b.day, b.product_id, b.qty_produced, b.note, user.id),
    auditStmt(env, user, 'production_batches', id, 'create', b),
  ]);
  return { id };
});

route('GET', '/api/batches', async ({ env, user, q }) => {
  requireRole(user, ...MANAGERS);
  const day = v.day(q.day || istToday());
  return all(env.DB.prepare(`SELECT b.*, p.name AS product FROM production_batches b JOIN products p ON p.id = b.product_id WHERE b.day = ? ORDER BY b.created_at`).bind(day));
});

// ─── Stock ──────────────────────────────────────────────────────────────────
route('GET', '/api/stock', async ({ env, user }) => {
  requireRole(user, ...MANAGERS);
  return all(env.DB.prepare('SELECT * FROM ingredient_stock ORDER BY needs_reorder DESC, name'));
});

route('GET', '/api/stock/movements', async ({ env, user, q }) => {
  requireRole(user, ...MANAGERS);
  const id = v.int(q.ingredient_id, 'ingredient');
  const from = v.day(q.from || addDays(istToday(), -30));
  return all(env.DB.prepare('SELECT * FROM stock_movements WHERE ingredient_id = ? AND day >= ? ORDER BY id DESC LIMIT 500').bind(id, from));
});

route('POST', '/api/stock/adjust', async ({ env, user, body }) => {
  requireRole(user, ...MANAGERS);
  const kind = v.oneOf(body.kind, ['opening', 'adjustment', 'wastage', 'return'], 'type');
  let qty = v.num(body.qty, 'quantity', { min: -100000, max: 100000 });
  if (qty === 0) throw new HttpError(400, 'Quantity cannot be zero.');
  if ((kind === 'wastage' || kind === 'return') && qty > 0) qty = -qty;   // these always reduce stock
  if (kind === 'opening' && qty < 0) throw new HttpError(400, 'Opening stock must be positive.');
  const note = v.optStr(body.note, 'reason', { max: 300 });
  if (kind === 'adjustment' && !note) throw new HttpError(400, 'Give a reason for the adjustment.');
  const ingredientId = v.int(body.ingredient_id, 'ingredient');
  const db = env.DB;
  const ing = await db.prepare('SELECT avg_cost_paise FROM ingredients WHERE id = ?').bind(ingredientId).first();
  if (!ing) throw new HttpError(404, 'Ingredient not found');
  const stmts = [];
  if (kind === 'opening' && body.unit_cost_paise !== undefined) {
    stmts.push(db.prepare('UPDATE ingredients SET avg_cost_paise = ? WHERE id = ?').bind(v.paise(body.unit_cost_paise, 'cost'), ingredientId));
  }
  stmts.push(db.prepare(`INSERT INTO stock_movements (ingredient_id, day, qty, kind, unit_cost_paise, note, created_by) VALUES (?, ?, ?, ?, ?, ?, ?)`)
    .bind(ingredientId, v.day(body.day || istToday()), qty, kind, kind === 'opening' && body.unit_cost_paise !== undefined ? body.unit_cost_paise : ing.avg_cost_paise, note, user.id));
  stmts.push(auditStmt(env, user, 'stock_movements', ingredientId, kind, { qty, note }));
  await db.batch(stmts);
  return { ok: true };
});

// ─── Purchasing ─────────────────────────────────────────────────────────────
route('GET', '/api/purchase-orders', async ({ env, user, q }) => {
  requireRole(user, 'owner', 'ordering', 'production');
  const status = q.status ? v.oneOf(q.status, ['draft', 'ordered', 'received', 'cancelled'], 'status') : null;
  const pos = await all(env.DB.prepare(`SELECT po.*, s.name AS supplier FROM purchase_orders po JOIN suppliers s ON s.id = po.supplier_id
                                         ${status ? 'WHERE po.status = ?' : ''} ORDER BY po.order_date DESC LIMIT 200`).bind(...(status ? [status] : [])));
  if (!pos.length) return [];
  const lines = await all(env.DB.prepare(`SELECT l.*, i.name AS ingredient, i.unit FROM purchase_order_lines l JOIN ingredients i ON i.id = l.ingredient_id
                                           WHERE l.po_id IN (${pos.map(() => '?').join(',')})`).bind(...pos.map((p) => p.id)));
  return pos.map((p) => ({ ...p, lines: lines.filter((l) => l.po_id === p.id) }));
});

route('POST', '/api/purchase-orders', async ({ env, user, body }) => {
  requireRole(user, 'owner', 'ordering');
  const supplierId = v.int(body.supplier_id, 'supplier');
  const lines = v.arr(body.lines, 'items', { min: 1, max: 100 }).map((l) => ({
    ingredient_id: v.int(l.ingredient_id, 'ingredient'), qty: v.num(l.qty, 'quantity', { min: 0.001 }),
    est_unit_cost_paise: v.paise(l.est_unit_cost_paise ?? 0, 'estimated cost'),
  }));
  v.noDuplicates(lines, 'ingredient_id', 'An ingredient');
  const id = uuid();
  const status = body.status === 'ordered' ? 'ordered' : 'draft';
  await env.DB.batch([
    env.DB.prepare('INSERT INTO purchase_orders (id, supplier_id, status, order_date, expected_date, note, created_by) VALUES (?, ?, ?, ?, ?, ?, ?)')
      .bind(id, supplierId, status, istToday(), v.optDay(body.expected_date, 'expected date'), v.optStr(body.note, 'note', { max: 500 }), user.id),
    ...lines.map((l) => env.DB.prepare('INSERT INTO purchase_order_lines (po_id, ingredient_id, qty, est_unit_cost_paise) VALUES (?, ?, ?, ?)')
      .bind(id, l.ingredient_id, l.qty, l.est_unit_cost_paise)),
    auditStmt(env, user, 'purchase_orders', id, 'create', { supplier_id: supplierId, status, lines }),
  ]);
  return { id };
});

route('POST', '/api/purchase-orders/:id/status', async ({ env, user, body, params }) => {
  requireRole(user, 'owner', 'ordering');
  const status = v.oneOf(body.status, ['draft', 'ordered', 'cancelled'], 'status');
  const po = await env.DB.prepare('SELECT status FROM purchase_orders WHERE id = ?').bind(params.id).first();
  if (!po) throw new HttpError(404, 'Purchase order not found');
  if (po.status === 'received') throw new HttpError(409, 'This order has already been received.');
  await env.DB.batch([
    env.DB.prepare(`UPDATE purchase_orders SET status = ?, updated_at = datetime('now') WHERE id = ?`).bind(status, params.id),
    auditStmt(env, user, 'purchase_orders', params.id, 'status', { from: po.status, to: status }),
  ]);
  return { ok: true };
});

// Goods received (supplier bill) → stock and average cost update automatically.
route('POST', '/api/grn', async ({ env, user, body }) => {
  requireRole(user, ...MANAGERS);
  const g = {
    supplier_id: v.int(body.supplier_id, 'supplier'),
    day: v.day(body.day || istToday()),
    bill_no: v.optStr(body.bill_no, 'bill number', { max: 40 }),
    po_id: v.optStr(body.po_id, 'purchase order', { max: 40 }),
    note: v.optStr(body.note, 'note', { max: 300 }),
  };
  if (g.day > istToday()) throw new HttpError(400, 'Receipt date cannot be in the future.');
  const lines = v.arr(body.lines, 'bill lines', { min: 1, max: 100 }).map((l) => ({
    ingredient_id: v.int(l.ingredient_id, 'ingredient'),
    qty: v.num(l.qty, 'quantity', { min: 0.001, max: 1000000 }),
    unit_cost_paise: v.paise(l.unit_cost_paise, 'rate'),
  }));
  v.noDuplicates(lines, 'ingredient_id', 'An ingredient');
  const db = env.DB;
  if (g.bill_no) {
    const dup = await db.prepare('SELECT id FROM goods_receipts WHERE supplier_id = ? AND bill_no = ?').bind(g.supplier_id, g.bill_no).first();
    if (dup) throw new HttpError(409, 'This supplier bill number is already entered.');
  }
  const id = uuid();
  const stmts = [
    db.prepare('INSERT INTO goods_receipts (id, supplier_id, day, bill_no, po_id, note, created_by) VALUES (?, ?, ?, ?, ?, ?, ?)')
      .bind(id, g.supplier_id, g.day, g.bill_no, g.po_id, g.note, user.id),
    ...lines.map((l) => db.prepare('INSERT INTO goods_receipt_lines (grn_id, ingredient_id, qty, unit_cost_paise) VALUES (?, ?, ?, ?)')
      .bind(id, l.ingredient_id, l.qty, l.unit_cost_paise)),
  ];
  if (g.po_id) stmts.push(db.prepare(`UPDATE purchase_orders SET status = 'received', updated_at = datetime('now') WHERE id = ? AND status <> 'cancelled'`).bind(g.po_id));
  stmts.push(auditStmt(env, user, 'goods_receipts', id, 'create', { ...g, lines }));
  await db.batch(stmts);
  return { id, total_paise: lines.reduce((a, l) => a + Math.round(l.qty * l.unit_cost_paise), 0) };
});

route('GET', '/api/grn', async ({ env, user, q }) => {
  requireRole(user, ...MANAGERS);
  const from = v.day(q.from || addDays(istToday(), -30));
  const to = v.day(q.to || istToday());
  return all(env.DB.prepare(`SELECT g.id, g.day, g.bill_no, g.po_id, s.name AS supplier, i.name AS ingredient, i.unit, l.qty, l.unit_cost_paise, l.line_total_paise
                               FROM goods_receipts g JOIN suppliers s ON s.id = g.supplier_id
                               JOIN goods_receipt_lines l ON l.grn_id = g.id JOIN ingredients i ON i.id = l.ingredient_id
                              WHERE g.day BETWEEN ? AND ? ORDER BY g.day DESC, g.created_at DESC`).bind(from, to));
});

route('POST', '/api/supplier-payments', async ({ env, user, body }) => {
  requireRole(user, 'owner');
  const p = {
    supplier_id: v.int(body.supplier_id, 'supplier'),
    day: v.day(body.day || istToday()),
    amount_paise: v.int(body.amount_paise, 'amount', { min: 1, max: 1e11 }),
    mode: v.oneOf(body.mode || 'cash', ['cash', 'upi', 'bank', 'cheque'], 'payment mode'),
    reference: v.optStr(body.reference, 'reference', { max: 60 }),
  };
  const id = uuid();
  await env.DB.batch([
    env.DB.prepare('INSERT INTO supplier_payments (id, supplier_id, day, amount_paise, mode, reference, created_by) VALUES (?, ?, ?, ?, ?, ?, ?)')
      .bind(id, p.supplier_id, p.day, p.amount_paise, p.mode, p.reference, user.id),
    auditStmt(env, user, 'supplier_payments', id, 'create', p),
  ]);
  return { id };
});

route('GET', '/api/suppliers/balances', async ({ env, user }) => {
  requireRole(user, 'owner', 'ordering');
  return all(env.DB.prepare('SELECT * FROM supplier_balances ORDER BY balance_paise DESC'));
});

// ─── Daily cash & expenses ──────────────────────────────────────────────────
route('PUT', '/api/daily-cash', async ({ env, user, body }) => {
  requireRole(user, 'owner', 'shop');
  const shopId = v.int(body.shop_id ?? user.shop_id, 'shop');
  assertShop(user, shopId);
  const day = v.day(body.day || istToday());
  if (day > istToday()) throw new HttpError(400, 'Date cannot be in the future.');
  if (user.role !== 'owner' && day < addDays(istToday(), -2)) throw new HttpError(403, 'Only the owner can change cash older than 2 days.');
  const c = {
    opening_paise: v.paise(body.opening_paise ?? 0, 'opening cash'),
    closing_paise: v.paise(body.closing_paise ?? 0, 'closing cash'),
    closing_notes: body.closing_notes ? JSON.stringify(body.closing_notes).slice(0, 2000) : null,
    upi_paise: v.paise(body.upi_paise ?? 0, 'UPI'),
    card_paise: v.paise(body.card_paise ?? 0, 'card'),
    credit_sales_paise: v.paise(body.credit_sales_paise ?? 0, 'credit sales'),
    cash_retained_paise: v.paise(body.cash_retained_paise ?? 0, 'cash retained'),
    walk_ins: v.int(body.walk_ins ?? 0, 'walk-ins', { min: 0, max: 100000 }),
    note: v.optStr(body.note, 'note', { max: 1000 }),
  };
  const db = env.DB;
  const old = await db.prepare('SELECT * FROM daily_cash WHERE shop_id = ? AND day = ?').bind(shopId, day).first();
  await db.batch([
    db.prepare(`INSERT INTO daily_cash (id, shop_id, day, opening_paise, closing_paise, closing_notes, upi_paise, card_paise, credit_sales_paise, cash_retained_paise, walk_ins, note, created_by)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT (shop_id, day) DO UPDATE SET opening_paise = excluded.opening_paise, closing_paise = excluded.closing_paise,
                  closing_notes = excluded.closing_notes, upi_paise = excluded.upi_paise, card_paise = excluded.card_paise,
                  credit_sales_paise = excluded.credit_sales_paise, cash_retained_paise = excluded.cash_retained_paise,
                  walk_ins = excluded.walk_ins, note = excluded.note, updated_at = datetime('now')`)
      .bind(old ? old.id : uuid(), shopId, day, c.opening_paise, c.closing_paise, c.closing_notes, c.upi_paise, c.card_paise,
        c.credit_sales_paise, c.cash_retained_paise, c.walk_ins, c.note, user.id),
    auditStmt(env, user, 'daily_cash', `${shopId}:${day}`, old ? 'update' : 'create', { old, new: c }),
  ]);
  return { ok: true };
});

route('GET', '/api/daily-cash', async ({ env, user, q }) => {
  requireRole(user, 'owner', 'shop');
  const shopId = scopedShop(user, q.shop_id) ?? v.int(q.shop_id, 'shop');
  const day = v.day(q.day || istToday());
  const [cash, exp, check] = await env.DB.batch([
    env.DB.prepare('SELECT * FROM daily_cash WHERE shop_id = ? AND day = ?').bind(shopId, day),
    env.DB.prepare('SELECT * FROM expenses WHERE shop_id = ? AND day = ? ORDER BY created_at').bind(shopId, day),
    env.DB.prepare('SELECT * FROM cash_vs_sales WHERE shop_id = ? AND day = ?').bind(shopId, day),
  ]);
  const out = { cash: cash.results[0] || null, expenses: exp.results };
  if (user.role === 'owner') out.check = check.results[0] || null;
  return out;
});

route('POST', '/api/expenses', async ({ env, user, body }) => {
  requireRole(user, 'owner', 'shop');
  const shopId = v.int(body.shop_id ?? user.shop_id, 'shop');
  assertShop(user, shopId);
  const e = {
    day: v.day(body.day || istToday()),
    category: v.str(body.category, 'category', { max: 40 }),
    description: v.optStr(body.description, 'description', { max: 200 }),
    amount_paise: v.int(body.amount_paise, 'amount', { min: 1, max: 1e10 }),
    paid_from: v.oneOf(body.paid_from || 'cash', ['cash', 'upi', 'bank'], 'paid from'),
  };
  if (e.day > istToday()) throw new HttpError(400, 'Date cannot be in the future.');
  const id = uuid();
  await env.DB.batch([
    env.DB.prepare('INSERT INTO expenses (id, shop_id, day, category, description, amount_paise, paid_from, created_by) VALUES (?, ?, ?, ?, ?, ?, ?, ?)')
      .bind(id, shopId, e.day, e.category, e.description, e.amount_paise, e.paid_from, user.id),
    auditStmt(env, user, 'expenses', id, 'create', { ...e, shop_id: shopId }),
  ]);
  return { id };
});

route('DELETE', '/api/expenses/:id', async ({ env, user, params }) => {
  requireRole(user, 'owner', 'shop');
  const e = await env.DB.prepare('SELECT * FROM expenses WHERE id = ?').bind(params.id).first();
  if (!e) throw new HttpError(404, 'Expense not found');
  assertShop(user, e.shop_id);
  if (user.role !== 'owner' && e.day !== istToday()) throw new HttpError(403, 'Only today\'s expenses can be removed. Ask the owner.');
  await env.DB.batch([
    env.DB.prepare('DELETE FROM expenses WHERE id = ?').bind(e.id),
    auditStmt(env, user, 'expenses', e.id, 'delete', e),
  ]);
  return { ok: true };
});

// ─── Reports, forecast, audit ───────────────────────────────────────────────
route('GET', '/api/reports/sales', async ({ env, user, q }) => {
  requireRole(user, ...ALL_STAFF);
  const to = v.day(q.to || istToday());
  const from = v.day(q.from || addDays(to, -6));
  if (from > to || to > addDays(from, 400)) throw new HttpError(400, 'Choose a date range of up to 400 days.');
  const shop = scopedShop(user, q.shop_id);
  return all(env.DB.prepare(`SELECT * FROM daily_sales WHERE day BETWEEN ? AND ?${shop ? ' AND shop_id = ?' : ''} ORDER BY day, shop_id, product`)
    .bind(...(shop ? [from, to, shop] : [from, to])));
});

route('GET', '/api/reports/cash-check', async ({ env, user, q }) => {
  requireRole(user, 'owner');
  const to = v.day(q.to || istToday());
  const from = v.day(q.from || addDays(to, -30));
  return all(env.DB.prepare(`SELECT *, collected_paise - expected_sales_paise AS difference_paise FROM cash_vs_sales WHERE day BETWEEN ? AND ? ORDER BY day DESC, shop_id`).bind(from, to));
});

route('GET', '/api/reports/costing', async ({ env, user }) => {
  requireRole(user, 'owner', 'production');
  return all(env.DB.prepare('SELECT * FROM product_costing ORDER BY margin_pct'));
});

route('GET', '/api/forecast', async ({ env, user, q }) => {
  requireRole(user, ...ALL_STAFF);
  const shopId = scopedShop(user, q.shop_id) ?? v.int(q.shop_id, 'shop');
  return forecastDemand(env.DB, shopId, v.day(q.date || addDays(istToday(), 1)));
});

route('GET', '/api/raw-material-plan', async ({ env, user, q }) => {
  requireRole(user, ...MANAGERS);
  return rawMaterialPlan(env.DB, v.day(q.date || addDays(istToday(), 1)));
});

route('GET', '/api/audit', async ({ env, user, q }) => {
  requireRole(user, 'owner');
  const limit = Math.min(v.optInt(q.limit, 'limit', { min: 1, max: 500 }) ?? 100, 500);
  const before = v.optInt(q.before, 'before', { min: 1 });
  return all(env.DB.prepare(`SELECT * FROM audit_log ${before ? 'WHERE id < ?' : ''} ORDER BY id DESC LIMIT ?`).bind(...(before ? [before, limit] : [limit])));
});

// ─── Backup export (used by the nightly Google Drive backup) ────────────────
const EXPORT_TABLES = ['shops', 'product_categories', 'products', 'product_aliases', 'ingredients', 'suppliers', 'recipes', 'recipe_lines',
  'calendar_days', 'settings', 'production_orders', 'production_order_lines', 'dispatches', 'dispatch_lines', 'closing_counts', 'closing_lines',
  'advance_orders', 'advance_order_lines', 'production_batches', 'stock_movements', 'purchase_orders', 'purchase_order_lines',
  'goods_receipts', 'goods_receipt_lines', 'supplier_payments', 'daily_cash', 'expenses', 'audit_log', 'users'];

route('GET', '/api/admin/export', async ({ env, request, q }) => {
  if (!env.EXPORT_KEY || !safeEqual(request.headers.get('x-export-key') || '', env.EXPORT_KEY)) throw new HttpError(403, 'Export key required.');
  if (!q.table) return { tables: EXPORT_TABLES };
  const table = v.oneOf(q.table, EXPORT_TABLES, 'table');
  const after = v.optInt(q.after, 'after', { min: 0 }) ?? 0;
  const cols = table === 'users' ? 'rowid AS _rowid, id, username, display_name, role, shop_id, active, created_at' : 'rowid AS _rowid, *';
  const rows = await all(env.DB.prepare(`SELECT ${cols} FROM ${table} WHERE rowid > ? ORDER BY rowid LIMIT 2000`).bind(after));
  return { table, rows, next: rows.length === 2000 ? rows[rows.length - 1]._rowid : null };
}, { auth: false });
