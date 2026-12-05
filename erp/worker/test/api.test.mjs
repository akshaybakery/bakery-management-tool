// End-to-end tests: the real Worker on Cloudflare's local runtime (Miniflare) with a real D1 database.
// Run: node test/api.test.mjs   (MINIFLARE=<path> to use a miniflare install elsewhere)
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import assert from 'node:assert/strict';

const { Miniflare } = await import(process.env.MINIFLARE || 'miniflare');
const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');

const mf = new Miniflare({
  modules: true,
  modulesRules: [{ type: 'ESModule', include: ['**/*.js'] }],
  scriptPath: path.join(root, 'src', 'index.js'),
  modulesRoot: path.join(root, 'src'),
  compatibilityDate: '2026-08-01',
  d1Databases: ['DB'],
  bindings: { SETUP_KEY: 'setup-secret-123', EXPORT_KEY: 'export-secret-456', ALLOWED_ORIGINS: 'https://app.akshaybakery.com' },
});
const db = await mf.getD1Database('DB');

// Apply the migration the way wrangler does (triggers contain ';' inside BEGIN … END).
function splitSql(sql) {
  const out = []; let cur = []; let inTrigger = false;
  for (const raw of sql.split('\n')) {
    const line = raw.replace(/--.*$/, '');
    if (!line.trim()) continue;
    if (/^\s*CREATE TRIGGER/i.test(line)) inTrigger = true;
    cur.push(line);
    const done = inTrigger ? /\bEND;\s*$/i.test(line) : /;\s*$/.test(line);
    if (done) { out.push(cur.join('\n')); cur = []; inTrigger = false; }
  }
  return out;
}
const stmts = splitSql(readFileSync(path.join(root, 'migrations', '0001_schema.sql'), 'utf8'));
await db.batch(stmts.map((s) => db.prepare(s)));

async function api(token, method, p, body, headers = {}) {
  const res = await mf.dispatchFetch('https://erp.test' + p, {
    method,
    headers: { ...(token ? { authorization: 'Bearer ' + token } : {}), ...(body ? { 'content-type': 'application/json' } : {}), ...headers },
    body: body ? JSON.stringify(body) : undefined,
  });
  const text = await res.text();
  let data; try { data = JSON.parse(text); } catch { data = text; }
  return { status: res.status, data, headers: res.headers };
}
const ok = (r) => { assert.ok(r.status === 200, `${r.status}: ${JSON.stringify(r.data)}`); return r.data; };
const err = (r, status, re) => { assert.equal(r.status, status, JSON.stringify(r.data)); if (re) assert.match(r.data.error, re); return r.data; };

const results = [];
async function test(name, fn) {
  try { await fn(); results.push(['PASS', name]); }
  catch (e) { results.push(['FAIL', name + ' — ' + String(e.message).split('\n')[0]]); }
}

const istToday = () => new Date(Date.now() + 5.5 * 3600e3).toISOString().slice(0, 10);
const addDays = (d, n) => { const x = new Date(d + 'T00:00:00Z'); x.setUTCDate(x.getUTCDate() + n); return x.toISOString().slice(0, 10); };
const TODAY = istToday();
const T = (() => { let d = addDays(TODAY, 1); while (new Date(d + 'T00:00:00Z').getUTCDay() !== 1) d = addDays(d, 1); return d; })(); // next Monday
const tok = {};
const ids = {};

// ─── Setup & login ──────────────────────────────────────────────────────────
await test('first owner is created only with the setup key, only once', async () => {
  err(await api(null, 'POST', '/api/setup', { username: 'owner', password: 'Owner#2026x' }), 403);
  ok(await api(null, 'POST', '/api/setup', { username: 'owner', password: 'Owner#2026x', display_name: 'C' }, { 'x-setup-key': 'setup-secret-123' }));
  err(await api(null, 'POST', '/api/setup', { username: 'x', password: 'Another#2026' }, { 'x-setup-key': 'setup-secret-123' }), 409);
  tok.owner = ok(await api(null, 'POST', '/api/login', { username: 'Owner', password: 'Owner#2026x' })).token;
  err(await api(null, 'POST', '/api/login', { username: 'owner', password: 'wrong-password' }), 401, /Wrong username or password/);
  err(await api(null, 'POST', '/api/login', { username: 'nobody', password: 'wrong-password' }), 401, /Wrong username or password/);
});

await test('owner creates staff logins; weak passwords refused', async () => {
  err(await api(tok.owner, 'POST', '/api/users', { username: 'highway', display_name: 'Highway', role: 'shop', shop_id: 1, password: '1234' }), 400, /at least 8/);
  const mk = (username, role, shop_id) => api(tok.owner, 'POST', '/api/users', { username, display_name: username, role, shop_id, password: 'Strong#' + username + '9' });
  for (const [u, r, s] of [['highway', 'shop', 1], ['mainroad', 'shop', 2], ['production', 'production'], ['ordering', 'ordering'], ['hr', 'hr'], ['temp', 'shop', 1]]) ok(await mk(u, r, s));
  for (const u of ['highway', 'mainroad', 'production', 'ordering', 'hr', 'temp']) {
    tok[u] = ok(await api(null, 'POST', '/api/login', { username: u, password: 'Strong#' + u + '9' })).token;
  }
  err(await api(tok.highway, 'POST', '/api/users', { username: 'x', role: 'owner', password: 'Strong#pass1' }), 403);
});

await test('5 wrong passwords lock that login (and only that login)', async () => {
  for (let i = 0; i < 5; i++) await api(null, 'POST', '/api/login', { username: 'temp', password: 'nope-nope-' + i });
  err(await api(null, 'POST', '/api/login', { username: 'temp', password: 'Strong#temp9' }), 429, /Try again in 1 min/);
  ok(await api(null, 'POST', '/api/login', { username: 'mainroad', password: 'Strong#mainroad9' }));
});

await test('no login, expired or fake token → refused', async () => {
  err(await api(null, 'GET', '/api/masters'), 401);
  err(await api('x'.repeat(43), 'GET', '/api/masters'), 401);
  assert.equal((await api(tok.owner, 'GET', '/api/me')).data.role, 'owner');
});

// ─── Masters ────────────────────────────────────────────────────────────────
await test('owner sets up products, ingredients, supplier, recipe', async () => {
  ids.bun = ok(await api(tok.owner, 'POST', '/api/products', { name: 'Bun', category_id: 1, price_paise: 1000, gst_rate: 5, order_multiple: 5 })).id;
  ids.plum = ok(await api(tok.owner, 'POST', '/api/products', { name: 'Plum Cake', category_id: 1, price_paise: 45000, gst_rate: 5, shelf_life_days: 5 })).id;
  ids.puffs = ok(await api(tok.owner, 'POST', '/api/products', { name: 'Puffs', category_id: 2, price_paise: 2000 })).id;
  err(await api(tok.owner, 'POST', '/api/products', { name: 'bun', category_id: 1 }), 409, /already exists/);
  ids.maida = ok(await api(tok.ordering, 'POST', '/api/ingredients', { name: 'Maida', unit: 'kg', reorder_level: 30, reorder_qty: 50 })).id;
  ids.sugar = ok(await api(tok.ordering, 'POST', '/api/ingredients', { name: 'Sugar', unit: 'kg', reorder_level: 10, reorder_qty: 25 })).id;
  ids.milma = ok(await api(tok.ordering, 'POST', '/api/suppliers', { name: 'Milma Traders', phone: '9847000000' })).id;
  ok(await api(tok.production, 'POST', '/api/recipes', { product_id: ids.bun, yield_qty: 100, scrap_pct: 3,
    lines: [{ ingredient_id: ids.maida, qty: 10 }, { ingredient_id: ids.sugar, qty: 2 }] }));
  err(await api(tok.highway, 'POST', '/api/products', { name: 'X', category_id: 1 }), 403);
  err(await api(tok.production, 'POST', '/api/products', { name: 'X', category_id: 1 }), 403);
});

await test('shop staff see products but not stock, costs, suppliers or recipes', async () => {
  const m = ok(await api(tok.highway, 'GET', '/api/masters'));
  assert.equal(m.products.length, 3);
  assert.equal(m.ingredients, undefined);
  assert.equal(m.recipes, undefined);
  err(await api(tok.highway, 'GET', '/api/stock'), 403);
  err(await api(tok.highway, 'GET', '/api/reports/costing'), 403);
  err(await api(tok.hr, 'GET', '/api/stock'), 403);
});

// ─── Purchasing & stock ─────────────────────────────────────────────────────
await test('goods received add stock with weighted average cost; duplicate bills blocked', async () => {
  ok(await api(tok.ordering, 'POST', '/api/grn', { supplier_id: ids.milma, day: TODAY, bill_no: 'B-1',
    lines: [{ ingredient_id: ids.maida, qty: 50, unit_cost_paise: 4000 }, { ingredient_id: ids.sugar, qty: 20, unit_cost_paise: 4500 }] }));
  ok(await api(tok.ordering, 'POST', '/api/grn', { supplier_id: ids.milma, day: TODAY, bill_no: 'B-2',
    lines: [{ ingredient_id: ids.maida, qty: 50, unit_cost_paise: 5000 }] }));
  err(await api(tok.ordering, 'POST', '/api/grn', { supplier_id: ids.milma, bill_no: 'B-2', lines: [{ ingredient_id: ids.maida, qty: 1, unit_cost_paise: 1 }] }), 409, /already entered/);
  err(await api(tok.ordering, 'POST', '/api/grn', { supplier_id: ids.milma, lines: [{ ingredient_id: ids.maida, qty: 1, unit_cost_paise: 1 }, { ingredient_id: ids.maida, qty: 1, unit_cost_paise: 1 }] }), 400, /twice/);
  const s = ok(await api(tok.production, 'GET', '/api/stock'));
  const maida = s.find((x) => x.name === 'Maida');
  assert.equal(maida.stock_qty, 100);
  assert.equal(maida.avg_cost_paise, 4500);
});

await test('stock history cannot be edited or deleted, even directly in the database', async () => {
  await assert.rejects(db.prepare('UPDATE stock_movements SET qty = 999').run(), /cannot be edited/);
  await assert.rejects(db.prepare('DELETE FROM stock_movements').run(), /cannot be edited/);
  await assert.rejects(db.prepare('DELETE FROM goods_receipt_lines').run(), /cannot be changed/);
  await assert.rejects(db.prepare('DELETE FROM audit_log').run(), /cannot be changed/);
});

await test('baking a batch uses ingredients by recipe (+3% scrap); no recipe → clear message', async () => {
  ok(await api(tok.production, 'POST', '/api/batches', { day: TODAY, product_id: ids.bun, qty_produced: 200 }));
  const s = ok(await api(tok.production, 'GET', '/api/stock'));
  assert.equal(s.find((x) => x.name === 'Maida').stock_qty, 79.4);
  assert.equal(s.find((x) => x.name === 'Sugar').stock_qty, 15.88);
  err(await api(tok.production, 'POST', '/api/batches', { product_id: ids.puffs, qty_produced: 10 }), 409, /No recipe/);
});

await test('stock adjustments need a reason; wastage always reduces stock', async () => {
  err(await api(tok.production, 'POST', '/api/stock/adjust', { ingredient_id: ids.sugar, qty: -1, kind: 'adjustment' }), 400, /reason/);
  ok(await api(tok.production, 'POST', '/api/stock/adjust', { ingredient_id: ids.sugar, qty: 0.88, kind: 'wastage', note: 'spilled' }));
  const s = ok(await api(tok.production, 'GET', '/api/stock'));
  assert.equal(s.find((x) => x.name === 'Sugar').stock_qty, 15);
});

await test('supplier balance = bills − payments; only owner pays', async () => {
  ok(await api(tok.owner, 'POST', '/api/supplier-payments', { supplier_id: ids.milma, amount_paise: 300000, mode: 'upi' }));
  err(await api(tok.ordering, 'POST', '/api/supplier-payments', { supplier_id: ids.milma, amount_paise: 100 }), 403);
  const b = ok(await api(tok.ordering, 'GET', '/api/suppliers/balances'));
  assert.deepEqual([b[0].billed_paise, b[0].paid_paise, b[0].balance_paise], [540000, 300000, 240000]);
});

// ─── Dispatch → closing count → sales ──────────────────────────────────────
await test('closing count is pre-filled from dispatches and cannot be submitted half-done', async () => {
  ok(await api(tok.production, 'POST', '/api/dispatches', { shop_id: 1, day: TODAY, lines: [{ product_id: ids.bun, qty: 100 }, { product_id: ids.plum, qty: 10 }] }));
  const c = ok(await api(tok.highway, 'POST', '/api/closing/open', { shop_id: 1, day: TODAY }));
  ids.count = c.id;
  assert.deepEqual(c.lines.map((l) => [l.product, l.received]), [['Bun', 100], ['Plum Cake', 10]]);
  ok(await api(tok.production, 'POST', '/api/dispatches', { shop_id: 1, day: TODAY, lines: [{ product_id: ids.bun, qty: 20 }] })); // second trip
  const c2 = ok(await api(tok.highway, 'GET', `/api/closing?day=${TODAY}`));
  assert.equal(c2.lines.find((l) => l.product === 'Bun').received, 120);
  err(await api(tok.highway, 'POST', `/api/closing/${ids.count}/submit`), 409, /leftover quantity for every product/);
});

await test('wastage needs a reason; submitted count is locked for staff, owner can correct', async () => {
  err(await api(tok.highway, 'PUT', `/api/closing/${ids.count}`, { lines: [{ product_id: ids.bun, leftover: 10, wasted: 5 }] }), 400, /reason/);
  ok(await api(tok.highway, 'PUT', `/api/closing/${ids.count}`, { lines: [
    { product_id: ids.bun, leftover: 12, wasted: 5, waste_reason: 'stale' },
    { product_id: ids.plum, leftover: 4 }] }));
  const s = ok(await api(tok.highway, 'POST', `/api/closing/${ids.count}/submit`));
  assert.equal(s.status, 'submitted');
  err(await api(tok.highway, 'PUT', `/api/closing/${ids.count}`, { lines: [{ product_id: ids.bun, leftover: 0 }] }), 409, /already submitted/);
  ok(await api(tok.owner, 'PUT', `/api/closing/${ids.count}`, { lines: [{ product_id: ids.bun, leftover: 10, wasted: 5, waste_reason: 'stale' }] }));
});

await test('sold = received − leftover − wasted, with sales value', async () => {
  const s = ok(await api(tok.highway, 'GET', `/api/reports/sales?from=${TODAY}&to=${TODAY}`));
  assert.deepEqual(s.map((r) => [r.product, r.sold, r.sales_value_paise]), [['Bun', 105, 105000], ['Plum Cake', 6, 270000]]);
});

await test('shops are walled off from each other; HR sees no shop data', async () => {
  err(await api(tok.mainroad, 'POST', '/api/closing/open', { shop_id: 1, day: TODAY }), 403);
  err(await api(tok.mainroad, 'PUT', `/api/closing/${ids.count}`, { lines: [{ product_id: ids.bun, leftover: 0 }] }), 403);
  assert.equal(ok(await api(tok.mainroad, 'GET', `/api/reports/sales?from=${TODAY}&to=${TODAY}&shop_id=1`)).length, 0); // pinned to own shop
  err(await api(tok.hr, 'GET', `/api/reports/sales`), 403);
  err(await api(tok.hr, 'POST', '/api/closing/open', { shop_id: 1 }), 403);
});

await test('cash check: counted sales vs money collected (owner only)', async () => {
  ok(await api(tok.highway, 'PUT', '/api/daily-cash', { day: TODAY, opening_paise: 100000, closing_paise: 300000, upi_paise: 150000 }));
  ok(await api(tok.highway, 'POST', '/api/expenses', { day: TODAY, category: 'Transport', amount_paise: 20000 }));
  const own = ok(await api(tok.owner, 'GET', `/api/daily-cash?shop_id=1&day=${TODAY}`));
  assert.deepEqual([own.check.expected_sales_paise, own.check.collected_paise], [375000, 370000]); // ₹50 short
  assert.equal(ok(await api(tok.highway, 'GET', `/api/daily-cash?day=${TODAY}`)).check, undefined);
  err(await api(tok.mainroad, 'PUT', '/api/daily-cash', { shop_id: 1, day: TODAY }), 403);
});

// ─── Production orders ─────────────────────────────────────────────────────
await test('production order: shop submits, production approves and locks, shop locked out', async () => {
  const day = addDays(TODAY, 1);
  const o = ok(await api(tok.highway, 'PUT', '/api/production-orders', { shop_id: 1, for_date: day, lines: [{ product_id: ids.bun, requested_qty: 150 }], submit: true }));
  assert.equal(o.status, 'submitted');
  err(await api(tok.mainroad, 'PUT', '/api/production-orders', { shop_id: 1, for_date: day, lines: [] }), 403);
  err(await api(tok.highway, 'POST', `/api/production-orders/${o.id}/approve`, { lock: true }), 403);
  const a = ok(await api(tok.production, 'POST', `/api/production-orders/${o.id}/approve`, { lines: [{ product_id: ids.bun, approved_qty: 140 }], lock: true }));
  assert.equal(a.status, 'locked');
  assert.equal(a.lines[0].approved_qty, 140);
  err(await api(tok.highway, 'PUT', '/api/production-orders', { shop_id: 1, for_date: day, lines: [{ product_id: ids.bun, requested_qty: 500 }] }), 409, /locked/);
  const plan = ok(await api(tok.production, 'GET', `/api/production-plan?date=${day}`));
  assert.equal(plan.find((p) => p.product === 'Bun').by_shop.find((s) => s.shop_id === 1).qty, 140);
});

// ─── Forecast ───────────────────────────────────────────────────────────────
async function closeDay(shop, day, lines) {
  ok(await api(tok.production, 'POST', '/api/dispatches', { shop_id: shop, day, lines: lines.map((l) => ({ product_id: l.product_id, qty: l.received })) }));
  const c = ok(await api(tok.owner, 'POST', '/api/closing/open', { shop_id: shop, day }));
  ok(await api(tok.owner, 'PUT', `/api/closing/${c.id}`, { lines: lines.map(({ received, ...rest }) => rest) }));
  ok(await api(tok.owner, 'POST', `/api/closing/${c.id}/submit`));
}

await test('forecast: same weekday, recent weeks weigh more, sold-out uplift, rounding, advance orders', async () => {
  for (let w = 1; w <= 8; w++) {
    const day = addDays(T, -7 * w);
    if (day > TODAY) continue;
    const soldOut = w === 1;
    await closeDay(1, day, [{ product_id: ids.bun, received: soldOut ? 120 : 110, leftover: soldOut ? 0 : 6, wasted: soldOut ? 0 : 4, waste_reason: soldOut ? undefined : 'stale', sold_out_at: soldOut ? '18:00' : null }]);
  }
  ok(await api(tok.highway, 'POST', '/api/advance-orders', { customer_name: 'Anu', delivery_date: T, lines: [{ product_id: ids.bun, qty: 30 }] }));
  const f = ok(await api(tok.highway, 'GET', `/api/forecast?date=${T}`));
  const bun = f.find((r) => r.product === 'Bun');
  // weights 8..1 → (138*8 + 100*(7+6+5+4+3+2+1)) / 36 = 108.44 → ×(waste trim none: sold out once) → up to multiple of 5 = 110, + 30
  assert.equal(bun.base_demand, 108.44);
  assert.equal(bun.suggested_qty, 140);
  assert.equal(bun.samples, 8);
  assert.equal(bun.sold_out_days, 1);
  assert.match(bun.basis, /same weekday, last 8 weeks/);
});

await test('forecast: a festival uses the jump seen at the same festival last time', async () => {
  const lastOnam = addDays(T, -100);
  for (let i = 1; i <= 7; i++) await closeDay(1, addDays(lastOnam, -i), [{ product_id: ids.bun, received: 100, leftover: 0 }]);
  ok(await api(tok.owner, 'POST', '/api/calendar', { day: lastOnam, festival: 'Onam' }));
  ok(await api(tok.owner, 'POST', '/api/calendar', { day: T, festival: 'Onam' }));
  await closeDay(1, lastOnam, [{ product_id: ids.bun, received: 250, leftover: 0 }]);
  const f = ok(await api(tok.highway, 'GET', `/api/forecast?date=${T}`)).find((r) => r.product === 'Bun');
  assert.equal(f.festival_factor, 2.5);
  assert.equal(f.suggested_qty, 275 + 30);   // ceil(108.44 × 2.5 / 5) × 5 + 30
  assert.match(f.basis, /Onam adjustment/);
  ok(await api(tok.owner, 'POST', '/api/calendar', { day: T, festival: null }));
});

await test('forecast: no history → nothing invented; shops can only forecast their own shop', async () => {
  assert.deepEqual(ok(await api(tok.mainroad, 'GET', `/api/forecast?date=${T}`)), []);
  const own = ok(await api(tok.mainroad, 'GET', `/api/forecast?date=${T}&shop_id=1`)); // pinned to Mainroad anyway
  assert.deepEqual(own, []);
});

await test('raw-material plan: production plan × recipe vs stock → what to buy', async () => {
  const r = ok(await api(tok.production, 'GET', `/api/raw-material-plan?date=${T}`));
  const maida = r.lines.find((x) => x.ingredient === 'Maida');
  assert.equal(maida.required_qty, 14.42);          // 140 buns × 10 kg / 100 × 1.03
  assert.equal(maida.shortfall_qty, 0);
  assert.ok(r.products_without_recipe.length === 0 || !r.products_without_recipe.includes(ids.bun));
  err(await api(tok.highway, 'GET', `/api/raw-material-plan?date=${T}`), 403);
});

await test('product costing: material cost per piece and margin', async () => {
  const c = ok(await api(tok.owner, 'GET', '/api/reports/costing')).find((x) => x.name === 'Bun');
  assert.equal(c.material_cost_paise, 556.2);       // (10×4500 + 2×4500) × 1.03 / 100
  assert.equal(c.margin_pct, 41.6);
});

// ─── Audit, users, sessions, backup ─────────────────────────────────────────
await test('every change is in the audit log with who did it; owner-only', async () => {
  const a = ok(await api(tok.owner, 'GET', '/api/audit?limit=500'));
  assert.ok(a.some((x) => x.table_name === 'goods_receipts' && x.username === 'ordering'));
  assert.ok(a.some((x) => x.table_name === 'closing_counts' && x.action === 'owner_correction' && x.username === 'owner'));
  assert.ok(a.some((x) => x.table_name === 'users' && x.action === 'locked'));
  err(await api(tok.highway, 'GET', '/api/audit'), 403);
});

await test('deactivating a user or resetting a password logs them out immediately', async () => {
  const users = ok(await api(tok.owner, 'GET', '/api/users'));
  const mr = users.find((u) => u.username === 'mainroad');
  ok(await api(tok.owner, 'PUT', `/api/users/${mr.id}`, { active: false }));
  err(await api(tok.mainroad, 'GET', '/api/masters'), 401);
  err(await api(null, 'POST', '/api/login', { username: 'mainroad', password: 'Strong#mainroad9' }), 401);
  ok(await api(tok.owner, 'PUT', `/api/users/${mr.id}`, { active: true, password: 'NewPass#2026' }));
  tok.mainroad = ok(await api(null, 'POST', '/api/login', { username: 'mainroad', password: 'NewPass#2026' })).token;
  const owner = users.find((u) => u.username === 'owner');
  err(await api(tok.owner, 'PUT', `/api/users/${owner.id}`, { active: false }), 400, /own owner access/);
});

await test('change own password; logout ends the session', async () => {
  err(await api(tok.highway, 'POST', '/api/me/password', { current_password: 'wrong', new_password: 'Another#2026' }), 400);
  ok(await api(tok.highway, 'POST', '/api/me/password', { current_password: 'Strong#highway9', new_password: 'Another#2026' }));
  ok(await api(tok.highway, 'POST', '/api/logout'));
  err(await api(tok.highway, 'GET', '/api/me'), 401);
});

await test('backup export needs its key and never includes password hashes', async () => {
  err(await api(null, 'GET', '/api/admin/export?table=users'), 403);
  const t = ok(await api(null, 'GET', '/api/admin/export', null, { 'x-export-key': 'export-secret-456' }));
  assert.ok(t.tables.includes('closing_lines'));
  const u = ok(await api(null, 'GET', '/api/admin/export?table=users', null, { 'x-export-key': 'export-secret-456' }));
  assert.ok(u.rows.length >= 7 && !('pass_hash' in u.rows[0]) && !('pass_salt' in u.rows[0]));
  const s = ok(await api(null, 'GET', '/api/admin/export?table=stock_movements', null, { 'x-export-key': 'export-secret-456' }));
  assert.ok(s.rows.length >= 6);
});

await test('only the app\'s own website may call the API from a browser', async () => {
  const good = await mf.dispatchFetch('https://erp.test/api/health', { method: 'OPTIONS', headers: { origin: 'https://app.akshaybakery.com' } });
  assert.equal(good.headers.get('access-control-allow-origin'), 'https://app.akshaybakery.com');
  const badO = await mf.dispatchFetch('https://erp.test/api/health', { method: 'OPTIONS', headers: { origin: 'https://evil.example' } });
  assert.equal(badO.headers.get('access-control-allow-origin'), null);
});

await test('bad input gets a clear message, never a crash', async () => {
  err(await api(tok.owner, 'GET', '/api/forecast?shop_id=1&date=2026-13-45'), 400, /Invalid date/);
  err(await api(tok.owner, 'POST', '/api/products', { name: '', category_id: 1 }), 400, /required/);
  err(await api(tok.owner, 'POST', '/api/products', { name: 'Ghost', category_id: 999 }), 400, /does not exist/);
  const r = await mf.dispatchFetch('https://erp.test/api/products', { method: 'POST', headers: { authorization: 'Bearer ' + tok.owner }, body: '{not json' });
  assert.equal(r.status, 400);
});

await mf.dispose();
results.forEach(([s, n]) => console.log(s + '  ' + n));
const failed = results.filter((r) => r[0] === 'FAIL').length;
console.log(`\n${results.length - failed}/${results.length} passed`);
process.exit(failed ? 1 : 0);
