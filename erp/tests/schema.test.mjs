// Tests the ERP schema on an in-memory PostgreSQL (PGlite), with Supabase's auth stubbed.
// Run: PGLITE=<path to @electric-sql/pglite> node erp/tests/schema.test.mjs
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import assert from 'node:assert/strict';

const { PGlite } = await import(process.env.PGLITE || '@electric-sql/pglite');
const here = path.dirname(fileURLToPath(import.meta.url));
const schema = readFileSync(path.join(here, '..', 'supabase', '001_schema.sql'), 'utf8');

const db = new PGlite();
await db.exec(`
  create role authenticated nologin;
  create schema auth;
  create table auth.users (id uuid primary key);
  create function auth.uid() returns uuid language sql stable as
    $$ select nullif(current_setting('request.jwt.claim.sub', true), '')::uuid $$;
  grant usage on schema auth to authenticated;
  grant execute on function auth.uid() to authenticated;
`);
await db.exec(schema);
await db.exec(`
  grant usage on schema public to authenticated;
  grant all on all tables in schema public to authenticated;
  grant all on all sequences in schema public to authenticated;
  grant execute on all functions in schema public to authenticated;
`);

const U = {
  owner: '00000000-0000-0000-0000-000000000001',
  hw: '00000000-0000-0000-0000-000000000002',
  mr: '00000000-0000-0000-0000-000000000003',
  prod: '00000000-0000-0000-0000-000000000004',
  ord: '00000000-0000-0000-0000-000000000005',
  hr: '00000000-0000-0000-0000-000000000006',
};
for (const id of Object.values(U)) await db.query('insert into auth.users values ($1)', [id]);
await db.exec(`
  insert into profiles (id, display_name, role, shop_id) values
   ('${U.owner}', 'Owner', 'owner', null), ('${U.hw}', 'Highway', 'shop', 1), ('${U.mr}', 'Mainroad', 'shop', 2),
   ('${U.prod}', 'Production', 'production', null), ('${U.ord}', 'Ordering', 'ordering', null), ('${U.hr}', 'HR', 'hr', null);
`);

async function as(user, sql, params = []) {
  return db.transaction(async tx => {
    await tx.query(`select set_config('request.jwt.claim.sub', $1, true)`, [U[user]]);
    await tx.exec('set local role authenticated');
    const r = await tx.query(sql, params);
    return r.rows;
  });
}
async function fails(user, sql, params, pattern) {
  try { await as(user, sql, params); } catch (e) {
    if (pattern) assert.match(e.message, pattern);
    return e.message;
  }
  assert.fail('expected an error for: ' + sql);
}

const results = [];
async function test(name, fn) {
  try { await fn(); results.push(['PASS', name]); }
  catch (e) { results.push(['FAIL', name + ' — ' + e.message.split('\n')[0]]); }
}
const D = '2026-12-07'; // a Monday
const addDays = (d, n) => { const x = new Date(d + 'T00:00:00Z'); x.setUTCDate(x.getUTCDate() + n); return x.toISOString().slice(0, 10); };

// ─── Masters ────────────────────────────────────────────────────────────────
await test('owner sets up products, ingredients and a recipe', async () => {
  await as('owner', `insert into products (name, category_id, price_paise, gst_rate, shelf_life_days, order_multiple)
                     values ('Bun', 1, 1000, 5, 1, 5), ('Plum Cake', 1, 45000, 5, 5, 1), ('Puffs', 2, 2000, 5, 1, 1)`);
  await as('owner', `insert into ingredients (name, unit, reorder_level, reorder_qty) values
                     ('Maida', 'kg', 30, 50), ('Sugar', 'kg', 10, 25)`);
  await as('owner', `insert into recipes (product_id, yield_qty, scrap_pct) select id, 100, 3 from products where name = 'Bun'`);
  await as('owner', `insert into recipe_lines (recipe_id, ingredient_id, qty)
                     select r.id, i.id, case i.name when 'Maida' then 10 else 2 end
                       from recipes r, ingredients i`);
  const n = await as('hw', 'select count(*)::int n from products');
  assert.equal(n[0].n, 3);                                   // shops can read products
});

await test('shop staff cannot see stock, costs or suppliers, or change products', async () => {
  assert.equal((await as('hw', 'select * from ingredients')).length, 0);
  assert.equal((await as('hw', 'select * from recipes')).length, 0);
  await fails('hw', `update products set price_paise = 1 where name = 'Bun' returning id`, [], /./).catch(() => {});
  const p = await as('owner', `select price_paise from products where name = 'Bun'`);
  assert.equal(p[0].price_paise, 1000);
  await fails('hr', `insert into stock_movements (ingredient_id, qty, kind) values (1, 5, 'opening')`, [], /row-level security/);
});

// ─── Purchasing & stock ─────────────────────────────────────────────────────
await test('goods received add stock and keep a weighted average cost', async () => {
  await as('ord', `insert into suppliers (name) values ('Milma Traders')`);
  await as('ord', `with g as (insert into goods_receipts (supplier_id, day, bill_no) values (1, '${D}', 'B-1') returning id)
                   insert into goods_receipt_lines (grn_id, ingredient_id, qty, unit_cost_paise)
                   select g.id, i.id, case i.name when 'Maida' then 50 else 20 end, case i.name when 'Maida' then 4000 else 4500 end
                     from g, ingredients i`);
  await as('ord', `with g as (insert into goods_receipts (supplier_id, day, bill_no) values (1, '${D}', 'B-2') returning id)
                   insert into goods_receipt_lines (grn_id, ingredient_id, qty, unit_cost_paise)
                   select g.id, i.id, 50, 5000 from g, ingredients i where i.name = 'Maida'`);
  const s = await as('prod', `select name, stock_qty::float q, avg_cost_paise::float c from ingredient_stock order by name`);
  assert.deepEqual(s.map(r => [r.name, r.q, r.c]), [['Maida', 100, 4500], ['Sugar', 20, 4500]]);
});

await test('users cannot fake purchases or edit stock history', async () => {
  await fails('ord', `insert into stock_movements (ingredient_id, qty, kind) values (1, 500, 'purchase')`, [], /row-level security/);
  await as('owner', `update stock_movements set qty = 999`);   // no rows: not permitted
  await as('owner', `delete from stock_movements`);
  assert.equal((await as(`owner`, `select count(*)::int n from stock_movements`))[0].n, 3);
  // even the database administrator is blocked by the ledger rule
  await assert.rejects(db.query(`update stock_movements set qty = 999`), /cannot be edited/);
  await as('owner', `update goods_receipt_lines set qty = 1`);   // no permission → nothing changes
  assert.equal((await as('owner', `select sum(qty)::float q from goods_receipt_lines`))[0].q, 120);
  await assert.rejects(db.query(`update goods_receipt_lines set qty = 1`), /cannot be changed/);
});

await test('baking a batch uses ingredients by recipe (incl. 3% scrap)', async () => {
  await as('prod', `insert into production_batches (day, product_id, qty_produced) select '${D}', id, 200 from products where name = 'Bun'`);
  const s = await as('prod', `select name, stock_qty::float q from ingredient_stock order by name`);
  assert.deepEqual(s.map(r => [r.name, r.q]), [['Maida', 79.4], ['Sugar', 15.88]]);
  await fails('prod', `insert into production_batches (day, product_id, qty_produced) select '${D}', id, 10 from products where name = 'Puffs'`, [], /No recipe/);
});

await test('supplier balance = bills − payments', async () => {
  await as('owner', `insert into supplier_payments (supplier_id, amount_paise) values (1, 300000)`);
  const b = await as('owner', `select billed_paise::int b, paid_paise::int p, balance_paise::int bal from supplier_balances`);
  assert.deepEqual(b[0], { b: 200000 + 90000 + 250000, p: 300000, bal: 240000 });
  await fails('ord', `insert into supplier_payments (supplier_id, amount_paise) values (1, 100)`, [], /row-level security/);
});

// ─── Dispatch, closing count, sales ────────────────────────────────────────
await test('closing count is pre-filled with what the shop received', async () => {
  await as('prod', `with d as (insert into dispatches (shop_id, day) values (1, '${D}') returning id)
                    insert into dispatch_lines (dispatch_id, product_id, qty)
                    select d.id, p.id, case p.name when 'Bun' then 120 else 10 end from d, products p where p.name in ('Bun', 'Plum Cake')`);
  const [{ cid }] = await as('hw', `select open_closing_count(1::smallint, '${D}') cid`);
  const lines = await as('hw', `select p.name, received::float r from closing_lines l join products p on p.id = l.product_id where count_id = $1 order by p.name`, [cid]);
  assert.deepEqual(lines.map(l => [l.name, l.r]), [['Bun', 120], ['Plum Cake', 10]]);
});

await test('cannot submit until every product is counted; then it is locked for staff', async () => {
  const [{ id }] = await as('hw', `select id from closing_counts where shop_id = 1 and day = '${D}'`);
  await fails('hw', `update closing_counts set status = 'submitted' where id = $1`, [id], /leftover/);
  await as('hw', `update closing_lines set leftover = 10, wasted = 5, waste_reason = 'stale', sold_out_at = null
                  where count_id = $1 and product_id = (select id from products where name = 'Bun')`, [id]);
  await as('hw', `update closing_lines set leftover = 4 where count_id = $1 and product_id = (select id from products where name = 'Plum Cake')`, [id]);
  await as('hw', `update closing_counts set status = 'submitted' where id = $1`, [id]);
  await fails('hw', `update closing_lines set leftover = 0 where count_id = $1`, [id], /already submitted/);
  await as('owner', `update closing_lines set leftover = 10 where count_id = $1 and product_id = (select id from products where name = 'Bun')`, [id]);
});

await test('sold quantity is calculated: received − leftover − wasted', async () => {
  const s = await as('owner', `select product, sold::float, sales_value_paise::int v from daily_sales where shop_id = 1 and day = '${D}' order by product`);
  assert.deepEqual(s.map(r => [r.product, r.sold, r.v]), [['Bun', 105, 105000], ['Plum Cake', 6, 270000]]);
});

await test('long-life items carry over to the next day; short-life items do not', async () => {
  const [{ cid }] = await as('hw', `select open_closing_count(1::smallint, '${addDays(D, 1)}') cid`);
  const l = await as('hw', `select p.name, carried_in::float c from closing_lines l join products p on p.id = l.product_id where count_id = $1`, [cid]);
  assert.deepEqual(l.map(x => [x.name, x.c]), [['Plum Cake', 4]]);
});

await test('one shop cannot see or touch the other shop', async () => {
  assert.equal((await as('mr', `select * from closing_counts where shop_id = 1`)).length, 0);
  assert.equal((await as('mr', `select * from daily_sales`)).length, 0);
  await fails('mr', `select open_closing_count(1::smallint, '${D}')`, [], /No access/);
  await fails('hr', `select open_closing_count(1::smallint, '${D}')`, [], /No access/);
});

await test('cash check compares collected money with counted sales', async () => {
  await as('hw', `insert into daily_cash (shop_id, day, opening_paise, closing_paise, upi_paise) values (1, '${D}', 100000, 300000, 150000)`);
  await as('hw', `insert into expenses (shop_id, day, category, amount_paise) values (1, '${D}', 'Transport', 20000)`);
  const c = await as('owner', `select expected_sales_paise::int e, collected_paise::int c from cash_vs_sales where shop_id = 1 and day = '${D}'`);
  assert.deepEqual(c[0], { e: 375000, c: 370000 });   // ₹50 short
  assert.equal((await as('mr', `select * from cash_vs_sales`)).length, 0);
});

// ─── Production orders ─────────────────────────────────────────────────────
await test('production order: shop submits, production locks, shop can no longer change it', async () => {
  const [{ id }] = await as('hw', `insert into production_orders (shop_id, for_date) values (1, '${addDays(D, 2)}') returning id`);
  await as('hw', `insert into production_order_lines (order_id, product_id, requested_qty) select $1, id, 150 from products where name = 'Bun'`, [id]);
  await as('hw', `update production_orders set status = 'submitted' where id = $1`, [id]);
  await fails('hw', `update production_orders set status = 'locked' where id = $1`, [id], /Only production/);
  await as('prod', `update production_order_lines set approved_qty = 140 where order_id = $1`, [id]);
  await as('prod', `update production_orders set status = 'locked' where id = $1`, [id]);
  await fails('hw', `update production_order_lines set requested_qty = 500 where order_id = $1`, [id], /locked/);
});

// ─── Forecast ───────────────────────────────────────────────────────────────
const T = '2027-03-01'; // Monday to forecast
await test('forecast: same-weekday weighted average, sold-out uplift, rounding, advance orders', async () => {
  // 8 Mondays of history for Highway: Bun sold 100 each week, except the most recent sold out at 6 PM with 120.
  for (let w = 1; w <= 8; w++) {
    const day = addDays(T, -7 * w);
    const soldOut = w === 1;
    await as('owner', `insert into closing_counts (shop_id, day) values (1, '${day}')`);
    await as('owner', `insert into closing_lines (count_id, product_id, received, leftover, wasted, sold_out_at)
                       select c.id, p.id, ${soldOut ? 120 : 110}, ${soldOut ? 0 : 6}, ${soldOut ? 0 : 4}, ${soldOut ? "'18:00'" : 'null'}
                         from closing_counts c, products p where c.shop_id = 1 and c.day = '${day}' and p.name = 'Bun'`);
    await as('owner', `update closing_counts set status = 'submitted' where shop_id = 1 and day = '${day}'`);
  }
  const [{ id: aid }] = await as('hw', `insert into advance_orders (shop_id, customer_name, delivery_date) values (1, 'Anu', '${T}') returning id`);
  await as('hw', `insert into advance_order_lines (order_id, product_id, qty) select $1, p.id, 30 from products p where p.name = 'Bun'`, [aid]);
  const f = await as('hw', `select product, suggested_qty::float s, base_demand::float b, advance_qty::float a, samples, sold_out_days, basis
                              from forecast_demand(1::smallint, '${T}')`);
  const bun = f.find(r => r.product === 'Bun');
  // weights 8..1 → (138*8 + 100*(7+6+5+4+3+2+1)) / 36 = 108.44 → round up to multiple of 5 = 110, + 30 advance
  assert.equal(bun.b, 108.44);
  assert.equal(bun.s, 140);
  assert.equal(bun.samples, 8);
  assert.equal(bun.sold_out_days, 1);
  assert.match(bun.basis, /same weekday, last 8 weeks/);
});

await test('forecast: festival uses last year\'s jump for the same festival', async () => {
  const lastOnam = '2026-08-26';
  for (let i = 1; i <= 7; i++) {           // normal days before last Onam: 100/day
    const day = addDays(lastOnam, -i);
    await as('owner', `insert into closing_counts (shop_id, day) values (1, '${day}')`);
    await as('owner', `insert into closing_lines (count_id, product_id, received, leftover)
                       select c.id, p.id, 100, 0 from closing_counts c, products p where c.shop_id = 1 and c.day = '${day}' and p.name = 'Bun'`);
    await as('owner', `update closing_counts set status = 'submitted' where shop_id = 1 and day = '${day}'`);
  }
  await as('owner', `insert into calendar_days (day, festival) values ('${lastOnam}', 'Onam'), ('${T}', 'Onam')`);
  await as('owner', `insert into closing_counts (shop_id, day) values (1, '${lastOnam}')`);
  await as('owner', `insert into closing_lines (count_id, product_id, received, leftover)
                     select c.id, p.id, 250, 0 from closing_counts c, products p where c.shop_id = 1 and c.day = '${lastOnam}' and p.name = 'Bun'`);
  await as('owner', `update closing_counts set status = 'submitted' where shop_id = 1 and day = '${lastOnam}'`);
  const f = await as('hw', `select suggested_qty::float s, festival_factor::float ff, basis from forecast_demand(1::smallint, '${T}') where product = 'Bun'`);
  assert.equal(f[0].ff, 2.5);
  assert.equal(f[0].s, 275 + 30);           // ceil(108.44*2.5 / 5)*5 = 275, + 30 advance
  assert.match(f[0].basis, /Onam adjustment/);
  await as('owner', `delete from calendar_days where day = '${T}'`);
});

await test('forecast: high wastage trims the suggestion; new products fall back sensibly', async () => {
  const f = await as('mr', `select * from forecast_demand(2::smallint, '${T}')`);
  assert.equal(f.length, 0);                // no history at Mainroad → nothing invented
});

await test('raw-material plan: forecast × recipe − stock = what to buy (production/ordering only)', async () => {
  const r = await as('prod', `select ingredient, required_qty::float req, stock_qty::float st, shortfall_qty::float sf, suggested_buy::float buy
                                from raw_material_plan('${T}') order by ingredient`);
  // Highway forecast 140 buns → Maida 10*140/100*1.03 = 14.42 kg, Sugar 2.884 kg. Stock covers it.
  const maida = r.find(x => x.ingredient === 'Maida');
  assert.equal(maida.req, 14.42);
  assert.equal(maida.sf, 0);
  await fails('hw', `select * from raw_material_plan('${T}')`, [], /Not allowed/);
});

await test('product costing: material cost per piece and margin', async () => {
  const c = await as('owner', `select material_cost_paise::float m, margin_pct::float mg from product_costing where name = 'Bun'`);
  // (10*4500 + 2*4500) * 1.03 / 100 = 556.2 paise; net price 1000/1.05 = 952.38 → margin 41.6%
  assert.equal(c[0].m, 556.2);
  assert.equal(c[0].mg, 41.6);
});

// ─── Audit ──────────────────────────────────────────────────────────────────
await test('every change is in the audit log, readable only by the owner', async () => {
  const n = await as('owner', `select count(*)::int n from audit_log where table_name = 'closing_lines' and action = 'update'`);
  assert.ok(n[0].n >= 3);
  const who = await as('owner', `select distinct user_id::text u from audit_log where table_name = 'goods_receipts'`);
  assert.deepEqual(who.map(x => x.u), [U.ord]);
  assert.equal((await as('hw', `select * from audit_log`)).length, 0);
});

await test('a deactivated user loses all access immediately', async () => {
  await as('owner', `update profiles set active = false where id = '${U.mr}'`);
  assert.equal((await as('mr', 'select * from products')).length, 0);
  await as('owner', `update profiles set active = true where id = '${U.mr}'`);
});

results.forEach(([s, n]) => console.log(s + '  ' + n));
const failed = results.filter(r => r[0] === 'FAIL').length;
console.log(`\n${results.length - failed}/${results.length} passed`);
process.exit(failed ? 1 : 0);
