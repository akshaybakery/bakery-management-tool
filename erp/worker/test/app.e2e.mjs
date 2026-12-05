// Browser test: the real ERP app (erp/app) in Chrome, talking to the real Worker + D1 on Cloudflare's local runtime.
// Run: node test/app.e2e.mjs   (MINIFLARE / PLAYWRIGHT / CHROME_PATH env vars to override locations)
import http from 'node:http';
import { readFileSync, existsSync, createReadStream } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import assert from 'node:assert/strict';

const { Miniflare } = await import(process.env.MINIFLARE || 'miniflare');
const { chromium } = await import(process.env.PLAYWRIGHT || 'playwright');
const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const appDir = path.join(root, '..', 'app');
const repoRoot = path.join(root, '..', '..');

// Static server for the app (config.js points at the local Worker).
let apiBase = '';
const server = http.createServer((req, res) => {
  let p = decodeURIComponent(req.url.split('?')[0]);
  if (p === '/erp/app/config.js') { res.writeHead(200, { 'content-type': 'text/javascript' }); return res.end(`window.ERP_CONFIG={apiBase:${JSON.stringify(apiBase)}};`); }
  if (p.endsWith('/')) p += 'index.html';
  const f = path.join(repoRoot, p);
  if (!f.startsWith(repoRoot) || !existsSync(f)) { res.writeHead(404); return res.end(); }
  const type = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.json': 'application/json', '.png': 'image/png' }[path.extname(f)] || 'application/octet-stream';
  res.writeHead(200, { 'content-type': type }); createReadStream(f).pipe(res);
});
await new Promise((r) => server.listen(0, '127.0.0.1', r));
const appOrigin = `http://127.0.0.1:${server.address().port}`;

const mf = new Miniflare({
  modules: true, modulesRules: [{ type: 'ESModule', include: ['**/*.js'] }],
  scriptPath: path.join(root, 'src', 'index.js'), modulesRoot: path.join(root, 'src'),
  compatibilityDate: '2026-08-01', d1Databases: ['DB'], host: '127.0.0.1', port: 0,
  bindings: { SETUP_KEY: 'setup-secret-123', EXPORT_KEY: 'x', ALLOWED_ORIGINS: appOrigin },
});
apiBase = String(await mf.ready).replace(/\/$/, '');
const db = await mf.getD1Database('DB');
const sql = readFileSync(path.join(root, 'migrations', '0001_schema.sql'), 'utf8');
const stmts = []; let cur = []; let trig = false;
for (const raw of sql.split('\n')) {
  const line = raw.replace(/--.*$/, ''); if (!line.trim()) continue;
  if (/^\s*CREATE TRIGGER/i.test(line)) trig = true;
  cur.push(line);
  if (trig ? /\bEND;\s*$/i.test(line) : /;\s*$/.test(line)) { stmts.push(cur.join('\n')); cur = []; trig = false; }
}
await db.batch(stmts.map((s) => db.prepare(s)));

const browser = await chromium.launch({ executablePath: process.env.CHROME_PATH || '/usr/bin/google-chrome', args: ['--no-sandbox'] });
const APP = appOrigin + '/erp/app/';
const errors = [];
const istToday = () => new Date(Date.now() + 5.5 * 3600e3).toISOString().slice(0, 10);
const addDays = (d, n) => { const x = new Date(d + 'T00:00:00Z'); x.setUTCDate(x.getUTCDate() + n); return x.toISOString().slice(0, 10); };

async function newPhone(label) {
  const ctx = await browser.newContext({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true });
  const page = await ctx.newPage();
  page.on('pageerror', (e) => errors.push(`${label}: ${e.message}`));
  page.on('dialog', (d) => d.accept(d.type() === 'prompt' ? 'Reset#Pass2026' : undefined));
  return { ctx, page };
}
async function login(page, u, p) {
  await page.goto(APP);
  await page.fill('#u', u); await page.fill('#p', p); await page.click('#loginBtn');
  await page.waitForSelector('#main');
  await page.waitForFunction(() => !document.querySelector('#main .spinner'), null, { timeout: 8000 });
}
async function gotoRoute(page, hash) {
  await page.evaluate((h) => { location.hash = h; }, hash);
  await page.waitForTimeout(150);
  await page.waitForFunction(() => document.querySelector('#main') && !document.querySelector('#main .spinner'), null, { timeout: 8000 });
}
const expectToast = async (page, re) => {
  await page.locator('.toast', { hasText: re }).first().waitFor({ timeout: 8000 });
  await page.evaluate(() => document.querySelectorAll('.toast').forEach((t) => t.remove()));
};

const shot = async (page, name) => { if (process.env.SHOTS) await page.screenshot({ path: path.join(process.env.SHOTS, name + '.png'), fullPage: false }); };
const results = [];
async function step(name, fn) {
  try { await fn(); results.push(['PASS', name]); }
  catch (e) { console.error('  FAILED:', String(e.message).split('\n').slice(0,3).join(' | ')); results.push(['FAIL', name + ' — ' + String(e.message).split('\n')[0]]); }
}

const owner = await newPhone('owner');
const T1 = addDays(istToday(), 1);

await step('first run: setup screen creates the owner, then login works', async () => {
  const { page } = owner;
  await page.goto(APP);
  await page.waitForSelector('text=First-time setup');
  await page.fill('input[name=key]', 'setup-secret-123');
  await page.fill('input[name=password]', 'Owner#2026x');
  await page.click('text=Create owner login');
  await page.waitForSelector('#u');
  await login(page, 'owner', 'Owner#2026x');
  assert.ok(await page.isVisible('text=Last 7 days'));
});

await step('owner adds products, an ingredient, a supplier and a recipe', async () => {
  const { page } = owner;
  await gotoRoute(page, '#/products');
  for (const [name, price, keeps, mult] of [['Bun', '10', '1', '5'], ['Plum Cake', '450', '5', '1']]) {
    await page.fill('input[name=name]', name); await page.fill('input[name=price]', price);
    await page.fill('input[name=shelf_life_days]', keeps); await page.fill('input[name=order_multiple]', mult);
    await page.click('text=Save product'); await expectToast(page, /✓/);
    await page.waitForFunction((n) => document.body.innerText.includes(n), name);
  }
  await gotoRoute(page, '#/suppliers');
  await page.fill('#if input[name=name]', 'Maida'); await page.fill('#if input[name=reorder_level]', '30'); await page.fill('#if input[name=reorder_qty]', '50');
  await page.click('text=Save ingredient'); await expectToast(page, /✓/);
  await page.waitForSelector('#sf');
  await page.fill('#sf input[name=name]', 'Milma Traders'); await page.click('text=Save supplier'); await expectToast(page, /✓/);
  await gotoRoute(page, '#/recipes');
  await page.selectOption('#rp', { label: 'Bun' });
  await page.waitForSelector('[data-g=yield_qty]');
  await page.fill('[data-g=yield_qty]', '100');
  await page.selectOption('[data-f=ingredient_id]', { label: 'Maida (kg)' });
  await page.fill('[data-f=qty]', '10');
  await page.click('#saveBtn'); await expectToast(page, /Recipe saved/);
});

await step('owner creates staff logins (shop + production)', async () => {
  const { page } = owner;
  await gotoRoute(page, '#/users');
  for (const [name, user, roleV] of [['Highway counter', 'highway', 'shop'], ['Central unit', 'production', 'production']]) {
    await page.fill('input[name=display_name]', name); await page.fill('input[name=username]', user);
    await page.selectOption('#ur', roleV);
    await page.fill('input[name=password]', 'Strong#' + user + '9');
    await page.click('text=Create login'); await expectToast(page, /✓/);
    await page.waitForFunction((u) => document.body.innerText.includes(u), user);
  }
});

const prod = await newPhone('production');
await step('production: goods received → stock; dispatch 100 buns + 10 plum cakes to Highway', async () => {
  const { page } = prod;
  await login(page, 'production', 'Strong#production9');
  await gotoRoute(page, '#/grn');
  await page.selectOption('[data-g=supplier_id]', { label: 'Milma Traders' });
  await page.selectOption('[data-f=ingredient_id]', { label: 'Maida (kg)' });
  await page.fill('[data-f=qty]', '50'); await page.fill('[data-f=rate]', '40');
  await page.click('#saveBtn'); await expectToast(page, /Bill saved: ₹2,000/);
  await gotoRoute(page, '#/stock');
  assert.ok((await page.textContent('#main')).includes('50 kg'));
  await gotoRoute(page, '#/dispatch');
  await page.click('#addLine');
  await page.selectOption('#dl [data-i="0"][data-f=product_id]', { label: 'Bun' });
  await page.fill('#dl [data-i="0"][data-f=qty]', '100');
  await page.click('#addLine');
  await page.selectOption('#dl [data-i="1"][data-f=product_id]', { label: 'Plum Cake' });
  await page.fill('#dl [data-i="1"][data-f=qty]', '10');
  await page.click('#sendBtn'); await expectToast(page, /Dispatch recorded/);
});

const shop = await newPhone('highway');
await step('shop: lands on closing count, pre-filled with what was received', async () => {
  const { page } = shop;
  await login(page, 'highway', 'Strong#highway9');
  await page.waitForSelector('.line[data-pid]');
  const txt = await page.textContent('#lines');
  assert.match(txt, /Bun[\s\S]*100 received/);
  assert.match(txt, /Plum Cake[\s\S]*10 received/);
});

await step('shop: typing updates "sold" live without losing the keyboard; refresh keeps the typed counts', async () => {
  const { page } = shop;
  const bun = page.locator('.line', { hasText: 'Bun' });
  await bun.locator('[data-f=leftover]').click();
  await page.keyboard.type('12');
  assert.equal(await page.evaluate(() => document.activeElement?.dataset.f), 'leftover');   // focus kept while typing
  assert.equal((await bun.locator('[data-sold]').textContent()).trim(), '88');
  await shot(page, '1-closing-count');
  await page.reload();
  await page.waitForSelector('.line[data-pid]');
  assert.equal(await page.locator('.line', { hasText: 'Bun' }).locator('[data-f=leftover]').inputValue(), '12');
});

await step('shop: wastage needs a reason; cannot submit until every product is counted; then submit', async () => {
  const { page } = shop;
  const bun = page.locator('.line', { hasText: 'Bun' });
  await bun.locator('[data-f=wasted]').fill('2');
  await bun.locator('[data-f=wasted]').blur();
  await page.waitForSelector('.line select[data-f=waste_reason]');
  await page.click('#submitBtn');
  await expectToast(page, /missing/);
  await page.waitForTimeout(400);
  await page.locator('.line', { hasText: 'Plum Cake' }).locator('[data-f=leftover]').fill('4');
  await page.locator('.line', { hasText: 'Bun' }).locator('select[data-f=waste_reason]').selectOption('stale');
  await page.locator('.line', { hasText: 'Plum Cake' }).locator('[data-f=soldout]').check();
  await page.click('#submitBtn');
  await page.waitForSelector('text=Submitted ✓', { timeout: 8000 });
  assert.ok(!(await page.$('#saveBtn')) && !(await page.$('#submitBtn')), 'edit buttons still shown after submit'); // locked for shop staff
  assert.ok(await page.locator('.line [data-f=leftover]').first().isDisabled());
});

await step('shop: tomorrow\'s order with suggestions, sent to production', async () => {
  const { page } = shop;
  await gotoRoute(page, '#/order');
  await shot(page, '2-order-for-tomorrow');
  await page.fill('input[data-pid]:not([disabled]) >> nth=0', '80');
  await page.click('#submitBtn');
  await expectToast(page, /Sent to production/);
  await page.waitForSelector('text=submitted');
});

await step('production: plan shows the order; approve & lock', async () => {
  const { page } = prod;
  await gotoRoute(page, `#/plan?day=${T1}`);
  await page.waitForSelector('[data-order]');
  await shot(page, '3-production-plan');
  await page.fill('[data-order] input[data-pid] >> nth=0', '75');
  await page.click('[data-order] [data-act=lock]');
  await expectToast(page, /locked/);
  await page.waitForSelector('text=locked');
});

await step('shop: cash with note counting; offline save is queued and sent when back online', async () => {
  const { page, ctx } = shop;
  await gotoRoute(page, '#/cash');
  await page.fill('[data-f=opening]', '1000');
  await page.fill('[data-n="500"]', '4');
  await page.fill('[data-n="100"]', '3');
  assert.equal(await page.textContent('#closeTot'), '₹2,300');
  await page.fill('[data-f=upi]', '200');
  await ctx.setOffline(true);
  await page.click('#saveCash');
  await expectToast(page, /saved on this phone/);
  await page.waitForSelector('#outboxBadge .badge');
  await ctx.setOffline(false);
  await page.evaluate(() => window.dispatchEvent(new Event('online')));
  await page.waitForFunction(() => !document.querySelector('#outboxBadge .badge'), null, { timeout: 8000 });
  const row = await db.prepare('SELECT * FROM daily_cash WHERE shop_id = 1').first();
  assert.equal(row.closing_paise, 230000);
  assert.equal(row.upi_paise, 20000);
});

await step('owner: reports show counted sales and the cash check', async () => {
  const { page } = owner;
  await gotoRoute(page, '#/reports');
  const txt = await page.textContent('#main');
  assert.match(txt, /Bun\s*86/);              // 100 − 12 − 2
  assert.match(txt, /₹3,560/);                // 86 × ₹10 + 6 × ₹450 = ₹3,560
  assert.match(txt, /Cash check/);
  await shot(page, '4-owner-reports');
});

await step('every screen opens without errors for every role', async () => {
  const routes = {
    owner: ['home', 'closing', 'order', 'advance', 'cash', 'plan', 'dispatch', 'batches', 'recipes', 'stock', 'buylist', 'grn', 'po', 'suppliers', 'reports', 'products', 'calendar', 'users', 'audit', 'account'],
    production: ['home', 'advance', 'plan', 'dispatch', 'batches', 'recipes', 'stock', 'buylist', 'grn', 'account'],
    highway: ['home', 'closing', 'order', 'advance', 'cash', 'reports', 'account'],
  };
  const pages = { owner: owner.page, production: prod.page, highway: shop.page };
  for (const [who, list] of Object.entries(routes)) {
    for (const r of list) {
      await gotoRoute(pages[who], '#/' + r);
      const bad = await pages[who].$('#main .banner.err');
      if (bad && !(await bad.textContent()).includes('recount')) throw new Error(`${who} /${r}: ${await bad.textContent()}`);
    }
  }
  // a shop user cannot open owner screens (sent home instead)
  await gotoRoute(shop.page, '#/users');
  assert.ok(!(await shop.page.textContent('h1')).includes('Users'));
});

await step('customer order flows into tomorrow\'s suggestion', async () => {
  const { page } = shop;
  await gotoRoute(page, '#/advance');
  await page.click('summary');
  await page.fill('[data-g=customer_name]', 'Anu');
  await page.fill('[data-g=delivery_date]', addDays(istToday(), 2));
  await page.selectOption('[data-f=product_id]', { label: 'Bun' });
  await page.fill('[data-f=qty]', '30');
  await page.click('#saveBtn'); await expectToast(page, /Customer order saved/);
  await gotoRoute(page, `#/order?day=${addDays(istToday(), 2)}`);
  assert.match(await page.textContent('#main'), /\+30 customer/);
});

await step('logging out ends the session on the server too', async () => {
  const { page } = prod;
  const token = await page.evaluate(() => JSON.parse(localStorage.getItem('erp_session')).token);
  await gotoRoute(page, '#/account');
  await page.click('#logout');
  await page.waitForSelector('#u');
  const r = await fetch(apiBase + '/api/me', { headers: { authorization: 'Bearer ' + token } });
  assert.equal(r.status, 401);
});

await step('no JavaScript errors anywhere', async () => { if (errors.length) throw new Error(errors.slice(0, 5).join(' || ')); });

await browser.close(); await mf.dispose(); server.close();
results.forEach(([s, n]) => console.log(s + '  ' + n));
const failed = results.filter((r) => r[0] === 'FAIL').length;
console.log(`\n${results.length - failed}/${results.length} passed`);
process.exit(failed ? 1 : 0);
