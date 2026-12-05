/*
 * Browser test: the real index.html in Chrome, talking to the simulated Apps Script backend.
 * Run: TZ=Asia/Kolkata node tests/e2e.test.js
 * Needs Playwright and Chrome (PLAYWRIGHT_PATH / CHROME_PATH env vars to override).
 */
'use strict';
const http = require('http');
const fs = require('fs');
const path = require('path');
const assert = require('assert');
const { chromium } = require(process.env.PLAYWRIGHT_PATH || 'playwright');
const { makeEnv, seedLegacyConfig, login } = require('./backend.test.js');

const ROOT = path.join(__dirname, '..');
const env = makeEnv({ code: path.join(ROOT, 'Code.gs') });
seedLegacyConfig(env);
const hr = login(env, 'hr', '1234');
env.call('save', { token: hr }, { id: 'loc0', type: 'shopLocation', shop: 0, lat: 12.0365, lng: 75.3605, radiusMeters: 200 });
env.call('save', { token: hr }, { id: 'emp1', type: 'employee', shop: 0, name: 'Ravi', status: 'active' });

const server = http.createServer((req, res) => {
  const f = path.join(ROOT, decodeURIComponent(req.url.split('?')[0]).replace(/^\/$/, '/index.html'));
  if (!f.startsWith(ROOT) || !fs.existsSync(f)) { res.writeHead(404); return res.end(); }
  const type = f.endsWith('.html') ? 'text/html' : f.endsWith('.js') ? 'text/javascript' : f.endsWith('.json') ? 'application/json' : 'image/png';
  res.writeHead(200, { 'Content-Type': type }); fs.createReadStream(f).pipe(res);
});

const results = [];
async function step(name, fn) {
  try { await fn(); results.push(['PASS', name]); }
  catch (e) { results.push(['FAIL', name + ' — ' + (e && e.message ? e.message.split('\n')[0] : e)]); }
}

(async () => {
  await new Promise(r => server.listen(0, r));
  const base = 'http://127.0.0.1:' + server.address().port + '/';
  const browser = await chromium.launch({ executablePath: process.env.CHROME_PATH || '/usr/bin/google-chrome', args: ['--no-sandbox'] });
  const context = await browser.newContext({ serviceWorkers: 'block' });
  let apiCalls = 0;
  await context.route(/script\.google\.com/, async route => {
    apiCalls++;
    const req = route.request();
    const url = new URL(req.url());
    const parameter = Object.fromEntries(url.searchParams.entries());
    const e = { parameter };
    const body = req.postData();
    if (body) e.postData = { contents: body };
    const out = env.ctx.handleRequest(e);
    await route.fulfill({ status: 200, contentType: 'application/json', body: out.text, headers: { 'Access-Control-Allow-Origin': '*' } });
  });
  const page = await context.newPage();
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  const settle = () => page.waitForTimeout(700);

  await page.goto(base);
  await settle();

  await step('staff can log in with existing PIN', async () => {
    await page.selectOption('#branchSelect', 'highway');
    await page.fill('#pinInp', '1234');
    await page.click('#pinOk');
    await page.waitForSelector('[data-tab="1"]', { timeout: 5000 });
    await settle();
    await page.click('[data-tab="1"]'); // shop staff: "Daily Entry" tab
    await page.waitForSelector('#upiInp', { timeout: 5000 });
  });

  await step('typed (unsaved) entries survive a page refresh, still logged in', async () => {
    await page.fill('#upiInp', '4321');
    await page.fill('#notesInp', 'Power cut 3-4pm');
    await page.waitForTimeout(1800); // autosave debounce
    await page.reload();
    await page.waitForSelector('#upiInp', { timeout: 5000 });
    await settle();
    assert.strictEqual(await page.inputValue('#upiInp'), '4321');
    assert.strictEqual(await page.inputValue('#notesInp'), 'Power cut 3-4pm');
  });

  await step('restored entries are live in the app state (would be saved)', async () => {
    const st = await page.evaluate(() => ({ upi: S.upi, notes: S.notes, role: S.role }));
    assert.strictEqual(st.upi, 4321);
    assert.strictEqual(st.notes, 'Power cut 3-4pm');
    assert.strictEqual(st.role, 'staff');
  });

  await step('pull-to-refresh / auto-sync does not wipe unsaved typing', async () => {
    await page.fill('#notesInp', 'Power cut 3-5pm');
    await page.evaluate(() => doFetch());
    await page.waitForTimeout(1200);
    assert.strictEqual(await page.inputValue('#notesInp'), 'Power cut 3-5pm');
  });

  await step('login survives backend cache loss + another refresh', async () => {
    env.cache.clear();
    await page.reload();
    await page.waitForSelector('#upiInp', { timeout: 5000 });
    await settle();
    assert.strictEqual(await page.inputValue('#notesInp'), 'Power cut 3-5pm');
  });

  await step('closing the app and reopening it (new tab) keeps the session and entries', async () => {
    const p2 = await context.newPage();
    await p2.goto(base);
    await p2.waitForSelector('#upiInp', { timeout: 5000 });
    await p2.waitForTimeout(700);
    assert.strictEqual(await p2.inputValue('#notesInp'), 'Power cut 3-5pm');
    await p2.close();
  });

  await step('expired server login: back to login screen, entries come back after logging in again', async () => {
    for (const k of Array.from(env.props.keys())) if (k.startsWith('tok:')) env.props.delete(k);
    env.cache.clear();
    await page.reload();
    await page.waitForSelector('#branchSelect', { timeout: 5000 });
    await page.selectOption('#branchSelect', 'highway');
    await page.fill('#pinInp', '1234');
    await page.click('#pinOk');
    await page.waitForSelector('#upiInp', { timeout: 5000 });
    await settle();
    assert.strictEqual(await page.inputValue('#notesInp'), 'Power cut 3-5pm');
    assert.strictEqual(await page.inputValue('#upiInp'), '4321');
  });

  await step('after a successful save, a refresh shows the saved data (no stale draft)', async () => {
    const saved = await page.evaluate(() => new Promise((res, rej) => {
      const entry = { id: gid(), shop: S.shop, date: S.date, upiReceived: S.upi, notes: S.notes, openingCash: S.oc, closingCash: S.cc };
      callApi('save', {}, entry).then(() => res(true), rej);
    }));
    assert.ok(saved);
    await page.waitForTimeout(1800);
    const dirty = await page.evaluate(() => _dirty);
    assert.strictEqual(dirty, false);
    const rows = env.call('getAll', { token: login(env, 'owner', '7736') }).data;
    assert.ok(rows.some(r => r.notes === 'Power cut 3-5pm' && r.upiReceived === 4321));
  });

  await step('logout with discard clears the phone draft and the server login', async () => {
    page.once('dialog', d => d.accept());
    await page.click('#btnLogout');
    await page.waitForSelector('#branchSelect', { timeout: 5000 });
    const left = await page.evaluate(() => Object.keys(localStorage).filter(k => k.startsWith('akb_draft_v1:highway') || k === 'akb_session_v1' || k.startsWith('akb_draft_v1:staff')));
    assert.deepStrictEqual(left, []);
    await page.reload();
    await settle();
    assert.ok(await page.$('#branchSelect'), 'should stay logged out after refresh');
  });

  await step('login-screen clock-in reaches the server and is checked there', async () => {
    const r = await page.evaluate(() => fetch(API + '?action=saveAttendance', { method: 'POST', body: JSON.stringify({ empId: 'emp1', empName: 'X', action: 'clockIn', lat: 12.0366, lng: 75.3606, gpsAccuracy: 10 }) }).then(x => x.json()));
    assert.ok(r.success && r.geoVerified === 'yes', JSON.stringify(r));
  });

  await step('every role can log in and open every tab without errors', async () => {
    const roles = [['btnOwner', null, '7736'], [null, 'highway', '1234'], [null, 'mainroad', '1234'], [null, 'production', '5555'], [null, 'ordering', '1234'], [null, 'hr', '1234']];
    for (const [btn, sel, pin] of roles) {
      const p = await context.newPage();
      p.on('pageerror', e => errors.push((sel || 'owner') + ': ' + e.message));
      await p.goto(base); await p.waitForTimeout(500);
      if (await p.$('#btnLogout')) { p.once('dialog', d => d.accept()); await p.click('#btnLogout'); await p.waitForTimeout(400); }
      if (btn) await p.click('#' + btn); else await p.selectOption('#branchSelect', sel);
      await p.fill('#pinInp', pin); await p.click('#pinOk');
      try { await p.waitForSelector('[data-tab]', { timeout: 5000 }); } catch (e) { await p.screenshot({ path: '/tmp/fail-' + (sel || 'owner') + '.png' }); throw new Error((sel || 'owner') + ': ' + JSON.stringify(await p.evaluate(() => ({ s: S.screen, r: S.role, err: S.pinErr, pr: S.pinRole })))); }
      const n = await p.$$eval('[data-tab]', els => els.length);
      for (let i = 0; i < n; i++) { await p.click('[data-tab="' + i + '"]'); await p.waitForTimeout(150); }
      p.once('dialog', d => d.accept()); await p.click('#btnLogout'); await p.waitForTimeout(300);
      await p.close();
    }
  });

  await step('no JavaScript errors on the page', async () => {
    assert.deepStrictEqual(errors, []);
  });

  await browser.close();
  server.close();
  results.forEach(([s, n]) => console.log(s + '  ' + n));
  const failed = results.filter(r => r[0] === 'FAIL').length;
  console.log(`\n${results.length - failed}/${results.length} passed (${apiCalls} API calls)`);
  process.exit(failed ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
