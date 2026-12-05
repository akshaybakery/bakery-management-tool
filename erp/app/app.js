/* Akshay Bakery ERP — app (vanilla JS, no build step).
 * Talks only to the ERP Worker API. Everything typed is kept on the phone as a draft until it is saved,
 * and saves that can be safely repeated (closing count, cash, orders) are retried automatically when the
 * internet comes back. */
'use strict';

const CFG = window.ERP_CONFIG || {};
const API = String(CFG.apiBase || '').replace(/\/+$/, '');
const S = { session: null, masters: null, route: '', params: {} };

// ─── Small helpers ──────────────────────────────────────────────────────────
const $ = (sel, el = document) => el.querySelector(sel);
const $$ = (sel, el = document) => Array.from(el.querySelectorAll(sel));
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const rs = (p) => {
  const v = Math.round(Number(p) || 0) / 100;
  return (v < 0 ? '−₹' : '₹') + Math.abs(v).toLocaleString('en-IN', { minimumFractionDigits: Number.isInteger(v) ? 0 : 2, maximumFractionDigits: 2 });
};
const toPaise = (v) => { const n = parseFloat(String(v ?? '').replace(/[,₹\s]/g, '')); return Number.isFinite(n) ? Math.round(n * 100) : 0; };
const num = (v) => { if (v === '' || v === null || v === undefined) return null; const n = parseFloat(v); return Number.isFinite(n) ? n : null; };
const fq = (n) => (n === null || n === undefined ? '' : (Math.round(Number(n) * 1000) / 1000).toLocaleString('en-IN'));
const today = () => new Date(Date.now() + 5.5 * 3600e3).toISOString().slice(0, 10);
const nowTime = () => new Date(Date.now() + 5.5 * 3600e3).toISOString().slice(11, 16);
const addDays = (d, n) => { const x = new Date(d + 'T00:00:00Z'); x.setUTCDate(x.getUTCDate() + n); return x.toISOString().slice(0, 10); };
const fmtDate = (d) => d ? new Date(d + 'T00:00:00Z').toLocaleDateString('en-IN', { weekday: 'short', day: 'numeric', month: 'short', timeZone: 'UTC' }) : '';
const role = () => S.session?.user.role;
const isRole = (...r) => r.includes(role());
const shopName = (id) => S.masters?.shops.find((s) => s.id === Number(id))?.name || `Shop ${id}`;
const retailShops = () => (S.masters?.shops || []).filter((s) => s.kind === 'retail' && s.active);
const productById = (id) => S.masters?.products.find((p) => p.id === Number(id));
const ingredientById = (id) => S.masters?.ingredients?.find((i) => i.id === Number(id));
const WASTE_REASONS = ['burnt', 'stale', 'damaged', 'defect', 'expired', 'other'];
const EXPENSE_CATEGORIES = ['Raw Materials', 'Staff Salary', 'Staff Food', 'Transport', 'Maintenance', 'Utilities', 'Rent', 'Packaging', 'Miscellaneous'];
const DENOMS = [500, 200, 100, 50, 20, 10, 5, 2, 1];

function toast(msg, isErr = false) {
  const t = document.createElement('div');
  t.className = 'toast' + (isErr ? ' err' : '');
  t.setAttribute('role', 'status');
  t.textContent = msg;
  document.documentElement.appendChild(t); // outside <body>, so a screen redraw never wipes it
  setTimeout(() => t.remove(), isErr ? 5000 : 2600);
}
function confirmBox(msg) { return window.confirm(msg); }

// ─── Storage: session, drafts, outbox ───────────────────────────────────────
const LS = {
  get(k) { try { return JSON.parse(localStorage.getItem(k)); } catch { return null; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); return true; } catch { toast('Phone storage is full — please save now.', true); return false; } },
  del(k) { try { localStorage.removeItem(k); } catch { /* ignore */ } },
};
const draftKey = (name) => `erp_draft:${S.session?.user.username}:${name}`;
const Draft = {
  get(name) { const d = LS.get(draftKey(name)); return d && Date.now() - d.at < 3 * 86400e3 ? d.data : null; },
  set(name, data) { LS.set(draftKey(name), { at: Date.now(), data }); },
  clear(name) { LS.del(draftKey(name)); },
};

// Saves that are safe to repeat are queued when offline and sent when back online.
const Outbox = {
  key: () => `erp_outbox:${S.session?.user.username}`,
  list() { return LS.get(Outbox.key()) || []; },
  add(method, path, body, label) {
    const items = Outbox.list().filter((i) => !(i.method === method && i.path === path));
    items.push({ method, path, body, label, at: Date.now() });
    LS.set(Outbox.key(), items);
    renderOutboxBadge();
  },
  async flush() {
    if (!S.session || !navigator.onLine) return;
    const items = Outbox.list();
    if (!items.length) return;
    const left = [];
    for (const it of items) {
      try { await api(it.method, it.path, it.body, { noQueue: true }); toast(`Sent: ${it.label}`); }
      catch (e) { if (e.offline) left.push(it); else toast(`Could not send ${it.label}: ${e.message}`, true); }
    }
    LS.set(Outbox.key(), left);
    renderOutboxBadge();
  },
};
window.addEventListener('online', () => Outbox.flush());
setInterval(() => Outbox.flush(), 60000);

// ─── API ────────────────────────────────────────────────────────────────────
async function api(method, path, body, opts = {}) {
  if (!API) throw new Error('The app is not connected to its server yet (config.js).');
  let res;
  try {
    res = await fetch(API + path, {
      method,
      headers: { ...(S.session ? { authorization: 'Bearer ' + S.session.token } : {}), ...(body ? { 'content-type': 'application/json' } : {}) },
      body: body ? JSON.stringify(body) : undefined,
    });
  } catch {
    if (opts.queue && !opts.noQueue) {
      Outbox.add(method, path, body, opts.queue);
      const e = new Error(`No internet. "${opts.queue}" is saved on this phone and will be sent automatically.`);
      e.offline = true; e.queued = true; throw e;
    }
    const e = new Error('No internet connection. Your entries are kept on this phone — try again when online.');
    e.offline = true; throw e;
  }
  let data = null;
  try { data = await res.json(); } catch { /* empty */ }
  if (res.status === 401 && S.session && !opts.login) {
    endSession((data && data.error) || 'Please log in again.');
    const e = new Error((data && data.error) || 'Please log in again.'); e.status = 401; throw e;
  }
  if (!res.ok) { const e = new Error((data && data.error) || `Server error (${res.status})`); e.status = res.status; throw e; }
  return data;
}

async function loadMasters() {
  try {
    S.masters = await api('GET', '/api/masters');
    LS.set('erp_masters:' + S.session.user.username, S.masters);
  } catch (e) {
    const cached = LS.get('erp_masters:' + S.session.user.username);
    if (cached) { S.masters = cached; toast('Offline — showing saved lists.', true); } else throw e;
  }
}

function startSession(data) {
  S.session = { token: data.token, user: data.user, expires_at: data.expires_at };
  LS.set('erp_session', S.session);
}
function endSession(message) {
  S.session = null;
  S.masters = null;
  LS.del('erp_session');
  if (message) setTimeout(() => toast(message, true), 50);
  go('login'); // redraws exactly once (via hashchange, or directly if already on #/login)
}

// ─── Navigation ─────────────────────────────────────────────────────────────
const NAV = [
  { r: 'home', t: 'Home', i: '🏠', roles: ['owner', 'shop', 'production', 'ordering', 'hr'] },
  { g: 'Shop' },
  { r: 'closing', t: 'Closing count', i: '🧮', roles: ['owner', 'shop'] },
  { r: 'order', t: 'Order for tomorrow', i: '📝', roles: ['owner', 'shop', 'ordering'] },
  { r: 'advance', t: 'Customer orders', i: '🎂', roles: ['owner', 'shop', 'production', 'ordering'] },
  { r: 'cash', t: 'Cash & expenses', i: '💰', roles: ['owner', 'shop'] },
  { g: 'Production' },
  { r: 'plan', t: 'Production plan', i: '🏭', roles: ['owner', 'production'] },
  { r: 'dispatch', t: 'Dispatch to shops', i: '🚚', roles: ['owner', 'production'] },
  { r: 'batches', t: 'Batches baked', i: '🍞', roles: ['owner', 'production'] },
  { r: 'recipes', t: 'Recipes', i: '📖', roles: ['owner', 'production'] },
  { g: 'Stock & buying' },
  { r: 'stock', t: 'Stock', i: '📦', roles: ['owner', 'production', 'ordering'] },
  { r: 'buylist', t: 'What to buy', i: '🛒', roles: ['owner', 'production', 'ordering'] },
  { r: 'grn', t: 'Goods received', i: '📥', roles: ['owner', 'production', 'ordering'] },
  { r: 'po', t: 'Purchase orders', i: '🧾', roles: ['owner', 'ordering'] },
  { r: 'suppliers', t: 'Ingredients & suppliers', i: '🏷️', roles: ['owner', 'ordering'] },
  { g: 'Owner' },
  { r: 'reports', t: 'Reports', i: '📊', roles: ['owner', 'shop'] },
  { r: 'products', t: 'Products', i: '🥐', roles: ['owner'] },
  { r: 'calendar', t: 'Festivals & settings', i: '📅', roles: ['owner'] },
  { r: 'users', t: 'Users', i: '👥', roles: ['owner'] },
  { r: 'audit', t: 'Change history', i: '🕓', roles: ['owner'] },
  { g: '' },
  { r: 'account', t: 'My account', i: '👤', roles: ['owner', 'shop', 'production', 'ordering', 'hr'] },
];
const TABS = {
  owner: ['home', 'reports', 'plan', 'stock', 'account'],
  shop: ['home', 'closing', 'order', 'cash', 'advance'],
  production: ['home', 'plan', 'dispatch', 'batches', 'stock'],
  ordering: ['home', 'grn', 'buylist', 'stock', 'po'],
  hr: ['home', 'account'],
};
const allowed = (r) => NAV.find((n) => n.r === r)?.roles.includes(role());

function parseHash() {
  const h = location.hash.replace(/^#\/?/, '');
  const [r, qs] = h.split('?');
  S.route = r || 'home';
  S.params = Object.fromEntries(new URLSearchParams(qs || ''));
}
function go(r, params = {}) {
  const qs = new URLSearchParams(Object.entries(params).filter(([, v]) => v !== undefined && v !== null && v !== '')).toString();
  const target = '#/' + r + (qs ? '?' + qs : '');
  if (location.hash === target) render(); // same page: browsers fire no hashchange, so redraw ourselves
  else location.hash = target;
}
window.addEventListener('hashchange', () => render());

function shell(title) {
  const u = S.session.user;
  const tabs = (TABS[u.role] || []).map((r) => NAV.find((n) => n.r === r));
  const navHtml = NAV.filter((n) => n.g !== undefined || n.roles.includes(u.role)).map((n) => n.g !== undefined
    ? (n.g ? `<h2>${esc(n.g)}</h2>` : '<hr>')
    : `<a href="#/${n.r}" class="${S.route === n.r ? 'active' : ''}">${n.i} ${esc(n.t)}</a>`).join('')
    .replace(/<h2>[^<]*<\/h2>(?=<h2>|<hr>|$)/g, '');
  document.body.innerHTML = `
    <header class="top">
      <button class="icon-btn" id="menuBtn" aria-label="Menu">☰</button>
      <h1>${esc(title)}</h1>
      <span id="outboxBadge"></span>
      <div class="who">${esc(u.display_name)}<br>${esc(u.role === 'shop' ? shopName(u.shop_id) : u.role)}</div>
    </header>
    <div class="drawer" id="drawer"><div class="shade"></div><nav aria-label="Main menu">${navHtml}</nav></div>
    <main id="main"><div class="spinner">Loading…</div></main>
    <nav class="tabbar" aria-label="Quick menu">${tabs.map((n) => `<a href="#/${n.r}" class="${S.route === n.r ? 'active' : ''}"><span>${n.i}</span>${esc(n.t.split(' ')[0])}</a>`).join('')}</nav>`;
  const drawer = $('#drawer');
  $('#menuBtn').onclick = () => drawer.classList.add('open');
  $('.shade', drawer).onclick = () => drawer.classList.remove('open');
  $$('nav a', drawer).forEach((a) => (a.onclick = () => drawer.classList.remove('open')));
  renderOutboxBadge();
  return $('#main');
}
function renderOutboxBadge() {
  const el = $('#outboxBadge');
  if (!el) return;
  const n = S.session ? Outbox.list().length : 0;
  el.innerHTML = n ? `<span class="badge amber" title="Waiting for internet">⏳ ${n} to send</span>` : '';
}

// ─── Render loop ────────────────────────────────────────────────────────────
async function render() {
  parseHash();
  if (!S.session) {
    const saved = LS.get('erp_session');
    if (saved && saved.expires_at > Date.now()) S.session = saved;
  }
  if (!S.session) return renderLogin();
  if (!S.masters) {
    document.body.innerHTML = '<div class="spinner">Loading…</div>';
    try { await loadMasters(); } catch (e) { if (!S.session) return; document.body.innerHTML = `<main><div class="banner err">${esc(e.message)}</div><button class="btn" onclick="location.reload()">Try again</button></main>`; return; }
  }
  if (S.route === 'login') { go('home'); return; }
  const screen = SCREENS[S.route];
  if (!screen || !allowed(S.route)) { go('home'); return; }
  const main = shell(screen.title);
  try {
    await screen.render(main, S.params);
  } catch (e) {
    if (e.status === 401) return;
    main.innerHTML = `<div class="banner err">${esc(e.message)}</div><button class="btn" id="retry">Try again</button>`;
    $('#retry').onclick = () => render();
  }
  Outbox.flush();
}

// ─── Login & first-time setup ───────────────────────────────────────────────
async function renderLogin() {
  document.body.innerHTML = `<main class="login"><div class="brand"><b>Akshay Bakery</b>Operations</div><div class="card" id="box"><div class="spinner">Connecting…</div></div></main>`;
  const box = $('#box');
  if (!API) { box.innerHTML = '<div class="banner err">This app is not connected to its server yet. Set <code>apiBase</code> in config.js.</div>'; return; }
  let health = null;
  try { health = await api('GET', '/api/health'); } catch (e) { /* offline: still show login */ }
  if (!box.isConnected) return; // a newer screen took over while we waited
  if (health && health.users === 0) {
    box.innerHTML = `<h2>First-time setup</h2><p class="muted">Create the owner login. You need the setup key you saved in Cloudflare.</p>
      <form id="f"><label>Setup key</label><input name="key" type="password" required autocomplete="off">
      <label>Your name</label><input name="display_name" required value="Owner">
      <label>Username</label><input name="username" required autocapitalize="none" value="owner">
      <label>Password (8+ characters)</label><input name="password" type="password" required minlength="8" autocomplete="new-password">
      <div class="actions"><button class="btn primary">Create owner login</button></div></form>`;
    $('#f', box).onsubmit = async (ev) => {
      ev.preventDefault();
      const f = Object.fromEntries(new FormData(ev.target));
      try {
        const res = await fetch(API + '/api/setup', { method: 'POST', headers: { 'content-type': 'application/json', 'x-setup-key': f.key },
          body: JSON.stringify({ username: f.username, display_name: f.display_name, password: f.password }) });
        const d = await res.json();
        if (!res.ok) throw new Error(d.error);
        toast('Owner login created. Please log in.');
        renderLogin();
      } catch (e) { toast(e.message, true); }
    };
    return;
  }
  box.innerHTML = `<form id="f"><label for="u">Username</label><input id="u" name="username" required autocapitalize="none" autocomplete="username">
    <label for="p">Password</label><input id="p" name="password" type="password" required autocomplete="current-password">
    <div class="actions"><button class="btn primary" id="loginBtn">Log in</button></div></form>
    ${health ? '' : '<p class="muted">Server not reachable — check the internet connection.</p>'}`;
  $('#f', box).onsubmit = async (ev) => {
    ev.preventDefault();
    const btn = $('#loginBtn', box); btn.disabled = true;
    try {
      const f = Object.fromEntries(new FormData(ev.target));
      startSession(await api('POST', '/api/login', { username: f.username, password: f.password }, { login: true }));
      go(S.session.user.role === 'shop' ? 'closing' : 'home');
    } catch (e) { toast(e.message, true); btn.disabled = false; }
  };
}

// ─── Reusable bits ──────────────────────────────────────────────────────────
const opt = (value, label, selected) => `<option value="${esc(value)}"${String(selected) === String(value) ? ' selected' : ''}>${esc(label)}</option>`;
const productOptions = (sel, filter = () => true) => S.masters.products.filter((p) => p.active && filter(p))
  .map((p) => opt(p.id, p.name, sel)).join('');
const ingredientOptions = (sel) => (S.masters.ingredients || []).filter((i) => i.active).map((i) => opt(i.id, `${i.name} (${i.unit})`, sel)).join('');
const supplierOptions = (sel) => (S.masters.suppliers || []).filter((s) => s.active).map((s) => opt(s.id, s.name, sel)).join('');
function shopPicker(selected, onChange, { label = 'Shop' } = {}) {
  if (role() === 'shop') return '';
  return `<div><label>${label}</label><select id="shopPick">${retailShops().map((s) => opt(s.id, s.name, selected)).join('')}</select></div>`;
}
function bindShopDate(main, route, params) {
  const sp = $('#shopPick', main); if (sp) sp.onchange = () => go(route, { ...params, shop: sp.value });
  const dp = $('#dayPick', main); if (dp) dp.onchange = () => go(route, { ...params, day: dp.value });
}
function busy(btn, on) { if (btn) { btn.disabled = on; if (on) btn.dataset.label = btn.textContent; btn.textContent = on ? 'Saving…' : btn.dataset.label || btn.textContent; } }
async function act(btn, fn) {
  busy(btn, true);
  try { return await fn(); }
  catch (e) { toast(e.message, true); if (e.queued) return 'queued'; return undefined; }
  finally { busy(btn, false); }
}

// ─── Screens ────────────────────────────────────────────────────────────────
const SCREENS = {};

SCREENS.home = {
  title: 'Akshay Bakery',
  async render(main) {
    const u = S.session.user;
    const tiles = NAV.filter((n) => n.r && n.r !== 'home' && n.roles.includes(u.role))
      .map((n) => `<a class="tile" href="#/${n.r}"><span>${n.i}</span><b>${esc(n.t)}</b></a>`).join('');
    main.innerHTML = `<div id="summary"></div><div class="tiles">${tiles}</div>`;
    const sum = $('#summary', main);
    if (u.role === 'owner') {
      const to = today(), from = addDays(to, -6);
      const [sales, cash, stock] = await Promise.all([
        api('GET', `/api/reports/sales?from=${from}&to=${to}`), api('GET', `/api/reports/cash-check?from=${from}&to=${to}`), api('GET', '/api/stock'),
      ]);
      const byShop = {};
      for (const r of sales) { byShop[r.shop_id] = byShop[r.shop_id] || { v: 0, w: 0, days: new Set() }; byShop[r.shop_id].v += r.sales_value_paise; byShop[r.shop_id].w += r.wasted; byShop[r.shop_id].days.add(r.day); }
      const short = cash.filter((c) => c.difference_paise < -10000);
      const low = stock.filter((s) => s.needs_reorder);
      sum.innerHTML = `<div class="card"><h2>Last 7 days</h2><div class="row">${retailShops().map((s) => `<div><div class="muted">${esc(s.name)}</div><div class="stat">${rs(byShop[s.id]?.v || 0)}</div><div class="muted">${byShop[s.id]?.days.size || 0} days counted</div></div>`).join('')}</div></div>
        ${short.length ? `<div class="banner warn">⚠️ Cash short on ${short.length} day(s) by more than ₹100 — see <a href="#/reports">Reports</a>.</div>` : ''}
        ${low.length ? `<div class="banner warn">📦 ${low.length} ingredient(s) at or below reorder level — see <a href="#/buylist">What to buy</a>.</div>` : ''}`;
    } else if (u.role === 'shop') {
      const [count, orders] = await Promise.all([
        api('GET', `/api/closing?day=${today()}`), api('GET', `/api/production-orders?date=${addDays(today(), 1)}`),
      ]);
      const o = orders[0];
      sum.innerHTML = `<div class="card"><h2>${esc(shopName(u.shop_id))} — ${fmtDate(today())}</h2>
        <p>Closing count: ${count ? (count.status === 'submitted' ? '<span class="badge">Submitted ✓</span>' : '<span class="badge amber">In progress</span>') : '<span class="badge grey">Not started</span>'}</p>
        <p>Tomorrow's order: ${o ? `<span class="badge ${o.status === 'draft' ? 'amber' : ''}">${esc(o.status)}</span>` : '<span class="badge grey">Not placed</span>'}</p></div>`;
    } else if (isRole('production', 'ordering')) {
      const stock = await api('GET', '/api/stock');
      const low = stock.filter((s) => s.needs_reorder);
      sum.innerHTML = low.length ? `<div class="banner warn">📦 Low stock: ${low.map((s) => esc(s.name)).join(', ')}</div>` : '';
    } else {
      sum.innerHTML = '<div class="banner info">The HR module comes in the next phase. Attendance and salary stay in the current app for now.</div>';
    }
  },
};

// Closing count ──────────────────────────────────────────────────────────────
SCREENS.closing = {
  title: 'Closing count',
  async render(main, params) {
    const shop = Number(params.shop || S.session.user.shop_id || retailShops()[0]?.id);
    const day = params.day || today();
    let count = await api('POST', '/api/closing/open', { shop_id: shop, day });
    const dkey = `closing:${shop}:${day}`;
    const draft = Draft.get(dkey) || {};
    const isEditable = () => count.status === 'draft' || isRole('owner');
    const state = new Map(count.lines.map((l) => [l.product_id, {
      leftover: draft[l.product_id]?.leftover ?? (l.leftover ?? ''),
      wasted: draft[l.product_id]?.wasted ?? (l.wasted || ''),
      waste_reason: draft[l.product_id]?.waste_reason ?? (l.waste_reason || ''),
      sold_out_at: draft[l.product_id]?.sold_out_at ?? (l.sold_out_at || ''),
    }]));
    const saveDraft = () => Draft.set(dkey, Object.fromEntries(state));

    const lineHtml = (l) => {
      const s = state.get(l.product_id);
      const avail = l.carried_in + l.received;
      const left = num(s.leftover), wasted = num(s.wasted) || 0;
      const sold = left === null ? null : avail - left - wasted;
      const cls = sold !== null && sold < 0 ? 'warn' : left !== null ? 'done' : '';
      const dis = isEditable() ? '' : 'disabled';
      return `<div class="line ${cls}" data-pid="${l.product_id}">
        <div class="line-head"><b>${esc(l.product)}</b><span class="muted">${l.carried_in ? `${fq(l.carried_in)} carried + ` : ''}${fq(l.received)} received</span></div>
        <div class="grid3">
          <div><label>Left now</label><input inputmode="decimal" data-f="leftover" value="${esc(s.leftover)}" ${dis} aria-label="${esc(l.product)} left"></div>
          <div><label>Wasted</label><input inputmode="decimal" data-f="wasted" value="${esc(s.wasted)}" ${dis} aria-label="${esc(l.product)} wasted"></div>
          <div><label>Sold</label><div class="stat" data-sold style="font-size:18px;padding-top:8px">${sold === null ? '—' : fq(Math.max(sold, 0))}</div></div>
        </div>
        ${wasted > 0 ? `<label>Why wasted?</label><select data-f="waste_reason" ${dis}><option value="">Choose…</option>${WASTE_REASONS.map((r) => opt(r, r, s.waste_reason)).join('')}</select>` : ''}
        <label class="check"><input type="checkbox" data-f="soldout" ${s.sold_out_at ? 'checked' : ''} ${dis}> Sold out early${s.sold_out_at ? ` at <input type="time" data-f="sold_out_at" value="${esc(s.sold_out_at)}" style="width:auto;min-height:34px" ${dis}>` : ''}</label>
        ${sold !== null && sold < 0 ? '<div class="banner err">Left + wasted is more than you had. Please recount.</div>' : ''}
      </div>`;
    };
    const missing = () => count.lines.filter((l) => num(state.get(l.product_id).leftover) === null).length;
    // Typing only updates the numbers on that line; the line is redrawn when a field is left
    // (so the keyboard never jumps while staff are typing).
    const bindLine = (el) => {
      const pid = Number(el.dataset.pid); const s = state.get(pid);
      const line = () => count.lines.find((l) => l.product_id === pid);
      const redraw = () => {
        const fresh = document.createElement('div'); fresh.innerHTML = lineHtml(line());
        const n = fresh.firstElementChild; el.replaceWith(n); bindLine(n); refreshHeader();
      };
      $$('[data-f]', el).forEach((inp) => {
        const f = inp.dataset.f;
        if (f === 'leftover' || f === 'wasted') {
          inp.addEventListener('input', () => {
            s[f] = inp.value; saveDraft();
            const l = line(); const left = num(s.leftover); const w = num(s.wasted) || 0;
            const sold = left === null ? null : l.carried_in + l.received - left - w;
            $('[data-sold]', el).textContent = sold === null ? '—' : fq(Math.max(sold, 0));
            el.classList.toggle('warn', sold !== null && sold < 0);
            el.classList.toggle('done', sold !== null && sold >= 0);
            refreshHeader();
          });
          inp.addEventListener('change', () => { if (f === 'wasted' || (num(s.leftover) !== null)) redraw(); });
        } else {
          inp.addEventListener('change', () => {
            if (f === 'soldout') s.sold_out_at = inp.checked ? (s.sold_out_at || nowTime()) : '';
            else s[f] = inp.value;
            saveDraft(); if (f === 'soldout') redraw();
          });
        }
      });
    };
    const refreshHeader = () => {
      const h = $('#countInfo', main); if (!h) return;
      const tot = count.lines.reduce((a, l) => { const s = state.get(l.product_id); const left = num(s.leftover); if (left === null) return a; return a + Math.max(l.carried_in + l.received - left - (num(s.wasted) || 0), 0) * l.price_paise; }, 0);
      h.textContent = ` · ${count.lines.length} products · counted ${count.lines.length - missing()}/${count.lines.length} · sales ${rs(tot)}`;
    };

    const paint = () => {
      const tot = count.lines.reduce((a, l) => { const s = state.get(l.product_id); const left = num(s.leftover); if (left === null) return a; return a + Math.max(l.carried_in + l.received - left - (num(s.wasted) || 0), 0) * l.price_paise; }, 0);
      main.innerHTML = `
        <div class="card"><div class="row">${shopPicker(shop)}<div><label>Date</label><input type="date" id="dayPick" value="${day}" max="${today()}"></div></div>
          <p>${count.status === 'submitted' ? '<span class="badge">Submitted ✓</span>' + (isRole('owner') ? ' <span class="muted">Owner can still correct</span>' : '') : '<span class="badge amber">Not submitted</span>'}
          <span class="muted" id="countInfo"> · ${count.lines.length} products · counted ${count.lines.length - missing()}/${count.lines.length} · sales ${rs(tot)}</span></p></div>
        ${count.lines.length ? '' : '<div class="banner info">Nothing was dispatched to this shop for this day yet. Add products below if you had stock.</div>'}
        <div id="lines">${count.lines.map(lineHtml).join('')}</div>
        ${isEditable() ? `<div class="card"><label>Add a product that is not listed</label><div class="row"><select id="addProd"><option value="">Choose…</option>${productOptions('', (p) => p.sold_at_shops && !count.lines.some((l) => l.product_id === p.id))}</select><button class="btn small" id="addBtn">Add</button></div></div>
        <div class="actions sticky-actions"><button class="btn" id="saveBtn">Save</button>${count.status === 'draft' ? '<button class="btn primary" id="submitBtn">Submit day</button>' : '<button class="btn primary" id="saveBtn2">Save correction</button>'}</div>` : ''}`;
      bindShopDate(main, 'closing', params);
      $$('#lines .line', main).forEach(bindLine);
      const addBtn = $('#addBtn', main);
      if (addBtn) addBtn.onclick = () => {
        const pid = Number($('#addProd', main).value); if (!pid) return;
        const p = productById(pid);
        count.lines.push({ product_id: pid, product: p.name, carried_in: 0, received: 0, price_paise: p.price_paise });
        state.set(pid, { leftover: '', wasted: '', waste_reason: '', sold_out_at: '' });
        saveDraft(); paint();
      };
      const save = async (btn) => act(btn, async () => {
        const lines = count.lines.map((l) => { const s = state.get(l.product_id); return { product_id: l.product_id, leftover: num(s.leftover), wasted: num(s.wasted) || 0, waste_reason: s.waste_reason || null, sold_out_at: s.sold_out_at || null }; });
        for (const l of lines) if (l.wasted > 0 && !l.waste_reason) throw new Error(`Choose why ${productById(l.product_id)?.name} was wasted.`);
        const r = await api('PUT', `/api/closing/${count.id}`, { lines }, { queue: `Closing count ${fmtDate(day)}` });
        count = r; Draft.clear(dkey); toast('Saved');
        return true;
      });
      const sb = $('#saveBtn', main); if (sb) sb.onclick = () => save(sb);
      const sb2 = $('#saveBtn2', main); if (sb2) sb2.onclick = () => save(sb2).then((ok) => ok && paint());
      const sub = $('#submitBtn', main);
      if (sub) sub.onclick = async () => {
        if (missing()) { toast(`Enter "left now" for every product (${missing()} missing). Enter 0 if none left.`, true); return; }
        if (!confirmBox(`Submit ${fmtDate(day)} for ${shopName(shop)}? After this only the owner can change it.`)) return;
        const ok = await save(sub);
        if (ok === true) {
          await act(sub, async () => { count = await api('POST', `/api/closing/${count.id}/submit`); toast('Day submitted ✓'); paint(); });
        }
      };
    };
    paint();
  },
};

// Order for tomorrow (shops → production) ────────────────────────────────────
SCREENS.order = {
  title: 'Order for tomorrow',
  async render(main, params) {
    const shop = Number(params.shop || S.session.user.shop_id || retailShops()[0]?.id);
    const day = params.day || addDays(today(), 1);
    const [orders, forecast] = await Promise.all([
      api('GET', `/api/production-orders?date=${day}&shop_id=${shop}`), api('GET', `/api/forecast?date=${day}&shop_id=${shop}`),
    ]);
    const order = orders[0] || null;
    const fc = new Map(forecast.map((f) => [f.product_id, f]));
    const dkey = `order:${shop}:${day}`;
    const draft = Draft.get(dkey) || {};
    const locked = order?.status === 'locked' && !isRole('owner');
    const products = S.masters.products.filter((p) => p.active && p.sold_at_shops)
      .sort((a, b) => (a.category_id - b.category_id) || a.name.localeCompare(b.name));
    const qty = new Map(products.map((p) => {
      const ol = order?.lines.find((l) => l.product_id === p.id);
      return [p.id, draft[p.id] ?? (ol ? String(ol.requested_qty) : '')];
    }));
    const save = () => Draft.set(dkey, Object.fromEntries(qty));
    const cat = (id) => S.masters.categories.find((c) => c.id === id)?.name || '';
    let lastCat = null;
    main.innerHTML = `
      <div class="card"><div class="row">${shopPicker(shop)}<div><label>For date</label><input type="date" id="dayPick" value="${day}" min="${today()}"></div></div>
        <p>${order ? `<span class="badge ${order.status === 'draft' ? 'amber' : order.status === 'locked' ? 'blue' : ''}">${esc(order.status)}</span>` : '<span class="badge grey">not placed</span>'}
        <span class="muted"> · Suggestions use the same weekday over the last 8 weeks, sold-outs, wastage, festivals and customer orders.</span></p>
        ${locked ? '<div class="banner info">Production has locked this order. Call the production unit for changes.</div>' : ''}
        ${!locked ? '<button class="btn small" id="fillBtn">Fill empty boxes with suggestions</button>' : ''}</div>
      <div class="card"><div class="table-wrap"><table><thead><tr><th>Product</th><th class="num">Suggested</th><th class="num" style="width:110px">Order</th>${order?.lines.some((l) => l.approved_qty !== null) ? '<th class="num">Approved</th>' : ''}</tr></thead><tbody>
        ${products.map((p) => {
          const f = fc.get(p.id); const ol = order?.lines.find((l) => l.product_id === p.id);
          const head = p.category_id !== lastCat ? `<tr><th colspan="4">${esc(cat(p.category_id))}</th></tr>` : ''; lastCat = p.category_id;
          return `${head}<tr><td>${esc(p.name)}${f && f.advance_qty ? ` <span class="badge blue">+${fq(f.advance_qty)} customer</span>` : ''}${f ? `<div class="muted" style="font-size:11px">${esc(f.basis)}</div>` : ''}</td>
            <td class="num">${f ? fq(f.suggested_qty) : '—'}</td>
            <td class="num"><input inputmode="decimal" data-pid="${p.id}" value="${esc(qty.get(p.id))}" ${locked ? 'disabled' : ''} aria-label="Order ${esc(p.name)}" style="text-align:right"></td>
            ${order?.lines.some((l) => l.approved_qty !== null) ? `<td class="num">${ol && ol.approved_qty !== null ? fq(ol.approved_qty) : ''}</td>` : ''}</tr>`;
        }).join('')}
      </tbody></table></div></div>
      ${!locked ? '<div class="actions sticky-actions"><button class="btn" id="saveBtn">Save draft</button><button class="btn primary" id="submitBtn">Send to production</button></div>' : ''}`;
    bindShopDate(main, 'order', params);
    $$('input[data-pid]', main).forEach((inp) => inp.addEventListener('input', () => { qty.set(Number(inp.dataset.pid), inp.value); save(); }));
    const fill = $('#fillBtn', main);
    if (fill) fill.onclick = () => { $$('input[data-pid]', main).forEach((inp) => { const f = fc.get(Number(inp.dataset.pid)); if (inp.value === '' && f && f.suggested_qty > 0) { inp.value = f.suggested_qty; qty.set(Number(inp.dataset.pid), String(f.suggested_qty)); } }); save(); };
    const send = (btn, submit) => act(btn, async () => {
      const lines = products.map((p) => ({ product_id: p.id, requested_qty: num(qty.get(p.id)) || 0, forecast_qty: fc.get(p.id)?.suggested_qty ?? null })).filter((l) => l.requested_qty > 0);
      if (submit && !lines.length) throw new Error('Enter at least one quantity.');
      await api('PUT', '/api/production-orders', { shop_id: shop, for_date: day, lines, submit }, { queue: `Order for ${fmtDate(day)}` });
      Draft.clear(dkey); toast(submit ? 'Sent to production ✓' : 'Draft saved'); render();
    });
    const sb = $('#saveBtn', main); if (sb) sb.onclick = () => send(sb, false);
    const sub = $('#submitBtn', main); if (sub) sub.onclick = () => send(sub, true);
  },
};

// Production plan (approve & lock shop orders) ────────────────────────────────
SCREENS.plan = {
  title: 'Production plan',
  async render(main, params) {
    const day = params.day || addDays(today(), 1);
    const [orders, plan] = await Promise.all([api('GET', `/api/production-orders?date=${day}`), api('GET', `/api/production-plan?date=${day}`)]);
    main.innerHTML = `
      <div class="card"><div class="row"><div><label>Date</label><input type="date" id="dayPick" value="${day}"></div><div class="right"><a class="btn small" href="#/buylist?day=${day}">🛒 What to buy</a></div></div></div>
      <div class="card"><h2>Total to make</h2>${plan.length ? `<div class="table-wrap"><table><thead><tr><th>Product</th><th class="num">Total</th>${retailShops().map((s) => `<th class="num">${esc(s.name)}</th>`).join('')}</tr></thead><tbody>
        ${plan.map((p) => `<tr><td>${esc(p.product)}</td><td class="num"><b>${fq(p.qty)}</b></td>${retailShops().map((s) => { const b = p.by_shop.find((x) => x.shop_id === s.id); return `<td class="num">${b ? fq(b.qty) + (b.source === 'forecast' ? ' <span class="badge grey" title="No order yet — forecast">F</span>' : '') : ''}</td>`; }).join('')}</tr>`).join('')}
        </tbody></table></div><p class="muted">F = shop has not sent its order yet; the forecast is used.</p>` : '<div class="empty">No orders or forecasts for this day yet.</div>'}</div>
      ${orders.map((o) => `<div class="card" data-order="${o.id}"><h2>${esc(o.shop)} <span class="badge ${o.status === 'locked' ? 'blue' : o.status === 'draft' ? 'amber' : ''}">${esc(o.status)}</span></h2>
        ${o.status === 'draft' ? '<div class="banner warn">Still a draft — the shop has not sent it yet.</div>' : ''}
        <div class="table-wrap"><table><thead><tr><th>Product</th><th class="num">Asked</th><th class="num" style="width:110px">Approve</th></tr></thead><tbody>
        ${o.lines.map((l) => `<tr><td>${esc(l.product)}</td><td class="num">${fq(l.requested_qty)}</td><td class="num"><input inputmode="decimal" data-pid="${l.product_id}" value="${l.approved_qty ?? l.requested_qty}" style="text-align:right" aria-label="Approve ${esc(l.product)}"></td></tr>`).join('')}
        </tbody></table></div>
        <div class="actions"><button class="btn" data-act="approve">Save approved</button><button class="btn primary" data-act="lock">${o.status === 'locked' ? 'Update (locked)' : 'Approve & lock'}</button></div></div>`).join('')}`;
    bindShopDate(main, 'plan', params);
    $$('[data-order]', main).forEach((card) => {
      $$('[data-act]', card).forEach((btn) => (btn.onclick = () => act(btn, async () => {
        const lines = $$('input[data-pid]', card).map((i) => ({ product_id: Number(i.dataset.pid), approved_qty: num(i.value) || 0 }));
        await api('POST', `/api/production-orders/${card.dataset.order}/approve`, { lines, lock: btn.dataset.act === 'lock' });
        toast(btn.dataset.act === 'lock' ? 'Approved & locked' : 'Saved'); render();
      })));
    });
  },
};

// Dispatch ────────────────────────────────────────────────────────────────────
SCREENS.dispatch = {
  title: 'Dispatch to shops',
  async render(main, params) {
    const shop = Number(params.shop || retailShops()[0]?.id);
    const day = params.day || today();
    const [orders, sent] = await Promise.all([api('GET', `/api/production-orders?date=${day}&shop_id=${shop}`), api('GET', `/api/dispatches?day=${day}&shop_id=${shop}`)]);
    const dkey = `dispatch:${shop}:${day}`;
    const sentBy = new Map(); for (const s of sent) sentBy.set(s.product_id, (sentBy.get(s.product_id) || 0) + s.qty);
    const ordered = orders[0]?.lines || [];
    let lines = Draft.get(dkey) || ordered.map((l) => ({ product_id: l.product_id, qty: String(Math.max((l.approved_qty ?? l.requested_qty) - (sentBy.get(l.product_id) || 0), 0) || '') }));
    const save = () => Draft.set(dkey, lines);
    const paint = () => {
      main.innerHTML = `
        <div class="card"><div class="row"><div><label>Shop</label><select id="shopPick">${retailShops().map((s) => opt(s.id, s.name, shop)).join('')}</select></div><div><label>Date</label><input type="date" id="dayPick" value="${day}" max="${today()}"></div></div>
          ${ordered.length ? `<p class="muted">Pre-filled from the shop's ${esc(orders[0].status)} order, minus what was already sent.</p>` : '<p class="muted">No order from this shop for this day. Add products below.</p>'}</div>
        <div class="card"><h2>This trip</h2><div id="dl">${lines.map((l, i) => `<div class="row" style="margin-bottom:8px"><select data-i="${i}" data-f="product_id"><option value="">Product…</option>${productOptions(l.product_id, (p) => p.sold_at_shops)}</select>
          <input inputmode="decimal" data-i="${i}" data-f="qty" value="${esc(l.qty)}" placeholder="Qty" style="max-width:110px"><button class="btn small danger" data-del="${i}" aria-label="Remove">✕</button></div>`).join('')}</div>
          <button class="btn small" id="addLine">+ Add product</button>
          <div class="actions"><button class="btn primary" id="sendBtn">Record dispatch</button></div></div>
        <div class="card"><h2>Already sent ${fmtDate(day)}</h2>${sent.length ? `<table><tbody>${[...sentBy].map(([pid, q]) => `<tr><td>${esc(productById(pid)?.name || pid)}</td><td class="num">${fq(q)}</td></tr>`).join('')}</tbody></table>` : '<div class="empty">Nothing yet.</div>'}</div>`;
      bindShopDate(main, 'dispatch', params);
      $$('#dl [data-f]', main).forEach((el) => el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', () => { lines[el.dataset.i][el.dataset.f] = el.dataset.f === 'product_id' ? Number(el.value) : el.value; save(); }));
      $$('[data-del]', main).forEach((b) => (b.onclick = () => { lines.splice(Number(b.dataset.del), 1); save(); paint(); }));
      $('#addLine', main).onclick = () => { lines.push({ product_id: '', qty: '' }); save(); paint(); };
      $('#sendBtn', main).onclick = (ev) => act(ev.target, async () => {
        const out = lines.filter((l) => l.product_id && num(l.qty) > 0).map((l) => ({ product_id: Number(l.product_id), qty: num(l.qty) }));
        if (!out.length) throw new Error('Add at least one product with a quantity.');
        await api('POST', '/api/dispatches', { shop_id: shop, day, lines: out });
        Draft.clear(dkey); toast('Dispatch recorded ✓'); render();
      });
    };
    paint();
  },
};

// Batches baked ───────────────────────────────────────────────────────────────
SCREENS.batches = {
  title: 'Batches baked',
  async render(main, params) {
    const day = params.day || today();
    const list = await api('GET', `/api/batches?day=${day}`);
    const withRecipe = new Set((S.masters.recipes || []).map((r) => r.product_id));
    main.innerHTML = `
      <div class="card"><h2>Record a batch</h2><p class="muted">Ingredients are taken out of stock automatically, using the recipe.</p>
        <div class="row"><div><label>Product</label><select id="bp"><option value="">Choose…</option>${productOptions('', (p) => withRecipe.has(p.id))}</select></div>
        <div><label>Quantity made</label><input id="bq" inputmode="decimal"></div></div>
        <label>Note (optional)</label><input id="bn">
        <div class="actions"><button class="btn primary" id="bBtn">Save batch</button></div>
        ${S.masters.products.some((p) => p.active && !withRecipe.has(p.id)) ? '<p class="muted">Products without a recipe are not listed — add the recipe first.</p>' : ''}</div>
      <div class="card"><div class="row"><h2 style="margin:0">Baked on</h2><input type="date" id="dayPick" value="${day}" max="${today()}"></div>
        ${list.length ? `<table><tbody>${list.map((b) => `<tr><td>${esc(b.product)}</td><td class="num">${fq(b.qty_produced)}</td><td class="muted">${esc(b.created_at.slice(11, 16))} UTC</td></tr>`).join('')}</tbody></table>` : '<div class="empty">No batches recorded.</div>'}</div>`;
    bindShopDate(main, 'batches', params);
    $('#bBtn', main).onclick = (ev) => act(ev.target, async () => {
      const pid = Number($('#bp', main).value); const q = num($('#bq', main).value);
      if (!pid || !(q > 0)) throw new Error('Choose a product and enter the quantity made.');
      if (q > 2000 && !confirmBox(`${q} pieces in one batch — correct?`)) return;
      await api('POST', '/api/batches', { day, product_id: pid, qty_produced: q, note: $('#bn', main).value });
      toast('Batch saved; stock updated ✓'); render();
    });
  },
};

// Stock ───────────────────────────────────────────────────────────────────────
SCREENS.stock = {
  title: 'Stock',
  async render(main) {
    const stock = await api('GET', '/api/stock');
    const value = stock.reduce((a, s) => a + s.stock_value_paise, 0);
    main.innerHTML = `
      <div class="card"><div class="row"><div><div class="muted">Stock value</div><div class="stat">${rs(value)}</div></div><div><div class="muted">To reorder</div><div class="stat">${stock.filter((s) => s.needs_reorder).length}</div></div></div></div>
      <div class="card"><div class="table-wrap"><table><thead><tr><th>Ingredient</th><th class="num">In stock</th><th class="num">Avg cost</th><th></th></tr></thead><tbody>
        ${stock.map((s) => `<tr><td>${esc(s.name)}</td><td class="num">${fq(s.stock_qty)} ${esc(s.unit)}</td><td class="num">${rs(s.avg_cost_paise)}/${esc(s.unit)}</td><td>${s.needs_reorder ? '<span class="badge rose">reorder</span>' : ''}</td></tr>`).join('') || '<tr><td colspan="4" class="empty">Add ingredients first.</td></tr>'}
      </tbody></table></div></div>
      <div class="card"><h2>Correct stock</h2><p class="muted">Use this for opening stock, a physical count difference, spoilage or a return. History is never overwritten.</p>
        <div class="row"><div><label>Ingredient</label><select id="ai"><option value="">Choose…</option>${ingredientOptions('')}</select></div>
        <div><label>Type</label><select id="ak">${opt('opening', 'Opening stock (+)')}${opt('adjustment', 'Count difference (+/−)')}${opt('wastage', 'Spoiled / wasted (−)')}${opt('return', 'Returned to supplier (−)')}</select></div></div>
        <div class="row"><div><label>Quantity</label><input id="aq" inputmode="decimal" placeholder="e.g. 5 or -2"></div><div id="costWrap"><label>Cost per unit ₹ (opening)</label><input id="ac" inputmode="decimal"></div></div>
        <label>Reason</label><input id="an" placeholder="e.g. monthly count">
        <div class="actions"><button class="btn primary" id="aBtn">Save</button></div></div>`;
    const kind = $('#ak', main);
    const sync = () => { $('#costWrap', main).style.display = kind.value === 'opening' ? '' : 'none'; };
    kind.onchange = sync; sync();
    $('#aBtn', main).onclick = (ev) => act(ev.target, async () => {
      const body = { ingredient_id: Number($('#ai', main).value), kind: kind.value, qty: num($('#aq', main).value), note: $('#an', main).value };
      if (!body.ingredient_id || !body.qty) throw new Error('Choose an ingredient and enter a quantity.');
      if (kind.value === 'opening' && $('#ac', main).value) body.unit_cost_paise = toPaise($('#ac', main).value);
      await api('POST', '/api/stock/adjust', body);
      toast('Stock updated ✓'); render();
    });
  },
};

// Goods received (supplier bill) ──────────────────────────────────────────────
SCREENS.grn = {
  title: 'Goods received',
  async render(main, params) {
    const recent = await api('GET', '/api/grn');
    const dkey = 'grn';
    const fromPo = params.po ? (await api('GET', '/api/purchase-orders')).find((p) => p.id === params.po) : null;
    let g = Draft.get(dkey) || { supplier_id: fromPo?.supplier_id || '', day: today(), bill_no: '', po_id: fromPo?.id || '',
      lines: fromPo ? fromPo.lines.map((l) => ({ ingredient_id: l.ingredient_id, qty: String(l.qty), rate: l.est_unit_cost_paise ? String(l.est_unit_cost_paise / 100) : '' })) : [{ ingredient_id: '', qty: '', rate: '' }] };
    const save = () => Draft.set(dkey, g);
    const total = () => g.lines.reduce((a, l) => a + Math.round((num(l.qty) || 0) * toPaise(l.rate)), 0);
    const paint = () => {
      main.innerHTML = `
        <div class="card"><h2>Enter a supplier bill</h2><p class="muted">Stock goes up and average cost updates automatically.</p>
          ${g.po_id ? '<div class="banner info">Receiving against a purchase order.</div>' : ''}
          <div class="row"><div><label>Supplier</label><select data-g="supplier_id"><option value="">Choose…</option>${supplierOptions(g.supplier_id)}</select></div>
          <div><label>Bill date</label><input type="date" data-g="day" value="${esc(g.day)}" max="${today()}"></div><div><label>Bill no.</label><input data-g="bill_no" value="${esc(g.bill_no)}"></div></div>
          <h3>Items</h3>${g.lines.map((l, i) => `<div class="line"><div class="row"><select data-i="${i}" data-f="ingredient_id"><option value="">Ingredient…</option>${ingredientOptions(l.ingredient_id)}</select></div>
            <div class="grid3"><div><label>Qty${l.ingredient_id ? ' (' + esc(ingredientById(l.ingredient_id)?.unit) + ')' : ''}</label><input inputmode="decimal" data-i="${i}" data-f="qty" value="${esc(l.qty)}"></div>
            <div><label>Rate ₹/unit</label><input inputmode="decimal" data-i="${i}" data-f="rate" value="${esc(l.rate)}"></div>
            <div><label>Amount</label><div style="padding-top:10px"><b>${rs(Math.round((num(l.qty) || 0) * toPaise(l.rate)))}</b> <button class="btn small danger" data-del="${i}" aria-label="Remove">✕</button></div></div></div></div>`).join('')}
          <button class="btn small" id="addLine">+ Add item</button>
          <p class="right">Bill total: <b class="stat" id="tot">${rs(total())}</b></p>
          <div class="actions"><button class="btn" id="clearBtn">Clear</button><button class="btn primary" id="saveBtn">Save bill</button></div></div>
        <div class="card"><h2>Last 30 days</h2>${recent.length ? `<div class="table-wrap"><table><thead><tr><th>Date</th><th>Supplier</th><th>Item</th><th class="num">Qty</th><th class="num">Amount</th></tr></thead><tbody>
          ${recent.slice(0, 60).map((r) => `<tr><td>${fmtDate(r.day)}</td><td>${esc(r.supplier)}${r.bill_no ? `<div class="muted">#${esc(r.bill_no)}</div>` : ''}</td><td>${esc(r.ingredient)}</td><td class="num">${fq(r.qty)} ${esc(r.unit)}</td><td class="num">${rs(r.line_total_paise)}</td></tr>`).join('')}</tbody></table></div>` : '<div class="empty">No bills yet.</div>'}</div>`;
      $$('[data-g]', main).forEach((el) => el.addEventListener('change', () => { g[el.dataset.g] = el.dataset.g === 'supplier_id' ? Number(el.value) : el.value; save(); }));
      $$('[data-f]', main).forEach((el) => el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', () => {
        g.lines[el.dataset.i][el.dataset.f] = el.dataset.f === 'ingredient_id' ? Number(el.value) : el.value; save();
        if (el.tagName === 'SELECT') paint(); else $('#tot', main).textContent = rs(total());
      }));
      $$('[data-del]', main).forEach((b) => (b.onclick = () => { g.lines.splice(Number(b.dataset.del), 1); save(); paint(); }));
      $('#addLine', main).onclick = () => { g.lines.push({ ingredient_id: '', qty: '', rate: '' }); save(); paint(); };
      $('#clearBtn', main).onclick = () => { if (confirmBox('Clear this bill?')) { Draft.clear(dkey); go('grn'); } };
      $('#saveBtn', main).onclick = (ev) => act(ev.target, async () => {
        const lines = g.lines.filter((l) => l.ingredient_id).map((l) => ({ ingredient_id: Number(l.ingredient_id), qty: num(l.qty), unit_cost_paise: toPaise(l.rate) }));
        if (!g.supplier_id) throw new Error('Choose the supplier.');
        if (!lines.length || lines.some((l) => !(l.qty > 0))) throw new Error('Every item needs a quantity.');
        if (lines.some((l) => !l.unit_cost_paise) && !confirmBox('Some items have no rate (₹0). Save anyway?')) return;
        const r = await api('POST', '/api/grn', { supplier_id: g.supplier_id, day: g.day, bill_no: g.bill_no || null, po_id: g.po_id || null, lines });
        Draft.clear(dkey); toast(`Bill saved: ${rs(r.total_paise)} ✓`); go('grn');
      });
    };
    paint();
  },
};

// Purchase orders ─────────────────────────────────────────────────────────────
SCREENS.po = {
  title: 'Purchase orders',
  async render(main) {
    const pos = await api('GET', '/api/purchase-orders');
    const dkey = 'po';
    let p = Draft.get(dkey) || { supplier_id: '', expected_date: addDays(today(), 1), lines: [{ ingredient_id: '', qty: '', rate: '' }] };
    const save = () => Draft.set(dkey, p);
    const paint = () => {
      main.innerHTML = `
        <div class="card"><h2>New purchase order</h2>
          <div class="row"><div><label>Supplier</label><select data-g="supplier_id"><option value="">Choose…</option>${supplierOptions(p.supplier_id)}</select></div><div><label>Needed by</label><input type="date" data-g="expected_date" value="${esc(p.expected_date)}"></div></div>
          ${p.lines.map((l, i) => `<div class="row" style="margin-top:8px"><select data-i="${i}" data-f="ingredient_id"><option value="">Ingredient…</option>${ingredientOptions(l.ingredient_id)}</select><input inputmode="decimal" data-i="${i}" data-f="qty" value="${esc(l.qty)}" placeholder="Qty" style="max-width:100px"><input inputmode="decimal" data-i="${i}" data-f="rate" value="${esc(l.rate)}" placeholder="₹/unit" style="max-width:100px"><button class="btn small danger" data-del="${i}">✕</button></div>`).join('')}
          <button class="btn small" id="addLine" style="margin-top:8px">+ Add item</button>
          <div class="actions"><button class="btn" data-status="draft">Save draft</button><button class="btn primary" data-status="ordered">Mark as ordered</button></div></div>
        ${pos.map((o) => `<div class="card"><div class="line-head"><b>${esc(o.supplier)}</b><span class="badge ${o.status === 'received' ? '' : o.status === 'cancelled' ? 'grey' : o.status === 'ordered' ? 'blue' : 'amber'}">${esc(o.status)}</span></div>
          <p class="muted">Ordered ${fmtDate(o.order_date)}${o.expected_date ? ' · needed ' + fmtDate(o.expected_date) : ''}</p>
          <table><tbody>${o.lines.map((l) => `<tr><td>${esc(l.ingredient)}</td><td class="num">${fq(l.qty)} ${esc(l.unit)}</td></tr>`).join('')}</tbody></table>
          ${['draft', 'ordered'].includes(o.status) ? `<div class="actions">${o.status === 'draft' ? `<button class="btn small" data-po="${o.id}" data-to="ordered">Mark ordered</button>` : ''}<a class="btn small primary" href="#/grn?po=${o.id}">Receive goods</a><button class="btn small danger" data-po="${o.id}" data-to="cancelled">Cancel</button></div>` : ''}</div>`).join('')}`;
      $$('[data-g]', main).forEach((el) => el.addEventListener('change', () => { p[el.dataset.g] = el.value; save(); }));
      $$('[data-f]', main).forEach((el) => el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', () => { p.lines[el.dataset.i][el.dataset.f] = el.value; save(); }));
      $$('[data-del]', main).forEach((b) => (b.onclick = () => { p.lines.splice(Number(b.dataset.del), 1); save(); paint(); }));
      $('#addLine', main).onclick = () => { p.lines.push({ ingredient_id: '', qty: '', rate: '' }); save(); paint(); };
      $$('[data-status]', main).forEach((b) => (b.onclick = () => act(b, async () => {
        const lines = p.lines.filter((l) => l.ingredient_id && num(l.qty) > 0).map((l) => ({ ingredient_id: Number(l.ingredient_id), qty: num(l.qty), est_unit_cost_paise: toPaise(l.rate) }));
        if (!p.supplier_id || !lines.length) throw new Error('Choose a supplier and at least one item.');
        await api('POST', '/api/purchase-orders', { supplier_id: Number(p.supplier_id), expected_date: p.expected_date, lines, status: b.dataset.status });
        Draft.clear(dkey); toast('Purchase order saved ✓'); render();
      })));
      $$('[data-po]', main).forEach((b) => (b.onclick = () => act(b, async () => {
        if (b.dataset.to === 'cancelled' && !confirmBox('Cancel this purchase order?')) return;
        await api('POST', `/api/purchase-orders/${b.dataset.po}/status`, { status: b.dataset.to }); render();
      })));
    };
    paint();
  },
};

// What to buy (raw-material plan) ─────────────────────────────────────────────
SCREENS.buylist = {
  title: 'What to buy',
  async render(main, params) {
    const day = params.day || addDays(today(), 1);
    const plan = await api('GET', `/api/raw-material-plan?date=${day}`);
    const noRecipe = plan.products_without_recipe.map((id) => productById(id)?.name).filter(Boolean);
    const toBuy = plan.lines.filter((l) => l.suggested_buy > 0);
    main.innerHTML = `
      <div class="card"><div class="row"><div><label>Production date</label><input type="date" id="dayPick" value="${day}"></div></div>
        <p class="muted">Based on the shops' orders (or the forecast where a shop has not ordered), recipes, current stock and ${'1'} day of safety stock.</p>
        ${noRecipe.length ? `<div class="banner warn">No recipe yet for: ${noRecipe.map(esc).join(', ')} — their ingredients are not counted.</div>` : ''}</div>
      <div class="card"><h2>Ingredients</h2>${plan.lines.length ? `<div class="table-wrap"><table><thead><tr><th>Ingredient</th><th class="num">Needed</th><th class="num">In stock</th><th class="num">Buy</th><th class="num">Est. ₹</th></tr></thead><tbody>
        ${plan.lines.map((l) => `<tr><td>${esc(l.ingredient)}${l.shortfall_qty > 0 ? ' <span class="badge rose">short</span>' : ''}${l.reason !== 'needed for production' ? `<div class="muted">${esc(l.reason)}</div>` : ''}</td><td class="num">${fq(l.required_qty)}</td><td class="num">${fq(l.stock_qty)}</td><td class="num"><b>${l.suggested_buy ? fq(l.suggested_buy) + ' ' + esc(l.unit) : '—'}</b></td><td class="num">${l.est_cost_paise ? rs(l.est_cost_paise) : ''}</td></tr>`).join('')}
        </tbody></table></div>` : '<div class="empty">Nothing needed — or no recipes/orders yet.</div>'}</div>
      ${toBuy.length && isRole('owner', 'ordering') ? `<div class="card"><h2>Make a purchase order</h2><div class="row"><div><label>Supplier</label><select id="sup"><option value="">Choose…</option>${supplierOptions('')}</select></div></div>
        <div class="actions"><button class="btn primary" id="poBtn">Create order for ${toBuy.length} item(s)</button></div></div>` : ''}`;
    bindShopDate(main, 'buylist', params);
    const poBtn = $('#poBtn', main);
    if (poBtn) poBtn.onclick = () => act(poBtn, async () => {
      const sup = Number($('#sup', main).value); if (!sup) throw new Error('Choose a supplier.');
      const lines = toBuy.map((l) => ({ ingredient_id: l.ingredient_id, qty: l.suggested_buy, est_unit_cost_paise: Math.round(ingredientById(l.ingredient_id)?.avg_cost_paise || 0) }));
      await api('POST', '/api/purchase-orders', { supplier_id: sup, expected_date: day, lines, status: 'draft' });
      toast('Draft purchase order created ✓'); go('po');
    });
  },
};

// Customer (advance) orders ───────────────────────────────────────────────────
SCREENS.advance = {
  title: 'Customer orders',
  async render(main, params) {
    const shop = Number(params.shop || S.session.user.shop_id || retailShops()[0]?.id);
    const list = await api('GET', `/api/advance-orders?from=${addDays(today(), -1)}&to=${addDays(today(), 60)}${role() === 'shop' ? '' : ''}`);
    const canCreate = isRole('owner', 'shop', 'ordering');
    const dkey = 'advance';
    let o = Draft.get(dkey) || { customer_name: '', phone: '', delivery_date: addDays(today(), 1), delivery_time: '', advance: '', note: '', lines: [{ product_id: '', custom_item: '', qty: '1', price: '' }] };
    const save = () => Draft.set(dkey, o);
    const next = { placed: 'confirmed', confirmed: 'ready', ready: 'delivered' };
    const paint = () => {
      main.innerHTML = `
        ${canCreate ? `<details class="card" ${o.customer_name ? 'open' : ''}><summary><b>+ New customer order</b></summary>
          ${shopPicker(shop)}
          <div class="row"><div><label>Customer name</label><input data-g="customer_name" value="${esc(o.customer_name)}"></div><div><label>Phone</label><input data-g="phone" inputmode="tel" value="${esc(o.phone)}"></div></div>
          <div class="row"><div><label>Delivery date</label><input type="date" data-g="delivery_date" value="${esc(o.delivery_date)}" min="${today()}"></div><div><label>Time</label><input type="time" data-g="delivery_time" value="${esc(o.delivery_time)}"></div></div>
          <h3>Items</h3>${o.lines.map((l, i) => `<div class="line"><select data-i="${i}" data-f="product_id"><option value="">Custom item (type below)</option>${productOptions(l.product_id)}</select>
            ${!l.product_id ? `<input data-i="${i}" data-f="custom_item" value="${esc(l.custom_item)}" placeholder="e.g. 2 kg photo cake, pineapple" style="margin-top:6px">` : ''}
            <div class="grid3"><div><label>Qty</label><input inputmode="decimal" data-i="${i}" data-f="qty" value="${esc(l.qty)}"></div><div><label>Price ₹ (each)</label><input inputmode="decimal" data-i="${i}" data-f="price" value="${esc(l.price)}"></div><div><label>&nbsp;</label><button class="btn small danger" data-del="${i}">Remove</button></div></div></div>`).join('')}
          <button class="btn small" id="addLine">+ Add item</button>
          <div class="row"><div><label>Advance paid ₹</label><input inputmode="decimal" data-g="advance" value="${esc(o.advance)}"></div></div>
          <label>Note</label><textarea data-g="note">${esc(o.note)}</textarea>
          <div class="actions"><button class="btn primary" id="saveBtn">Save order</button></div></details>` : ''}
        ${list.length ? list.map((a) => `<div class="card"><div class="line-head"><b>${esc(a.customer_name)}</b><span class="badge ${a.status === 'delivered' ? '' : a.status === 'cancelled' ? 'grey' : a.status === 'ready' ? 'blue' : 'amber'}">${esc(a.status)}</span></div>
          <p class="muted">${fmtDate(a.delivery_date)}${a.delivery_time ? ' ' + esc(a.delivery_time) : ''} · ${esc(a.shop)}${a.phone ? ` · <a href="tel:${esc(a.phone)}">${esc(a.phone)}</a>` : ''}${a.advance_paid_paise ? ' · advance ' + rs(a.advance_paid_paise) : ''}</p>
          <ul>${a.lines.map((l) => `<li>${fq(l.qty)} × ${esc(l.product || l.custom_item)}${l.price_paise ? ' @ ' + rs(l.price_paise) : ''}</li>`).join('')}</ul>${a.note ? `<p class="muted">${esc(a.note)}</p>` : ''}
          ${next[a.status] ? `<div class="actions"><button class="btn small primary" data-ao="${a.id}" data-to="${next[a.status]}">Mark ${next[a.status]}</button>${a.status !== 'delivered' ? `<button class="btn small danger" data-ao="${a.id}" data-to="cancelled">Cancel</button>` : ''}</div>` : ''}</div>`).join('') : '<div class="empty">No upcoming customer orders.</div>'}`;
      const sp = $('#shopPick', main); if (sp) sp.onchange = () => go('advance', { shop: sp.value });
      $$('[data-g]', main).forEach((el) => el.addEventListener('input', () => { o[el.dataset.g] = el.value; save(); }));
      $$('[data-f]', main).forEach((el) => el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', () => { o.lines[el.dataset.i][el.dataset.f] = el.value; save(); if (el.tagName === 'SELECT') paint(); }));
      $$('[data-del]', main).forEach((b) => (b.onclick = () => { o.lines.splice(Number(b.dataset.del), 1); save(); paint(); }));
      const al = $('#addLine', main); if (al) al.onclick = () => { o.lines.push({ product_id: '', custom_item: '', qty: '1', price: '' }); save(); paint(); };
      const sb = $('#saveBtn', main);
      if (sb) sb.onclick = () => act(sb, async () => {
        const lines = o.lines.filter((l) => l.product_id || l.custom_item).map((l) => ({ product_id: l.product_id ? Number(l.product_id) : null, custom_item: l.product_id ? null : l.custom_item, qty: num(l.qty) || 1, price_paise: toPaise(l.price) }));
        if (!o.customer_name.trim() || !lines.length) throw new Error('Enter the customer name and at least one item.');
        await api('POST', '/api/advance-orders', { shop_id: shop, customer_name: o.customer_name, phone: o.phone, delivery_date: o.delivery_date, delivery_time: o.delivery_time || null, advance_paid_paise: toPaise(o.advance), note: o.note, lines });
        Draft.clear(dkey); toast('Customer order saved ✓'); render();
      });
      $$('[data-ao]', main).forEach((b) => (b.onclick = () => act(b, async () => {
        if (b.dataset.to === 'cancelled' && !confirmBox('Cancel this customer order?')) return;
        await api('POST', `/api/advance-orders/${b.dataset.ao}/status`, { status: b.dataset.to }); render();
      })));
    };
    paint();
  },
};

// Cash & expenses ─────────────────────────────────────────────────────────────
SCREENS.cash = {
  title: 'Cash & expenses',
  async render(main, params) {
    const shop = Number(params.shop || S.session.user.shop_id || retailShops()[0]?.id);
    const day = params.day || today();
    const data = await api('GET', `/api/daily-cash?shop_id=${shop}&day=${day}`);
    const dkey = `cash:${shop}:${day}`;
    const c = data.cash;
    const notes = c?.closing_notes ? JSON.parse(c.closing_notes) : {};
    let f = Draft.get(dkey) || {
      opening: c ? c.opening_paise / 100 : '', upi: c ? c.upi_paise / 100 : '', card: c ? c.card_paise / 100 : '',
      credit: c ? c.credit_sales_paise / 100 : '', retained: c ? c.cash_retained_paise / 100 : '', walk_ins: c ? c.walk_ins : '', note: c?.note || '', notes,
    };
    const save = () => Draft.set(dkey, f);
    const closing = () => DENOMS.reduce((a, d) => a + d * (parseInt(f.notes[d], 10) || 0), 0) * 100;
    const expTotal = data.expenses.reduce((a, e) => a + e.amount_paise, 0);
    main.innerHTML = `
      <div class="card"><div class="row">${shopPicker(shop)}<div><label>Date</label><input type="date" id="dayPick" value="${day}" max="${today()}"></div></div></div>
      <div class="card"><h2>Cash</h2>
        <label>Opening cash ₹</label><input inputmode="decimal" data-f="opening" value="${esc(f.opening)}">
        <h3>Closing cash — count the notes</h3><div class="denoms">${DENOMS.map((d) => `<div><label>₹${d} ×</label><input inputmode="numeric" data-n="${d}" value="${esc(f.notes[d] ?? '')}"></div>`).join('')}</div>
        <p>Closing cash: <b class="stat" id="closeTot">${rs(closing())}</b></p>
        <div class="grid2"><div><label>UPI received ₹</label><input inputmode="decimal" data-f="upi" value="${esc(f.upi)}"></div><div><label>Card ₹</label><input inputmode="decimal" data-f="card" value="${esc(f.card)}"></div>
        <div><label>Credit sales ₹</label><input inputmode="decimal" data-f="credit" value="${esc(f.credit)}"></div><div><label>Cash handed over / retained ₹</label><input inputmode="decimal" data-f="retained" value="${esc(f.retained)}"></div>
        <div><label>Customers (walk-ins)</label><input inputmode="numeric" data-f="walk_ins" value="${esc(f.walk_ins)}"></div></div>
        <label>Note</label><textarea data-f="note">${esc(f.note)}</textarea>
        <div class="actions"><button class="btn primary" id="saveCash">Save cash</button></div></div>
      ${data.check ? `<div class="card"><h2>Cash check</h2><div class="row"><div><div class="muted">Counted sales say</div><div class="stat">${rs(data.check.expected_sales_paise)}</div></div><div><div class="muted">Money collected</div><div class="stat">${rs(data.check.collected_paise)}</div></div>
        <div><div class="muted">Difference</div><div class="stat" style="color:${data.check.collected_paise - data.check.expected_sales_paise < -10000 ? 'var(--rose)' : 'inherit'}">${rs(data.check.collected_paise - data.check.expected_sales_paise)}</div></div></div>
        <p class="muted">Collected = closing − opening + handed over + UPI + card + credit + cash expenses. Needs the closing count submitted.</p></div>` : ''}
      <div class="card"><h2>Expenses <span class="muted">${rs(expTotal)}</span></h2>
        ${data.expenses.length ? `<table><tbody>${data.expenses.map((e) => `<tr><td>${esc(e.category)}${e.description ? `<div class="muted">${esc(e.description)}</div>` : ''}</td><td>${esc(e.paid_from)}</td><td class="num">${rs(e.amount_paise)}</td><td><button class="btn small danger" data-del="${e.id}" aria-label="Remove">✕</button></td></tr>`).join('')}</tbody></table>` : '<div class="empty">No expenses.</div>'}
        <h3>Add expense</h3><div class="row"><div><label>Category</label><select id="ec">${EXPENSE_CATEGORIES.map((x) => opt(x, x)).join('')}</select></div><div><label>Amount ₹</label><input id="ea" inputmode="decimal"></div><div><label>Paid from</label><select id="ep">${opt('cash', 'Cash')}${opt('upi', 'UPI')}${opt('bank', 'Bank')}</select></div></div>
        <label>Description</label><input id="ed"><div class="actions"><button class="btn" id="addExp">Add expense</button></div></div>`;
    bindShopDate(main, 'cash', params);
    $$('[data-f]', main).forEach((el) => el.addEventListener('input', () => { f[el.dataset.f] = el.value; save(); }));
    $$('[data-n]', main).forEach((el) => el.addEventListener('input', () => { f.notes[el.dataset.n] = el.value; save(); $('#closeTot', main).textContent = rs(closing()); }));
    $('#saveCash', main).onclick = (ev) => act(ev.target, async () => {
      const r = await api('PUT', '/api/daily-cash', {
        shop_id: shop, day, opening_paise: toPaise(f.opening), closing_paise: closing(), closing_notes: f.notes, upi_paise: toPaise(f.upi), card_paise: toPaise(f.card),
        credit_sales_paise: toPaise(f.credit), cash_retained_paise: toPaise(f.retained), walk_ins: parseInt(f.walk_ins, 10) || 0, note: f.note,
      }, { queue: `Cash ${fmtDate(day)}` });
      if (r) { Draft.clear(dkey); toast('Cash saved ✓'); render(); }
    });
    $('#addExp', main).onclick = (ev) => act(ev.target, async () => {
      const amount = toPaise($('#ea', main).value); if (!amount) throw new Error('Enter the amount.');
      await api('POST', '/api/expenses', { shop_id: shop, day, category: $('#ec', main).value, amount_paise: amount, paid_from: $('#ep', main).value, description: $('#ed', main).value });
      toast('Expense added ✓'); render();
    });
    $$('[data-del]', main).forEach((b) => (b.onclick = () => act(b, async () => { if (!confirmBox('Remove this expense?')) return; await api('DELETE', `/api/expenses/${b.dataset.del}`); render(); })));
  },
};

// Reports ─────────────────────────────────────────────────────────────────────
SCREENS.reports = {
  title: 'Reports',
  async render(main, params) {
    const to = params.to || today();
    const from = params.from || addDays(to, -6);
    const owner = isRole('owner');
    const [sales, cash, costing] = await Promise.all([
      api('GET', `/api/reports/sales?from=${from}&to=${to}`),
      owner ? api('GET', `/api/reports/cash-check?from=${from}&to=${to}`) : [],
      owner ? api('GET', '/api/reports/costing') : [],
    ]);
    const byProd = new Map();
    for (const r of sales) {
      const k = r.product_id; const p = byProd.get(k) || { product: r.product, sold: 0, value: 0, wasted: 0, avail: 0, soldOut: 0 };
      p.sold += r.sold; p.value += r.sales_value_paise; p.wasted += r.wasted; p.avail += r.carried_in + r.received; p.soldOut += r.sold_out ? 1 : 0;
      byProd.set(k, p);
    }
    const rows = [...byProd.values()].sort((a, b) => b.value - a.value);
    const totalV = rows.reduce((a, r) => a + r.value, 0), totalW = rows.reduce((a, r) => a + r.wasted, 0), totalA = rows.reduce((a, r) => a + r.avail, 0);
    const csv = () => {
      const lines = [['date', 'shop', 'product', 'received', 'carried_in', 'leftover', 'wasted', 'sold', 'sold_out_at', 'sales_value_rs']].concat(
        sales.map((r) => [r.day, shopName(r.shop_id), r.product, r.received, r.carried_in, r.leftover, r.wasted, r.sold, r.sold_out_at || '', (r.sales_value_paise / 100).toFixed(2)]));
      const blob = new Blob([lines.map((l) => l.map((x) => `"${String(x ?? '').replace(/"/g, '""')}"`).join(',')).join('\n')], { type: 'text/csv' });
      const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `akshay-sales-${from}-to-${to}.csv`; a.click();
    };
    main.innerHTML = `
      <div class="card"><div class="row"><div><label>From</label><input type="date" id="from" value="${from}"></div><div><label>To</label><input type="date" id="to" value="${to}" max="${today()}"></div></div>
        <div class="row" style="margin-top:12px"><div><div class="muted">Sales (counted)</div><div class="stat">${rs(totalV)}</div></div><div><div class="muted">Wastage</div><div class="stat">${totalA ? ((totalW / totalA) * 100).toFixed(1) : 0}%</div></div></div>
        <div class="actions"><button class="btn small" id="csv">Download CSV</button></div></div>
      <div class="card"><h2>By product</h2>${rows.length ? `<div class="table-wrap"><table><thead><tr><th>Product</th><th class="num">Sold</th><th class="num">Value</th><th class="num">Waste %</th><th class="num">Sold out</th></tr></thead><tbody>
        ${rows.map((r) => `<tr><td>${esc(r.product)}</td><td class="num">${fq(r.sold)}</td><td class="num">${rs(r.value)}</td><td class="num">${r.avail ? ((r.wasted / r.avail) * 100).toFixed(0) : 0}%</td><td class="num">${r.soldOut ? r.soldOut + ' d' : ''}</td></tr>`).join('')}</tbody></table></div>` : '<div class="empty">No submitted closing counts in this period.</div>'}</div>
      ${owner ? `<div class="card"><h2>Cash check</h2>${cash.length ? `<div class="table-wrap"><table><thead><tr><th>Date</th><th>Shop</th><th class="num">Sales say</th><th class="num">Collected</th><th class="num">Diff</th></tr></thead><tbody>
        ${cash.map((c) => `<tr><td>${fmtDate(c.day)}</td><td>${esc(shopName(c.shop_id))}</td><td class="num">${rs(c.expected_sales_paise)}</td><td class="num">${rs(c.collected_paise)}</td><td class="num" style="color:${c.difference_paise < -10000 ? 'var(--rose)' : 'inherit'}">${rs(c.difference_paise)}</td></tr>`).join('')}</tbody></table></div>` : '<div class="empty">No cash entries.</div>'}</div>
      <div class="card"><h2>Cost & margin per piece</h2>${costing.length ? `<div class="table-wrap"><table><thead><tr><th>Product</th><th class="num">Price</th><th class="num">Material</th><th class="num">Margin</th></tr></thead><tbody>
        ${costing.map((c) => `<tr><td>${esc(c.name)}</td><td class="num">${rs(c.price_paise)}</td><td class="num">${rs(c.material_cost_paise)}</td><td class="num">${c.margin_pct ?? '—'}%</td></tr>`).join('')}</tbody></table></div><p class="muted">Material cost only (ingredients at average purchase cost, incl. recipe scrap). Margin is on price before GST.</p>` : '<div class="empty">Add recipes to see costs.</div>'}</div>` : ''}`;
    $('#from', main).onchange = (e) => go('reports', { from: e.target.value, to });
    $('#to', main).onchange = (e) => go('reports', { from, to: e.target.value });
    $('#csv', main).onclick = csv;
  },
};

// Products (owner) ────────────────────────────────────────────────────────────
SCREENS.products = {
  title: 'Products',
  async render(main, params) {
    await loadMasters();
    const edit = params.id ? productById(params.id) : null;
    const p = edit || { name: '', category_id: S.masters.categories[0]?.id, unit: 'pcs', price_paise: 0, gst_rate: 5, shelf_life_days: 1, order_multiple: 1, sold_at_shops: 1, active: 1 };
    main.innerHTML = `
      <div class="card"><h2>${edit ? 'Edit ' + esc(edit.name) : 'Add product'}</h2>
        <form id="pf"><label>Name</label><input name="name" required value="${esc(p.name)}">
        <div class="row"><div><label>Category</label><select name="category_id">${S.masters.categories.map((c) => opt(c.id, c.name, p.category_id)).join('')}</select></div>
        <div><label>Unit</label><select name="unit">${['pcs', 'kg', 'litre', 'packet', 'dozen', 'tray', 'box'].map((u) => opt(u, u, p.unit)).join('')}</select></div></div>
        <div class="row"><div><label>Selling price ₹ (incl. GST)</label><input name="price" inputmode="decimal" value="${p.price_paise / 100}"></div><div><label>GST %</label><input name="gst_rate" inputmode="decimal" value="${p.gst_rate}"></div></div>
        <div class="row"><div><label>Keeps for (days)</label><input name="shelf_life_days" inputmode="numeric" value="${p.shelf_life_days}"></div><div><label>Order in multiples of</label><input name="order_multiple" inputmode="decimal" value="${p.order_multiple}"></div></div>
        <label class="check"><input type="checkbox" name="sold_at_shops" ${p.sold_at_shops ? 'checked' : ''}> Sold in the shops (counted at closing)</label>
        <label class="check"><input type="checkbox" name="active" ${p.active ? 'checked' : ''}> Active</label>
        <div class="actions">${edit ? '<a class="btn" href="#/products">Cancel</a>' : ''}<button class="btn primary">Save product</button></div></form>
        <p class="muted">"Keeps for" over 1 day means leftovers carry over to the next day's count (e.g. plum cake). 1 day means leftovers must be counted as wastage.</p></div>
      <div class="card"><h2>All products (${S.masters.products.length})</h2><div class="table-wrap"><table><thead><tr><th>Name</th><th class="num">Price</th><th>Keeps</th><th></th></tr></thead><tbody>
        ${S.masters.products.map((x) => `<tr><td>${esc(x.name)}${x.active ? '' : ' <span class="badge grey">inactive</span>'}</td><td class="num">${rs(x.price_paise)}</td><td>${x.shelf_life_days} d</td><td><a class="btn small" href="#/products?id=${x.id}">Edit</a></td></tr>`).join('')}</tbody></table></div>
        <h3>Add a category</h3><div class="row"><input id="newCat" placeholder="e.g. Cakes"><button class="btn small" id="catBtn">Add</button></div></div>`;
    $('#pf', main).onsubmit = (ev) => { ev.preventDefault(); act($('button.primary', ev.target), async () => {
      const f = new FormData(ev.target);
      await api('POST', '/api/products', { id: edit?.id, name: f.get('name'), category_id: Number(f.get('category_id')), unit: f.get('unit'), price_paise: toPaise(f.get('price')),
        gst_rate: num(f.get('gst_rate')) ?? 0, shelf_life_days: parseInt(f.get('shelf_life_days'), 10) || 1, order_multiple: num(f.get('order_multiple')) || 1,
        sold_at_shops: f.get('sold_at_shops') === 'on', active: f.get('active') === 'on' });
      toast('Product saved ✓'); go('products');
    }); };
    $('#catBtn', main).onclick = (ev) => act(ev.target, async () => { const n = $('#newCat', main).value.trim(); if (!n) return; await api('POST', '/api/categories', { name: n }); toast('Category added'); render(); });
  },
};

// Ingredients & suppliers ─────────────────────────────────────────────────────
SCREENS.suppliers = {
  title: 'Ingredients & suppliers',
  async render(main, params) {
    await loadMasters();
    const ing = params.ing ? ingredientById(params.ing) : null;
    const sup = params.sup ? S.masters.suppliers.find((s) => s.id === Number(params.sup)) : null;
    const i = ing || { name: '', unit: 'kg', reorder_level: 0, reorder_qty: 0, lead_time_days: 1, active: 1 };
    const s = sup || { name: '', phone: '', gstin: '', address: '', active: 1 };
    main.innerHTML = `
      <div class="card"><h2>${ing ? 'Edit ' + esc(ing.name) : 'Add ingredient'}</h2><form id="if">
        <div class="row"><div><label>Name</label><input name="name" required value="${esc(i.name)}"></div><div><label>Unit</label><select name="unit">${['kg', 'g', 'litre', 'ml', 'pcs', 'packet', 'tray', 'box', 'dozen'].map((u) => opt(u, u, i.unit)).join('')}</select></div></div>
        <div class="row"><div><label>Reorder when stock ≤</label><input name="reorder_level" inputmode="decimal" value="${i.reorder_level}"></div><div><label>Usual order qty</label><input name="reorder_qty" inputmode="decimal" value="${i.reorder_qty}"></div><div><label>Delivery days</label><input name="lead_time_days" inputmode="numeric" value="${i.lead_time_days}"></div></div>
        <label class="check"><input type="checkbox" name="active" ${i.active ? 'checked' : ''}> Active</label>
        <div class="actions">${ing ? '<a class="btn" href="#/suppliers">Cancel</a>' : ''}<button class="btn primary">Save ingredient</button></div></form></div>
      <div class="card"><h2>Ingredients</h2><table><tbody>${(S.masters.ingredients || []).map((x) => `<tr><td>${esc(x.name)}${x.active ? '' : ' <span class="badge grey">inactive</span>'}</td><td>${esc(x.unit)}</td><td class="num">≤ ${fq(x.reorder_level)}</td><td><a class="btn small" href="#/suppliers?ing=${x.id}">Edit</a></td></tr>`).join('') || '<tr><td class="empty">None yet.</td></tr>'}</tbody></table></div>
      <div class="card"><h2>${sup ? 'Edit ' + esc(sup.name) : 'Add supplier'}</h2><form id="sf">
        <div class="row"><div><label>Name</label><input name="name" required value="${esc(s.name)}"></div><div><label>Phone</label><input name="phone" inputmode="tel" value="${esc(s.phone || '')}"></div></div>
        <div class="row"><div><label>GSTIN</label><input name="gstin" value="${esc(s.gstin || '')}"></div></div><label>Address</label><textarea name="address">${esc(s.address || '')}</textarea>
        <label class="check"><input type="checkbox" name="active" ${s.active ? 'checked' : ''}> Active</label>
        <div class="actions">${sup ? '<a class="btn" href="#/suppliers">Cancel</a>' : ''}<button class="btn primary">Save supplier</button></div></form></div>
      <div class="card"><h2>Suppliers</h2><div id="bal" class="muted">Loading balances…</div></div>`;
    $('#if', main).onsubmit = (ev) => { ev.preventDefault(); act($('button.primary', ev.target), async () => {
      const f = new FormData(ev.target);
      await api('POST', '/api/ingredients', { id: ing?.id, name: f.get('name'), unit: f.get('unit'), reorder_level: num(f.get('reorder_level')) || 0, reorder_qty: num(f.get('reorder_qty')) || 0, lead_time_days: parseInt(f.get('lead_time_days'), 10) || 1, active: f.get('active') === 'on' });
      toast('Ingredient saved ✓'); go('suppliers');
    }); };
    $('#sf', main).onsubmit = (ev) => { ev.preventDefault(); act($('button.primary', ev.target), async () => {
      const f = new FormData(ev.target);
      await api('POST', '/api/suppliers', { id: sup?.id, name: f.get('name'), phone: f.get('phone'), gstin: f.get('gstin'), address: f.get('address'), active: f.get('active') === 'on' });
      toast('Supplier saved ✓'); go('suppliers');
    }); };
    const bal = await api('GET', '/api/suppliers/balances');
    $('#bal', main).outerHTML = `<table><thead><tr><th>Supplier</th><th class="num">Billed</th><th class="num">Paid</th><th class="num">Due</th><th></th></tr></thead><tbody>
      ${bal.map((b) => `<tr><td>${esc(b.name)}</td><td class="num">${rs(b.billed_paise)}</td><td class="num">${rs(b.paid_paise)}</td><td class="num"><b>${rs(b.balance_paise)}</b></td><td><a class="btn small" href="#/suppliers?sup=${b.supplier_id}">Edit</a></td></tr>`).join('')}</tbody></table>
      ${isRole('owner') ? `<h3>Record a payment</h3><div class="row"><select id="ps">${supplierOptions('')}</select><input id="pa" inputmode="decimal" placeholder="Amount ₹"><select id="pm">${opt('cash', 'Cash')}${opt('upi', 'UPI')}${opt('bank', 'Bank')}${opt('cheque', 'Cheque')}</select></div><input id="pr" placeholder="Reference (optional)" style="margin-top:8px"><div class="actions"><button class="btn" id="payBtn">Save payment</button></div>` : ''}`;
    const pb = $('#payBtn', main);
    if (pb) pb.onclick = () => act(pb, async () => {
      const amt = toPaise($('#pa', main).value); if (!amt) throw new Error('Enter the amount.');
      await api('POST', '/api/supplier-payments', { supplier_id: Number($('#ps', main).value), amount_paise: amt, mode: $('#pm', main).value, reference: $('#pr', main).value });
      toast('Payment saved ✓'); render();
    });
  },
};

// Recipes ─────────────────────────────────────────────────────────────────────
SCREENS.recipes = {
  title: 'Recipes',
  async render(main, params) {
    await loadMasters();
    const pid = Number(params.product || 0);
    const costing = isRole('owner', 'production') ? await api('GET', '/api/reports/costing') : [];
    const existing = (S.masters.recipes || []).find((r) => r.product_id === pid);
    const dkey = `recipe:${pid}`;
    let r = Draft.get(dkey) || (existing ? { yield_qty: String(existing.yield_qty), scrap_pct: String(existing.scrap_pct), method: existing.method || '', lines: existing.lines.map((l) => ({ ingredient_id: l.ingredient_id, qty: String(l.qty) })) }
      : { yield_qty: '', scrap_pct: '3', method: '', lines: [{ ingredient_id: '', qty: '' }] });
    const save = () => Draft.set(dkey, r);
    const hasRecipe = new Set((S.masters.recipes || []).map((x) => x.product_id));
    const paint = () => {
      const cost = costing.find((c) => c.product_id === pid);
      main.innerHTML = `
        <div class="card"><label>Product</label><select id="rp"><option value="">Choose…</option>${S.masters.products.filter((p) => p.active).map((p) => opt(p.id, (hasRecipe.has(p.id) ? '✓ ' : '') + p.name, pid)).join('')}</select>
          ${cost ? `<p>Material cost: <b>${rs(cost.material_cost_paise)}</b> per ${esc(productById(pid).unit)} · margin <b>${cost.margin_pct}%</b></p>` : ''}</div>
        ${pid ? `<div class="card"><h2>${existing ? 'Edit' : 'New'} recipe — ${esc(productById(pid).name)}</h2>
          <div class="row"><div><label>One batch makes (${esc(productById(pid).unit)})</label><input inputmode="decimal" data-g="yield_qty" value="${esc(r.yield_qty)}"></div><div><label>Scrap / loss %</label><input inputmode="decimal" data-g="scrap_pct" value="${esc(r.scrap_pct)}"></div></div>
          <h3>Ingredients per batch</h3>${r.lines.map((l, i) => `<div class="row" style="margin-bottom:8px"><select data-i="${i}" data-f="ingredient_id"><option value="">Ingredient…</option>${ingredientOptions(l.ingredient_id)}</select><input inputmode="decimal" data-i="${i}" data-f="qty" value="${esc(l.qty)}" placeholder="Qty" style="max-width:110px"><button class="btn small danger" data-del="${i}">✕</button></div>`).join('')}
          <button class="btn small" id="addLine">+ Add ingredient</button>
          <label>Method (optional)</label><textarea data-g="method">${esc(r.method)}</textarea>
          <div class="actions"><button class="btn primary" id="saveBtn">Save recipe</button></div></div>` : ''}`;
      $('#rp', main).onchange = (e) => go('recipes', { product: e.target.value });
      $$('[data-g]', main).forEach((el) => el.addEventListener('input', () => { r[el.dataset.g] = el.value; save(); }));
      $$('[data-f]', main).forEach((el) => el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', () => { r.lines[el.dataset.i][el.dataset.f] = el.value; save(); }));
      $$('[data-del]', main).forEach((b) => (b.onclick = () => { r.lines.splice(Number(b.dataset.del), 1); save(); paint(); }));
      const al = $('#addLine', main); if (al) al.onclick = () => { r.lines.push({ ingredient_id: '', qty: '' }); save(); paint(); };
      const sb = $('#saveBtn', main);
      if (sb) sb.onclick = () => act(sb, async () => {
        const lines = r.lines.filter((l) => l.ingredient_id && num(l.qty) > 0).map((l) => ({ ingredient_id: Number(l.ingredient_id), qty: num(l.qty) }));
        if (!(num(r.yield_qty) > 0) || !lines.length) throw new Error('Enter what one batch makes and at least one ingredient.');
        await api('POST', '/api/recipes', { product_id: pid, yield_qty: num(r.yield_qty), scrap_pct: num(r.scrap_pct) ?? 3, method: r.method, lines });
        Draft.clear(dkey); toast('Recipe saved ✓'); render();
      });
    };
    paint();
  },
};

// Festivals & settings (owner) ────────────────────────────────────────────────
SCREENS.calendar = {
  title: 'Festivals & settings',
  async render(main) {
    await loadMasters();
    const cal = S.masters.calendar.filter((d) => d.festival || d.is_holiday || d.note);
    const label = { forecast_weeks: 'Weeks of history the forecast uses', stockout_uplift: 'Sold-out uplift (1.15 = +15%)', waste_target: 'Acceptable wastage (0.08 = 8%)', safety_stock_days: 'Days of safety stock when buying' };
    main.innerHTML = `
      <div class="card"><h2>Mark a festival or holiday</h2><p class="muted">The forecast compares a festival with the same festival last year. Mark past festivals too (e.g. last Onam) so it can learn the jump.</p>
        <div class="row"><div><label>Date</label><input type="date" id="cd"></div><div><label>Festival name (same every year)</label><input id="cf" placeholder="e.g. Onam, Vishu, Christmas" list="fests"></div></div>
        <datalist id="fests">${[...new Set(cal.map((d) => d.festival).filter(Boolean))].map((f) => `<option value="${esc(f)}">`).join('')}</datalist>
        <label class="check"><input type="checkbox" id="ch"> Holiday / shop closed</label><label>Note</label><input id="cn">
        <div class="actions"><button class="btn primary" id="cBtn">Save day</button></div></div>
      <div class="card"><h2>Marked days</h2>${cal.length ? `<table><tbody>${cal.map((d) => `<tr><td>${fmtDate(d.day)} ${d.day.slice(0, 4)}</td><td>${esc(d.festival || '')}${d.is_holiday ? ' <span class="badge grey">holiday</span>' : ''}<div class="muted">${esc(d.note || '')}</div></td><td><button class="btn small" data-clear="${d.day}">Clear</button></td></tr>`).join('')}</tbody></table>` : '<div class="empty">None yet.</div>'}</div>
      <div class="card"><h2>Forecast settings</h2>${(S.masters.settings || []).map((s) => `<div class="row"><div><label>${esc(label[s.key] || s.key)}</label><input inputmode="decimal" data-key="${esc(s.key)}" value="${s.value}"></div></div>`).join('')}
        <div class="actions"><button class="btn" id="setBtn">Save settings</button></div></div>`;
    $('#cBtn', main).onclick = (ev) => act(ev.target, async () => {
      const day = $('#cd', main).value; if (!day) throw new Error('Choose the date.');
      await api('POST', '/api/calendar', { day, festival: $('#cf', main).value || null, is_holiday: $('#ch', main).checked, note: $('#cn', main).value || null });
      toast('Saved ✓'); render();
    });
    $$('[data-clear]', main).forEach((b) => (b.onclick = () => act(b, async () => { await api('POST', '/api/calendar', { day: b.dataset.clear, festival: null, is_holiday: false, note: null }); render(); })));
    $('#setBtn', main).onclick = (ev) => act(ev.target, async () => {
      for (const el of $$('[data-key]', main)) await api('POST', '/api/settings', { key: el.dataset.key, value: num(el.value) });
      toast('Settings saved ✓'); render();
    });
  },
};

// Users (owner) ───────────────────────────────────────────────────────────────
SCREENS.users = {
  title: 'Users',
  async render(main) {
    const users = await api('GET', '/api/users');
    const roleLabel = { owner: 'Owner', shop: 'Shop', production: 'Production', ordering: 'Ordering', hr: 'HR' };
    main.innerHTML = `
      <div class="card"><h2>Add a login</h2><p class="muted">One login per person is best — the change history then shows exactly who did what.</p>
        <form id="uf"><div class="row"><div><label>Name</label><input name="display_name" required></div><div><label>Username</label><input name="username" required autocapitalize="none" pattern="[a-zA-Z0-9._-]{2,40}"></div></div>
        <div class="row"><div><label>Role</label><select name="role" id="ur">${Object.entries(roleLabel).map(([k, v]) => opt(k, v, 'shop')).join('')}</select></div><div id="usw"><label>Shop</label><select name="shop_id">${retailShops().map((s) => opt(s.id, s.name)).join('')}</select></div></div>
        <label>Password (8+ characters)</label><input name="password" type="password" required minlength="8" autocomplete="new-password">
        <div class="actions"><button class="btn primary">Create login</button></div></form></div>
      <div class="card"><h2>Logins</h2><table><tbody>${users.map((u) => `<tr><td><b>${esc(u.display_name)}</b><div class="muted">${esc(u.username)} · ${esc(roleLabel[u.role])}${u.shop_id ? ' · ' + esc(shopName(u.shop_id)) : ''}</div>
        ${u.active ? '' : '<span class="badge grey">disabled</span>'} ${u.locked_until > Date.now() ? '<span class="badge rose">locked</span>' : ''}</td>
        <td class="right"><button class="btn small" data-pw="${u.id}">New password</button> ${u.id !== S.session.user.id ? `<button class="btn small ${u.active ? 'danger' : ''}" data-act="${u.id}" data-on="${u.active ? 0 : 1}">${u.active ? 'Disable' : 'Enable'}</button>` : ''}</td></tr>`).join('')}</tbody></table></div>`;
    const sync = () => { $('#usw', main).style.display = $('#ur', main).value === 'shop' ? '' : 'none'; };
    $('#ur', main).onchange = sync; sync();
    $('#uf', main).onsubmit = (ev) => { ev.preventDefault(); act($('button.primary', ev.target), async () => {
      const f = Object.fromEntries(new FormData(ev.target));
      await api('POST', '/api/users', { ...f, shop_id: f.role === 'shop' ? Number(f.shop_id) : null });
      toast('Login created ✓'); render();
    }); };
    $$('[data-pw]', main).forEach((b) => (b.onclick = () => act(b, async () => {
      const pw = window.prompt('New password (8+ characters):'); if (!pw) return;
      await api('PUT', `/api/users/${b.dataset.pw}`, { password: pw }); toast('Password changed; they must log in again.');
    })));
    $$('[data-act]', main).forEach((b) => (b.onclick = () => act(b, async () => {
      await api('PUT', `/api/users/${b.dataset.act}`, { active: b.dataset.on === '1' }); render();
    })));
  },
};

// Change history (owner) ──────────────────────────────────────────────────────
SCREENS.audit = {
  title: 'Change history',
  async render(main, params) {
    const rows = await api('GET', `/api/audit?limit=100${params.before ? '&before=' + params.before : ''}`);
    main.innerHTML = `<div class="card"><div class="table-wrap"><table><thead><tr><th>When (UTC)</th><th>Who</th><th>What</th></tr></thead><tbody>
      ${rows.map((r) => `<tr><td class="muted">${esc(r.at.slice(0, 16).replace('T', ' '))}</td><td>${esc(r.username || '')}</td><td>${esc(r.action)} · ${esc(r.table_name.replace(/_/g, ' '))}${r.detail ? `<details><summary class="muted">details</summary><pre style="white-space:pre-wrap;font-size:11px">${esc(r.detail)}</pre></details>` : ''}</td></tr>`).join('')}
      </tbody></table></div>${rows.length === 100 ? `<div class="actions"><a class="btn" href="#/audit?before=${rows[rows.length - 1].id}">Older →</a></div>` : ''}</div>`;
  },
};

// My account ──────────────────────────────────────────────────────────────────
SCREENS.account = {
  title: 'My account',
  async render(main) {
    const u = S.session.user;
    main.innerHTML = `
      <div class="card"><h2>${esc(u.display_name)}</h2><p class="muted">${esc(u.username)} · ${esc(u.role)}${u.shop_id ? ' · ' + esc(shopName(u.shop_id)) : ''}<br>Logged in until ${new Date(S.session.expires_at).toLocaleString('en-IN')}</p>
        <div class="actions"><button class="btn danger" id="logout">Log out</button></div></div>
      <div class="card"><h2>Change password</h2><form id="pf"><label>Current password</label><input name="current_password" type="password" required autocomplete="current-password">
        <label>New password (8+ characters)</label><input name="new_password" type="password" required minlength="8" autocomplete="new-password">
        <div class="actions"><button class="btn primary">Change password</button></div></form></div>`;
    $('#logout', main).onclick = async () => {
      const pending = Outbox.list().length;
      if (pending && !confirmBox(`${pending} saved item(s) are still waiting for internet. Logging out will keep them on this phone for your next login. Log out?`)) return;
      try { await api('POST', '/api/logout'); } catch { /* offline: still log out here */ }
      endSession();
    };
    $('#pf', main).onsubmit = (ev) => { ev.preventDefault(); act($('button.primary', ev.target), async () => {
      await api('POST', '/api/me/password', Object.fromEntries(new FormData(ev.target)));
      toast('Password changed ✓'); ev.target.reset();
    }); };
  },
};

// ─── Start ──────────────────────────────────────────────────────────────────
if ('serviceWorker' in navigator && location.protocol === 'https:') {
  navigator.serviceWorker.register('sw.js').catch(() => {});
}
render();
