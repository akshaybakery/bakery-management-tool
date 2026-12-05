// Demand forecast and raw-material plan.
//
// Suggested quantity per product for a shop and day:
//   weighted average of the same weekday over the last N weeks (recent weeks count more),
//   raised for days that sold out (real demand was higher than sales),
//   trimmed when wastage is above target and it never sold out,
//   multiplied by the same festival's jump last time (if the day is a festival),
//   rounded up to the product's order multiple, plus confirmed advance orders.
import { addDays, weekday, daysBetween } from './lib.js';

export async function getSettings(db) {
  const { results } = await db.prepare('SELECT key, value FROM settings').all();
  return Object.fromEntries(results.map((r) => [r.key, r.value]));
}

const r2 = (x) => Math.round(x * 100) / 100;
const r3 = (x) => Math.round(x * 1000) / 1000;

export async function forecastDemand(db, shopId, day, settings = null) {
  const s = settings || (await getSettings(db));
  const weeks = s.forecast_weeks || 8;
  const uplift = s.stockout_uplift || 1.15;
  const wasteTarget = s.waste_target ?? 0.08;
  const start = addDays(day, -Math.max(7 * weeks, 28));
  const dow = weekday(day);

  const [hist, cal, adv, prods] = await db.batch([
    db.prepare(`SELECT product_id, day, dow, sold, wasted, received + carried_in AS available, sold_out, festival
                  FROM daily_sales WHERE shop_id = ? AND day >= ? AND day < ?`).bind(shopId, start, day),
    db.prepare('SELECT festival FROM calendar_days WHERE day = ?').bind(day),
    db.prepare(`SELECT l.product_id, sum(l.qty) AS qty
                  FROM advance_orders o JOIN advance_order_lines l ON l.order_id = o.id
                 WHERE o.shop_id = ? AND o.delivery_date = ? AND o.status IN ('placed', 'confirmed', 'ready')
                   AND l.product_id IS NOT NULL GROUP BY l.product_id`).bind(shopId, day),
    db.prepare('SELECT id, name, order_multiple FROM products WHERE active = 1 AND sold_at_shops = 1').bind(),
  ]);
  const festival = cal.results[0]?.festival || null;

  // Festival factor: last time(s) this festival happened, sales vs. normal days in the 2 weeks before.
  const festivalFactor = new Map();
  if (festival) {
    const { results: fdays } = await db.prepare(
      `SELECT product_id, day, sold FROM daily_sales WHERE shop_id = ? AND festival = ? AND day < ?`
    ).bind(shopId, festival, day).all();
    if (fdays.length) {
      const minDay = fdays.reduce((m, r) => (r.day < m ? r.day : m), fdays[0].day);
      const maxDay = fdays.reduce((m, r) => (r.day > m ? r.day : m), fdays[0].day);
      const { results: normal } = await db.prepare(
        `SELECT product_id, day, sold FROM daily_sales
          WHERE shop_id = ? AND day >= ? AND day < ? AND (festival IS NULL OR festival = '')`
      ).bind(shopId, addDays(minDay, -14), maxDay).all();
      const ratios = new Map();
      for (const f of fdays) {
        const around = normal.filter((n) => n.product_id === f.product_id && n.day < f.day && daysBetween(n.day, f.day) <= 14);
        if (!around.length) continue;
        const avg = around.reduce((a, n) => a + n.sold, 0) / around.length;
        if (avg > 0) {
          if (!ratios.has(f.product_id)) ratios.set(f.product_id, []);
          ratios.get(f.product_id).push(f.sold / avg);
        }
      }
      for (const [pid, list] of ratios) festivalFactor.set(pid, list.reduce((a, b) => a + b, 0) / list.length);
    }
  }

  const byProduct = new Map();
  for (const h of hist.results) {
    if (!byProduct.has(h.product_id)) byProduct.set(h.product_id, []);
    byProduct.get(h.product_id).push(h);
  }
  const advance = new Map(adv.results.map((a) => [a.product_id, a.qty]));

  const out = [];
  for (const p of prods.results) {
    const rows = byProduct.get(p.id) || [];
    const advQty = advance.get(p.id) || 0;
    if (!rows.length && !advQty) continue;

    const normalDays = rows.filter((r) => !r.festival);
    const sameDow = normalDays.filter((r) => r.dow === dow && daysBetween(r.day, day) <= 7 * weeks);
    let sumW = 0, sumWD = 0, soldOutDays = 0, wasted = 0, available = 0;
    for (const r of sameDow) {
      const w = weeks + 1 - Math.floor(daysBetween(r.day, day) / 7);
      const demand = r.sold_out ? r.sold * uplift : r.sold;
      if (r.sold_out && r.sold > 0) soldOutDays++;
      sumW += w; sumWD += w * demand;
      wasted += r.wasted; available += r.available;
    }
    const recent = normalDays.filter((r) => daysBetween(r.day, day) <= 28);
    const fallback = recent.length
      ? recent.reduce((a, r) => a + (r.sold_out ? r.sold * uplift : r.sold), 0) / recent.length
      : null;

    let base, basis;
    if (sameDow.length >= 3) {
      base = sumWD / sumW;
      basis = `same weekday, last ${sameDow.length} weeks`;
    } else if (fallback !== null) {
      base = fallback;
      basis = 'recent days (few same-weekday records)';
    } else if (sameDow.length) {
      base = sumWD / sumW;
      basis = `same weekday, ${sameDow.length} week(s) only`;
    } else {
      base = 0;
      basis = 'no history yet';
    }

    const wasteRate = available > 0 ? wasted / available : 0;
    const wasteAdj = wasteRate > wasteTarget && soldOutDays === 0 ? 1 - Math.min((wasteRate - wasteTarget) / 2, 0.3) : 1;
    const ff = festivalFactor.get(p.id);
    if (festival) basis += ff ? `; ${festival} adjustment from last time` : `; ${festival} — no past data, please review`;

    const raw = base * wasteAdj * (ff || 1);
    const mult = p.order_multiple || 1;
    const rounded = raw > 0 ? Math.ceil(Math.round((raw / mult) * 1e6) / 1e6) * mult : 0;

    out.push({
      product_id: p.id,
      product: p.name,
      suggested_qty: r3(rounded + advQty),
      base_demand: r2(base),
      advance_qty: advQty,
      samples: sameDow.length,
      sold_out_days: soldOutDays,
      waste_rate: r3(wasteRate),
      festival_factor: r2(ff || 1),
      basis,
    });
  }
  out.sort((a, b) => a.product.localeCompare(b.product));
  return out;
}

/** What each retail shop will need on `day`: submitted/locked production orders where they exist, otherwise the forecast. */
export async function productionPlan(db, day, settings = null) {
  const s = settings || (await getSettings(db));
  const [shops, lines] = await db.batch([
    db.prepare(`SELECT id, name FROM shops WHERE kind = 'retail' AND active = 1 ORDER BY id`).bind(),
    db.prepare(`SELECT o.shop_id, o.status, l.product_id, l.requested_qty, l.approved_qty
                  FROM production_orders o JOIN production_order_lines l ON l.order_id = o.id
                 WHERE o.for_date = ? AND o.status IN ('submitted', 'locked')`).bind(day),
  ]);
  const plan = new Map(); // product_id -> { qty, by_shop: [] }
  const add = (pid, shopId, qty, source) => {
    if (!plan.has(pid)) plan.set(pid, { product_id: pid, qty: 0, by_shop: [] });
    const p = plan.get(pid);
    p.qty = r3(p.qty + qty);
    p.by_shop.push({ shop_id: shopId, qty: r3(qty), source });
  };
  const ordered = new Set(lines.results.map((l) => l.shop_id));
  for (const l of lines.results) {
    add(l.product_id, l.shop_id, l.approved_qty ?? l.requested_qty, l.approved_qty !== null ? 'approved' : 'ordered');
  }
  for (const shop of shops.results) {
    if (ordered.has(shop.id)) continue;
    for (const f of await forecastDemand(db, shop.id, day, s)) {
      if (f.suggested_qty > 0) add(f.product_id, shop.id, f.suggested_qty, 'forecast');
    }
  }
  return [...plan.values()];
}

export async function rawMaterialPlan(db, day) {
  const s = await getSettings(db);
  const safety = s.safety_stock_days ?? 1;
  const plan = await productionPlan(db, day, s);
  const qtyByProduct = new Map(plan.map((p) => [p.product_id, p.qty]));

  const [recipes, stock] = await db.batch([
    db.prepare(`SELECT r.product_id, r.yield_qty, r.scrap_pct, l.ingredient_id, l.qty
                  FROM recipes r JOIN recipe_lines l ON l.recipe_id = r.id`).bind(),
    db.prepare('SELECT * FROM ingredient_stock').bind(),
  ]);
  const need = new Map();
  const missingRecipes = new Set(plan.map((p) => p.product_id));
  for (const r of recipes.results) {
    missingRecipes.delete(r.product_id);
    const q = qtyByProduct.get(r.product_id);
    if (!q) continue;
    need.set(r.ingredient_id, (need.get(r.ingredient_id) || 0) + (r.qty * q / r.yield_qty) * (1 + r.scrap_pct / 100));
  }
  const lines = [];
  for (const st of stock.results) {
    const req = need.get(st.ingredient_id) || 0;
    const target = req * (1 + safety);
    let buy = 0;
    if (req > 0 && target - st.stock_qty > 0) buy = Math.max(target - st.stock_qty, st.reorder_qty);
    else if (st.stock_qty <= st.reorder_level && st.reorder_level > 0) buy = st.reorder_qty;
    if (!req && !buy) continue;
    lines.push({
      ingredient_id: st.ingredient_id,
      ingredient: st.name,
      unit: st.unit,
      required_qty: r3(req),
      stock_qty: r3(st.stock_qty),
      shortfall_qty: r3(Math.max(req - st.stock_qty, 0)),
      suggested_buy: r3(buy),
      est_cost_paise: Math.round(buy * st.avg_cost_paise),
      reason: req > 0 ? 'needed for production' : 'below reorder level',
    });
  }
  lines.sort((a, b) => b.shortfall_qty - a.shortfall_qty || a.ingredient.localeCompare(b.ingredient));
  return { day, lines, products_without_recipe: [...missingRecipes] };
}
