-- Akshay Bakery ERP — Cloudflare D1 (SQLite) schema v1
-- Money: integer paise. Dates: 'YYYY-MM-DD' (IST business date). Times: 'HH:MM'.
-- Stock is never stored as a number: it is the sum of the append-only stock_movements ledger.
-- Who-can-see-what and the audit log are enforced by the Worker (src/), which is the only
-- thing allowed to talk to this database.


-- ─── Users & sessions ──────────────────────────────────────────────────────
CREATE TABLE shops (
  id         INTEGER PRIMARY KEY,
  name       TEXT NOT NULL UNIQUE,
  kind       TEXT NOT NULL DEFAULT 'retail' CHECK (kind IN ('retail', 'production')),
  lat        REAL,
  lng        REAL,
  radius_m   INTEGER NOT NULL DEFAULT 200 CHECK (radius_m BETWEEN 20 AND 5000),
  opens_at   TEXT NOT NULL DEFAULT '07:00',
  closes_at  TEXT NOT NULL DEFAULT '22:00',
  active     INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE users (
  id             INTEGER PRIMARY KEY AUTOINCREMENT,
  username       TEXT NOT NULL UNIQUE COLLATE NOCASE,
  display_name   TEXT NOT NULL,
  role           TEXT NOT NULL CHECK (role IN ('owner', 'shop', 'production', 'ordering', 'hr')),
  shop_id        INTEGER REFERENCES shops (id),
  pass_hash      TEXT NOT NULL,
  pass_salt      TEXT NOT NULL,
  pass_iter      INTEGER NOT NULL,
  failed_logins  INTEGER NOT NULL DEFAULT 0,
  lock_streak    INTEGER NOT NULL DEFAULT 0,
  locked_until   INTEGER NOT NULL DEFAULT 0,
  active         INTEGER NOT NULL DEFAULT 1,
  created_at     TEXT NOT NULL DEFAULT (datetime('now')),
  CHECK (role <> 'shop' OR shop_id IS NOT NULL)
);

CREATE TABLE sessions (
  token_hash  TEXT PRIMARY KEY,
  user_id     INTEGER NOT NULL REFERENCES users (id) ON DELETE CASCADE,
  expires_at  INTEGER NOT NULL,
  created_at  INTEGER NOT NULL
);
CREATE INDEX sessions_user ON sessions (user_id);

-- ─── Masters ───────────────────────────────────────────────────────────────
CREATE TABLE product_categories (
  id          INTEGER PRIMARY KEY AUTOINCREMENT,
  name        TEXT NOT NULL UNIQUE,
  sort_order  INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE products (
  id               INTEGER PRIMARY KEY AUTOINCREMENT,
  name             TEXT NOT NULL UNIQUE COLLATE NOCASE,
  category_id      INTEGER NOT NULL REFERENCES product_categories (id),
  unit             TEXT NOT NULL DEFAULT 'pcs',
  price_paise      INTEGER NOT NULL DEFAULT 0 CHECK (price_paise >= 0),
  gst_rate         REAL NOT NULL DEFAULT 0 CHECK (gst_rate BETWEEN 0 AND 40),
  shelf_life_days  INTEGER NOT NULL DEFAULT 1 CHECK (shelf_life_days >= 1),
  order_multiple   REAL NOT NULL DEFAULT 1 CHECK (order_multiple > 0),
  sold_at_shops    INTEGER NOT NULL DEFAULT 1,
  active           INTEGER NOT NULL DEFAULT 1,
  updated_at       TEXT NOT NULL DEFAULT (datetime('now'))
);

-- Old free-text names from the Google Sheet → one product (for clean history).
CREATE TABLE product_aliases (
  alias       TEXT PRIMARY KEY COLLATE NOCASE,
  product_id  INTEGER NOT NULL REFERENCES products (id) ON DELETE CASCADE
);

CREATE TABLE ingredients (
  id              INTEGER PRIMARY KEY AUTOINCREMENT,
  name            TEXT NOT NULL UNIQUE COLLATE NOCASE,
  unit            TEXT NOT NULL CHECK (unit IN ('kg', 'g', 'litre', 'ml', 'pcs', 'packet', 'tray', 'box', 'dozen')),
  reorder_level   REAL NOT NULL DEFAULT 0 CHECK (reorder_level >= 0),
  reorder_qty     REAL NOT NULL DEFAULT 0 CHECK (reorder_qty >= 0),
  avg_cost_paise  REAL NOT NULL DEFAULT 0 CHECK (avg_cost_paise >= 0),  -- weighted average per unit
  lead_time_days  INTEGER NOT NULL DEFAULT 1,
  active          INTEGER NOT NULL DEFAULT 1,
  updated_at      TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE suppliers (
  id       INTEGER PRIMARY KEY AUTOINCREMENT,
  name     TEXT NOT NULL UNIQUE COLLATE NOCASE,
  phone    TEXT,
  gstin    TEXT,
  address  TEXT,
  active   INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE recipes (
  id          INTEGER PRIMARY KEY AUTOINCREMENT,
  product_id  INTEGER NOT NULL UNIQUE REFERENCES products (id) ON DELETE CASCADE,
  yield_qty   REAL NOT NULL CHECK (yield_qty > 0),
  scrap_pct   REAL NOT NULL DEFAULT 3 CHECK (scrap_pct BETWEEN 0 AND 50),
  method      TEXT,
  updated_at  TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE recipe_lines (
  recipe_id      INTEGER NOT NULL REFERENCES recipes (id) ON DELETE CASCADE,
  ingredient_id  INTEGER NOT NULL REFERENCES ingredients (id),
  qty            REAL NOT NULL CHECK (qty > 0),   -- ingredient units per batch
  PRIMARY KEY (recipe_id, ingredient_id)
);

CREATE TABLE calendar_days (
  day         TEXT PRIMARY KEY,
  is_holiday  INTEGER NOT NULL DEFAULT 0,
  festival    TEXT,
  weather     TEXT,
  note        TEXT
);

CREATE TABLE settings (
  key    TEXT PRIMARY KEY,
  value  REAL NOT NULL,
  note   TEXT
);
INSERT INTO settings (key, value, note) VALUES
  ('forecast_weeks', 8, 'Weeks of the same weekday the forecast looks back'),
  ('stockout_uplift', 1.15, 'If a product sold out, real demand is assumed this much higher'),
  ('waste_target', 0.08, 'Acceptable share of wastage; above this the forecast is trimmed'),
  ('safety_stock_days', 1, 'Extra days of raw material when suggesting purchases');

-- ─── Daily production order (shops → central unit) ────────────────────────
CREATE TABLE production_orders (
  id            TEXT PRIMARY KEY,
  shop_id       INTEGER NOT NULL REFERENCES shops (id),
  for_date      TEXT NOT NULL,
  status        TEXT NOT NULL DEFAULT 'draft' CHECK (status IN ('draft', 'submitted', 'locked')),
  note          TEXT,
  created_by    INTEGER REFERENCES users (id),
  submitted_at  TEXT,
  updated_at    TEXT NOT NULL DEFAULT (datetime('now')),
  UNIQUE (shop_id, for_date)
);

CREATE TABLE production_order_lines (
  order_id       TEXT NOT NULL REFERENCES production_orders (id) ON DELETE CASCADE,
  product_id     INTEGER NOT NULL REFERENCES products (id),
  requested_qty  REAL NOT NULL CHECK (requested_qty >= 0),
  forecast_qty   REAL,              -- what the system suggested (to measure accuracy)
  approved_qty   REAL CHECK (approved_qty >= 0),
  PRIMARY KEY (order_id, product_id)
);

CREATE TABLE dispatches (
  id          TEXT PRIMARY KEY,
  shop_id     INTEGER NOT NULL REFERENCES shops (id),
  day         TEXT NOT NULL,
  note        TEXT,
  created_by  INTEGER REFERENCES users (id),
  created_at  TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX dispatches_shop_day ON dispatches (shop_id, day);

CREATE TABLE dispatch_lines (
  dispatch_id  TEXT NOT NULL REFERENCES dispatches (id) ON DELETE CASCADE,
  product_id   INTEGER NOT NULL REFERENCES products (id),
  qty          REAL NOT NULL CHECK (qty > 0),
  PRIMARY KEY (dispatch_id, product_id)
);

-- ─── Closing count → item-wise sales ──────────────────────────────────────
CREATE TABLE closing_counts (
  id            TEXT PRIMARY KEY,
  shop_id       INTEGER NOT NULL REFERENCES shops (id),
  day           TEXT NOT NULL,
  status        TEXT NOT NULL DEFAULT 'draft' CHECK (status IN ('draft', 'submitted')),
  submitted_by  INTEGER REFERENCES users (id),
  submitted_at  TEXT,
  updated_at    TEXT NOT NULL DEFAULT (datetime('now')),
  UNIQUE (shop_id, day)
);

CREATE TABLE closing_lines (
  count_id      TEXT NOT NULL REFERENCES closing_counts (id) ON DELETE CASCADE,
  product_id    INTEGER NOT NULL REFERENCES products (id),
  carried_in    REAL NOT NULL DEFAULT 0 CHECK (carried_in >= 0),
  received      REAL NOT NULL DEFAULT 0 CHECK (received >= 0),
  leftover      REAL CHECK (leftover >= 0),        -- NULL until counted
  wasted        REAL NOT NULL DEFAULT 0 CHECK (wasted >= 0),
  waste_reason  TEXT CHECK (waste_reason IN ('burnt', 'stale', 'damaged', 'defect', 'expired', 'other')),
  sold_out_at   TEXT,
  PRIMARY KEY (count_id, product_id)
);

-- Cannot submit until every product has a leftover count.
CREATE TRIGGER closing_submit_needs_counts
BEFORE UPDATE OF status ON closing_counts
WHEN NEW.status = 'submitted' AND OLD.status = 'draft'
  AND EXISTS (SELECT 1 FROM closing_lines WHERE count_id = NEW.id AND leftover IS NULL)
BEGIN
  SELECT RAISE(ABORT, 'Enter the leftover quantity for every product before submitting.');
END;

-- ─── Advance (customer) orders ────────────────────────────────────────────
CREATE TABLE advance_orders (
  id                  TEXT PRIMARY KEY,
  shop_id             INTEGER NOT NULL REFERENCES shops (id),
  customer_name       TEXT NOT NULL,
  phone               TEXT,
  delivery_date       TEXT NOT NULL,
  delivery_time       TEXT,
  status              TEXT NOT NULL DEFAULT 'placed' CHECK (status IN ('placed', 'confirmed', 'ready', 'delivered', 'cancelled')),
  advance_paid_paise  INTEGER NOT NULL DEFAULT 0 CHECK (advance_paid_paise >= 0),
  note                TEXT,
  created_by          INTEGER REFERENCES users (id),
  created_at          TEXT NOT NULL DEFAULT (datetime('now')),
  updated_at          TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX advance_orders_delivery ON advance_orders (shop_id, delivery_date);

CREATE TABLE advance_order_lines (
  id           TEXT PRIMARY KEY,
  order_id     TEXT NOT NULL REFERENCES advance_orders (id) ON DELETE CASCADE,
  product_id   INTEGER REFERENCES products (id),
  custom_item  TEXT,
  qty          REAL NOT NULL CHECK (qty > 0),
  price_paise  INTEGER NOT NULL DEFAULT 0 CHECK (price_paise >= 0),
  CHECK (product_id IS NOT NULL OR custom_item IS NOT NULL)
);

-- ─── Stock ledger ─────────────────────────────────────────────────────────
CREATE TABLE stock_movements (
  id               INTEGER PRIMARY KEY AUTOINCREMENT,
  ingredient_id    INTEGER NOT NULL REFERENCES ingredients (id),
  day              TEXT NOT NULL,
  qty              REAL NOT NULL CHECK (qty <> 0),          -- + in, − out
  kind             TEXT NOT NULL CHECK (kind IN ('opening', 'purchase', 'production', 'adjustment', 'wastage', 'return')),
  unit_cost_paise  REAL,
  ref_table        TEXT,
  ref_id           TEXT,
  note             TEXT,
  created_by       INTEGER REFERENCES users (id),
  created_at       TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX stock_movements_ingredient ON stock_movements (ingredient_id, day);

CREATE TRIGGER stock_no_update BEFORE UPDATE ON stock_movements
BEGIN SELECT RAISE(ABORT, 'Stock history cannot be edited or deleted. Add an adjustment instead.'); END;
CREATE TRIGGER stock_no_delete BEFORE DELETE ON stock_movements
BEGIN SELECT RAISE(ABORT, 'Stock history cannot be edited or deleted. Add an adjustment instead.'); END;

-- ─── Central production ───────────────────────────────────────────────────
CREATE TABLE production_batches (
  id            TEXT PRIMARY KEY,
  day           TEXT NOT NULL,
  product_id    INTEGER NOT NULL REFERENCES products (id),
  qty_produced  REAL NOT NULL CHECK (qty_produced > 0),
  note          TEXT,
  created_by    INTEGER REFERENCES users (id),
  created_at    TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TRIGGER batch_needs_recipe BEFORE INSERT ON production_batches
WHEN NOT EXISTS (SELECT 1 FROM recipes r JOIN recipe_lines l ON l.recipe_id = r.id WHERE r.product_id = NEW.product_id)
BEGIN SELECT RAISE(ABORT, 'No recipe for this product yet. Add the recipe before recording production.'); END;

-- A batch baked → ingredients leave stock by recipe, plus the recipe's scrap allowance.
CREATE TRIGGER batch_consumes_stock AFTER INSERT ON production_batches
BEGIN
  INSERT INTO stock_movements (ingredient_id, day, qty, kind, unit_cost_paise, ref_table, ref_id, created_by)
  SELECT l.ingredient_id, NEW.day,
         -round(l.qty * NEW.qty_produced / r.yield_qty * (1 + r.scrap_pct / 100.0), 4),
         'production', i.avg_cost_paise, 'production_batches', NEW.id, NEW.created_by
    FROM recipes r
    JOIN recipe_lines l ON l.recipe_id = r.id
    JOIN ingredients i ON i.id = l.ingredient_id
   WHERE r.product_id = NEW.product_id;
END;
CREATE TRIGGER batch_no_update BEFORE UPDATE ON production_batches
BEGIN SELECT RAISE(ABORT, 'A recorded batch cannot be changed. Record a correction instead.'); END;
CREATE TRIGGER batch_no_delete BEFORE DELETE ON production_batches
BEGIN SELECT RAISE(ABORT, 'A recorded batch cannot be changed. Record a correction instead.'); END;

-- ─── Purchasing ───────────────────────────────────────────────────────────
CREATE TABLE purchase_orders (
  id             TEXT PRIMARY KEY,
  supplier_id    INTEGER NOT NULL REFERENCES suppliers (id),
  status         TEXT NOT NULL DEFAULT 'draft' CHECK (status IN ('draft', 'ordered', 'received', 'cancelled')),
  order_date     TEXT NOT NULL,
  expected_date  TEXT,
  note           TEXT,
  created_by     INTEGER REFERENCES users (id),
  updated_at     TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE purchase_order_lines (
  po_id                TEXT NOT NULL REFERENCES purchase_orders (id) ON DELETE CASCADE,
  ingredient_id        INTEGER NOT NULL REFERENCES ingredients (id),
  qty                  REAL NOT NULL CHECK (qty > 0),
  est_unit_cost_paise  INTEGER NOT NULL DEFAULT 0 CHECK (est_unit_cost_paise >= 0),
  PRIMARY KEY (po_id, ingredient_id)
);

CREATE TABLE goods_receipts (
  id           TEXT PRIMARY KEY,
  supplier_id  INTEGER NOT NULL REFERENCES suppliers (id),
  day          TEXT NOT NULL,
  bill_no      TEXT,
  po_id        TEXT REFERENCES purchase_orders (id),
  note         TEXT,
  created_by   INTEGER REFERENCES users (id),
  created_at   TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE goods_receipt_lines (
  grn_id           TEXT NOT NULL REFERENCES goods_receipts (id) ON DELETE CASCADE,
  ingredient_id    INTEGER NOT NULL REFERENCES ingredients (id),
  qty              REAL NOT NULL CHECK (qty > 0),
  unit_cost_paise  INTEGER NOT NULL CHECK (unit_cost_paise >= 0),
  line_total_paise INTEGER GENERATED ALWAYS AS (CAST(round(qty * unit_cost_paise) AS INTEGER)) STORED,
  PRIMARY KEY (grn_id, ingredient_id)
);

-- Goods received → weighted average cost updated, then stock goes up.
CREATE TRIGGER grn_line_to_stock AFTER INSERT ON goods_receipt_lines
BEGIN
  UPDATE ingredients
     SET avg_cost_paise = (
           SELECT CASE WHEN s.q + NEW.qty > 0
                       THEN (s.q * ingredients.avg_cost_paise + NEW.qty * NEW.unit_cost_paise) / (s.q + NEW.qty)
                       ELSE NEW.unit_cost_paise END
             FROM (SELECT max(coalesce(sum(qty), 0), 0) AS q FROM stock_movements WHERE ingredient_id = NEW.ingredient_id) s),
         updated_at = datetime('now')
   WHERE id = NEW.ingredient_id;
  INSERT INTO stock_movements (ingredient_id, day, qty, kind, unit_cost_paise, ref_table, ref_id, created_by)
  SELECT NEW.ingredient_id, g.day, NEW.qty, 'purchase', NEW.unit_cost_paise, 'goods_receipts', NEW.grn_id, g.created_by
    FROM goods_receipts g WHERE g.id = NEW.grn_id;
END;
CREATE TRIGGER grn_line_no_update BEFORE UPDATE ON goods_receipt_lines
BEGIN SELECT RAISE(ABORT, 'A received bill line cannot be changed. Record a return or adjustment instead.'); END;
CREATE TRIGGER grn_line_no_delete BEFORE DELETE ON goods_receipt_lines
BEGIN SELECT RAISE(ABORT, 'A received bill line cannot be changed. Record a return or adjustment instead.'); END;

CREATE TABLE supplier_payments (
  id            TEXT PRIMARY KEY,
  supplier_id   INTEGER NOT NULL REFERENCES suppliers (id),
  day           TEXT NOT NULL,
  amount_paise  INTEGER NOT NULL CHECK (amount_paise > 0),
  mode          TEXT NOT NULL DEFAULT 'cash' CHECK (mode IN ('cash', 'upi', 'bank', 'cheque')),
  reference     TEXT,
  created_by    INTEGER REFERENCES users (id),
  created_at    TEXT NOT NULL DEFAULT (datetime('now'))
);

-- ─── Daily cash ───────────────────────────────────────────────────────────
CREATE TABLE daily_cash (
  id                   TEXT PRIMARY KEY,
  shop_id              INTEGER NOT NULL REFERENCES shops (id),
  day                  TEXT NOT NULL,
  opening_paise        INTEGER NOT NULL DEFAULT 0 CHECK (opening_paise >= 0),
  closing_paise        INTEGER NOT NULL DEFAULT 0 CHECK (closing_paise >= 0),
  closing_notes        TEXT,          -- JSON: denomination counts
  upi_paise            INTEGER NOT NULL DEFAULT 0 CHECK (upi_paise >= 0),
  card_paise           INTEGER NOT NULL DEFAULT 0 CHECK (card_paise >= 0),
  credit_sales_paise   INTEGER NOT NULL DEFAULT 0 CHECK (credit_sales_paise >= 0),
  cash_retained_paise  INTEGER NOT NULL DEFAULT 0 CHECK (cash_retained_paise >= 0),
  walk_ins             INTEGER NOT NULL DEFAULT 0 CHECK (walk_ins >= 0),
  note                 TEXT,
  created_by           INTEGER REFERENCES users (id),
  updated_at           TEXT NOT NULL DEFAULT (datetime('now')),
  UNIQUE (shop_id, day)
);

CREATE TABLE expenses (
  id            TEXT PRIMARY KEY,
  shop_id       INTEGER NOT NULL REFERENCES shops (id),
  day           TEXT NOT NULL,
  category      TEXT NOT NULL,
  description   TEXT,
  amount_paise  INTEGER NOT NULL CHECK (amount_paise > 0),
  paid_from     TEXT NOT NULL DEFAULT 'cash' CHECK (paid_from IN ('cash', 'upi', 'bank')),
  created_by    INTEGER REFERENCES users (id),
  created_at    TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX expenses_shop_day ON expenses (shop_id, day);

-- ─── Audit log (written by the Worker in the same transaction as each change) ─
CREATE TABLE audit_log (
  id          INTEGER PRIMARY KEY AUTOINCREMENT,
  at          TEXT NOT NULL DEFAULT (strftime('%Y-%m-%dT%H:%M:%fZ', 'now')),
  user_id     INTEGER,
  username    TEXT,
  table_name  TEXT NOT NULL,
  row_id      TEXT,
  action      TEXT NOT NULL,
  detail      TEXT              -- JSON
);
CREATE INDEX audit_log_at ON audit_log (at);
CREATE TRIGGER audit_no_update BEFORE UPDATE ON audit_log
BEGIN SELECT RAISE(ABORT, 'The audit log cannot be changed.'); END;
CREATE TRIGGER audit_no_delete BEFORE DELETE ON audit_log
BEGIN SELECT RAISE(ABORT, 'The audit log cannot be changed.'); END;

-- ─── Views ────────────────────────────────────────────────────────────────
CREATE VIEW daily_sales AS
SELECT cc.shop_id,
       cc.day,
       CAST(strftime('%w', cc.day) AS INTEGER)                                    AS dow,   -- 0 = Sunday
       cl.product_id,
       p.name                                                                     AS product,
       cl.carried_in, cl.received, cl.leftover, cl.wasted, cl.waste_reason,
       max(cl.carried_in + cl.received - coalesce(cl.leftover, 0) - cl.wasted, 0) AS sold,
       (cl.carried_in + cl.received - coalesce(cl.leftover, 0) - cl.wasted < 0)  AS count_mismatch,
       cl.sold_out_at,
       (cl.sold_out_at IS NOT NULL)                                               AS sold_out,
       CAST(round(max(cl.carried_in + cl.received - coalesce(cl.leftover, 0) - cl.wasted, 0) * p.price_paise) AS INTEGER) AS sales_value_paise,
       coalesce(cd.is_holiday, 0)                                                 AS is_holiday,
       cd.festival
  FROM closing_counts cc
  JOIN closing_lines cl ON cl.count_id = cc.id
  JOIN products p       ON p.id = cl.product_id
  LEFT JOIN calendar_days cd ON cd.day = cc.day
 WHERE cc.status = 'submitted';

CREATE VIEW ingredient_stock AS
SELECT i.id AS ingredient_id, i.name, i.unit, i.reorder_level, i.reorder_qty, i.avg_cost_paise,
       round(coalesce(sum(m.qty), 0), 4)                                       AS stock_qty,
       CAST(round(coalesce(sum(m.qty), 0) * i.avg_cost_paise) AS INTEGER)       AS stock_value_paise,
       (coalesce(sum(m.qty), 0) <= i.reorder_level)                             AS needs_reorder
  FROM ingredients i
  LEFT JOIN stock_movements m ON m.ingredient_id = i.id
 WHERE i.active = 1
 GROUP BY i.id;

CREATE VIEW product_costing AS
SELECT p.id AS product_id, p.name, p.price_paise, p.gst_rate,
       round(sum(rl.qty * i.avg_cost_paise) * (1 + r.scrap_pct / 100.0) / r.yield_qty, 2) AS material_cost_paise,
       round(p.price_paise / (1 + p.gst_rate / 100.0), 2)                                AS net_price_paise,
       CASE WHEN p.price_paise > 0 THEN
         round(100 * (1 - (sum(rl.qty * i.avg_cost_paise) * (1 + r.scrap_pct / 100.0) / r.yield_qty)
                          / (p.price_paise / (1 + p.gst_rate / 100.0))), 1)
       END                                                                               AS margin_pct
  FROM products p
  JOIN recipes r       ON r.product_id = p.id
  JOIN recipe_lines rl ON rl.recipe_id = r.id
  JOIN ingredients i   ON i.id = rl.ingredient_id
 GROUP BY p.id;

CREATE VIEW supplier_balances AS
SELECT s.id AS supplier_id, s.name,
       coalesce((SELECT sum(gl.line_total_paise) FROM goods_receipt_lines gl JOIN goods_receipts g ON g.id = gl.grn_id WHERE g.supplier_id = s.id), 0) AS billed_paise,
       coalesce((SELECT sum(sp.amount_paise) FROM supplier_payments sp WHERE sp.supplier_id = s.id), 0) AS paid_paise,
       coalesce((SELECT sum(gl.line_total_paise) FROM goods_receipt_lines gl JOIN goods_receipts g ON g.id = gl.grn_id WHERE g.supplier_id = s.id), 0)
     - coalesce((SELECT sum(sp.amount_paise) FROM supplier_payments sp WHERE sp.supplier_id = s.id), 0) AS balance_paise
  FROM suppliers s;

-- Money the counted sales say should have come in vs. what came in.
CREATE VIEW cash_vs_sales AS
SELECT dc.shop_id, dc.day,
       coalesce((SELECT sum(ds.sales_value_paise) FROM daily_sales ds WHERE ds.shop_id = dc.shop_id AND ds.day = dc.day), 0) AS expected_sales_paise,
       dc.closing_paise + dc.cash_retained_paise - dc.opening_paise + dc.upi_paise + dc.card_paise + dc.credit_sales_paise
       + coalesce((SELECT sum(e.amount_paise) FROM expenses e WHERE e.shop_id = dc.shop_id AND e.day = dc.day AND e.paid_from = 'cash'), 0) AS collected_paise
  FROM daily_cash dc;

-- ─── Starting data ────────────────────────────────────────────────────────
INSERT INTO shops (id, name, kind) VALUES (1, 'Highway', 'retail'), (2, 'Mainroad', 'retail'), (3, 'Central Production', 'production');
INSERT INTO product_categories (name, sort_order) VALUES ('Baking', 1), ('Oil', 2), ('Sweets', 3);
