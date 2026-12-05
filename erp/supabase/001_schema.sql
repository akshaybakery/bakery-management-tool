-- ============================================================================
-- Akshay Bakery ERP — database schema v1
-- Run once in Supabase: Dashboard → SQL Editor → paste → Run.
-- Money is always integer paise. Business dates are IST calendar dates.
-- Stock is never stored as a number: it is the sum of an append-only ledger.
-- Every change to business data is written to audit_log automatically.
-- ============================================================================

begin;

-- ─── Roles & users ──────────────────────────────────────────────────────────
create type app_role as enum ('owner', 'shop', 'production', 'ordering', 'hr');

create table shops (
  id          smallint primary key,
  name        text not null unique,
  kind        text not null default 'retail' check (kind in ('retail', 'production')),
  lat         double precision,
  lng         double precision,
  radius_m    integer not null default 200 check (radius_m between 20 and 5000),
  opens_at    time not null default '07:00',
  closes_at   time not null default '22:00',
  active      boolean not null default true
);

create table profiles (
  id            uuid primary key references auth.users (id) on delete cascade,
  display_name  text not null,
  role          app_role not null,
  shop_id       smallint references shops (id),
  active        boolean not null default true,
  created_at    timestamptz not null default now(),
  constraint shop_role_needs_shop check (role <> 'shop' or shop_id is not null)
);

-- Who is calling? (security definer so policies can use them without recursion)
create function my_role() returns app_role
language sql stable security definer set search_path = public as $$
  select role from profiles where id = auth.uid() and active
$$;

create function my_shop() returns smallint
language sql stable security definer set search_path = public as $$
  select shop_id from profiles where id = auth.uid() and active
$$;

create function has_role(variadic roles app_role[]) returns boolean
language sql stable security definer set search_path = public as $$
  select coalesce(my_role() = any (roles), false)
$$;

-- Shop staff see only their own shop; owner, production and ordering see all.
create function can_see_shop(s smallint) returns boolean
language sql stable security definer set search_path = public as $$
  select case my_role()
           when 'owner' then true
           when 'production' then true
           when 'ordering' then true
           when 'shop' then s = my_shop()
           else false
         end
$$;

create function ist_today() returns date
language sql stable as $$ select (now() at time zone 'Asia/Kolkata')::date $$;

-- ─── Masters ────────────────────────────────────────────────────────────────
create table product_categories (
  id         serial primary key,
  name       text not null unique,
  sort_order integer not null default 0
);

create table products (
  id               serial primary key,
  name             text not null unique,
  category_id      integer not null references product_categories (id),
  unit             text not null default 'pcs',
  price_paise      integer not null default 0 check (price_paise >= 0),
  gst_rate         numeric(5, 2) not null default 0 check (gst_rate between 0 and 40),
  shelf_life_days  smallint not null default 1 check (shelf_life_days >= 1),
  order_multiple   numeric(10, 3) not null default 1 check (order_multiple > 0),
  sold_at_shops    boolean not null default true,
  active           boolean not null default true,
  created_at       timestamptz not null default now(),
  updated_at       timestamptz not null default now()
);

-- Old free-text names from the Google Sheet map to one product (for clean history).
create table product_aliases (
  alias       text primary key check (alias = lower(btrim(alias))),
  product_id  integer not null references products (id) on delete cascade
);

create table ingredients (
  id              serial primary key,
  name            text not null unique,
  unit            text not null check (unit in ('kg', 'g', 'litre', 'ml', 'pcs', 'packet', 'tray', 'box', 'dozen')),
  reorder_level   numeric(12, 3) not null default 0 check (reorder_level >= 0),
  reorder_qty     numeric(12, 3) not null default 0 check (reorder_qty >= 0),
  avg_cost_paise  numeric(14, 4) not null default 0 check (avg_cost_paise >= 0), -- weighted average, per unit
  lead_time_days  smallint not null default 1,
  active          boolean not null default true,
  created_at      timestamptz not null default now(),
  updated_at      timestamptz not null default now()
);

create table suppliers (
  id       serial primary key,
  name     text not null unique,
  phone    text,
  gstin    text,
  address  text,
  active   boolean not null default true
);

create table recipes (
  id          serial primary key,
  product_id  integer not null unique references products (id) on delete cascade,
  yield_qty   numeric(12, 3) not null check (yield_qty > 0),   -- in the product's unit
  scrap_pct   numeric(5, 2) not null default 3 check (scrap_pct between 0 and 50),
  method      text,
  updated_at  timestamptz not null default now()
);

create table recipe_lines (
  recipe_id      integer not null references recipes (id) on delete cascade,
  ingredient_id  integer not null references ingredients (id),
  qty            numeric(12, 4) not null check (qty > 0),        -- in the ingredient's unit, per batch
  primary key (recipe_id, ingredient_id)
);

-- Festivals, holidays, rain: the context the forecast needs.
create table calendar_days (
  day         date primary key,
  is_holiday  boolean not null default false,
  festival    text,
  weather     text,
  note        text
);

create table erp_settings (
  key    text primary key,
  value  numeric not null,
  note   text
);
insert into erp_settings (key, value, note) values
  ('forecast_weeks', 8, 'How many weeks of the same weekday the forecast looks back'),
  ('stockout_uplift', 1.15, 'If a product sold out early, real demand is assumed this much higher'),
  ('waste_target', 0.08, 'Acceptable share of wastage; above this the forecast is trimmed'),
  ('safety_stock_days', 1, 'Extra days of raw material to keep when suggesting purchases');

-- ─── Daily production order (shops → central unit) ─────────────────────────
create table production_orders (
  id            uuid primary key default gen_random_uuid(),
  shop_id       smallint not null references shops (id),
  for_date      date not null,
  status        text not null default 'draft' check (status in ('draft', 'submitted', 'locked')),
  note          text,
  created_by    uuid default auth.uid(),
  submitted_at  timestamptz,
  updated_at    timestamptz not null default now(),
  unique (shop_id, for_date)
);

create table production_order_lines (
  order_id        uuid not null references production_orders (id) on delete cascade,
  product_id      integer not null references products (id),
  requested_qty   numeric(10, 3) not null check (requested_qty >= 0),
  forecast_qty    numeric(10, 3),            -- what the system suggested (to measure accuracy)
  approved_qty    numeric(10, 3) check (approved_qty >= 0),
  primary key (order_id, product_id)
);

-- What actually left the central unit for a shop (can be several trips a day).
create table dispatches (
  id          uuid primary key default gen_random_uuid(),
  shop_id     smallint not null references shops (id),
  day         date not null default ist_today(),
  note        text,
  created_by  uuid default auth.uid(),
  created_at  timestamptz not null default now()
);

create table dispatch_lines (
  dispatch_id  uuid not null references dispatches (id) on delete cascade,
  product_id   integer not null references products (id),
  qty          numeric(10, 3) not null check (qty > 0),
  primary key (dispatch_id, product_id)
);

-- ─── Closing count (gives item-wise sales without billing software) ────────
create table closing_counts (
  id            uuid primary key default gen_random_uuid(),
  shop_id       smallint not null references shops (id),
  day           date not null,
  status        text not null default 'draft' check (status in ('draft', 'submitted')),
  submitted_by  uuid,
  submitted_at  timestamptz,
  updated_at    timestamptz not null default now(),
  unique (shop_id, day)
);

create table closing_lines (
  count_id      uuid not null references closing_counts (id) on delete cascade,
  product_id    integer not null references products (id),
  carried_in    numeric(10, 3) not null default 0 check (carried_in >= 0),
  received      numeric(10, 3) not null default 0 check (received >= 0),
  leftover      numeric(10, 3) check (leftover >= 0),     -- null until counted
  wasted        numeric(10, 3) not null default 0 check (wasted >= 0),
  waste_reason  text check (waste_reason in ('burnt', 'stale', 'damaged', 'defect', 'expired', 'other')),
  sold_out_at   time,
  primary key (count_id, product_id)
);

-- ─── Advance (customer) orders ─────────────────────────────────────────────
create table advance_orders (
  id                  uuid primary key default gen_random_uuid(),
  shop_id             smallint not null references shops (id),
  customer_name       text not null,
  phone               text,
  delivery_date       date not null,
  delivery_time       time,
  status              text not null default 'placed' check (status in ('placed', 'confirmed', 'ready', 'delivered', 'cancelled')),
  advance_paid_paise  integer not null default 0 check (advance_paid_paise >= 0),
  note                text,
  created_by          uuid default auth.uid(),
  created_at          timestamptz not null default now(),
  updated_at          timestamptz not null default now()
);

create table advance_order_lines (
  id           uuid primary key default gen_random_uuid(),
  order_id     uuid not null references advance_orders (id) on delete cascade,
  product_id   integer references products (id),
  custom_item  text,                      -- e.g. "2 kg photo cake, pineapple"
  qty          numeric(10, 3) not null check (qty > 0),
  price_paise  integer not null default 0 check (price_paise >= 0),
  check (product_id is not null or custom_item is not null)
);

-- ─── Central production (actual batches baked) ─────────────────────────────
create table production_batches (
  id            uuid primary key default gen_random_uuid(),
  day           date not null default ist_today(),
  product_id    integer not null references products (id),
  qty_produced  numeric(10, 3) not null check (qty_produced > 0),
  note          text,
  created_by    uuid default auth.uid(),
  created_at    timestamptz not null default now()
);

-- ─── Stock ledger (raw materials) ──────────────────────────────────────────
create table stock_movements (
  id               bigserial primary key,
  ingredient_id    integer not null references ingredients (id),
  day              date not null default ist_today(),
  qty              numeric(14, 4) not null check (qty <> 0),   -- + in, − out
  kind             text not null check (kind in ('opening', 'purchase', 'production', 'adjustment', 'wastage', 'return')),
  unit_cost_paise  numeric(14, 4),
  ref_table        text,
  ref_id           text,
  note             text,
  created_by       uuid default auth.uid(),
  created_at       timestamptz not null default now()
);
create index stock_movements_ingredient_idx on stock_movements (ingredient_id, day);

-- ─── Purchasing ─────────────────────────────────────────────────────────────
create table purchase_orders (
  id             uuid primary key default gen_random_uuid(),
  supplier_id    integer not null references suppliers (id),
  status         text not null default 'draft' check (status in ('draft', 'ordered', 'received', 'cancelled')),
  order_date     date not null default ist_today(),
  expected_date  date,
  note           text,
  created_by     uuid default auth.uid(),
  updated_at     timestamptz not null default now()
);

create table purchase_order_lines (
  po_id                uuid not null references purchase_orders (id) on delete cascade,
  ingredient_id        integer not null references ingredients (id),
  qty                  numeric(12, 3) not null check (qty > 0),
  est_unit_cost_paise  integer not null default 0 check (est_unit_cost_paise >= 0),
  primary key (po_id, ingredient_id)
);

create table goods_receipts (
  id           uuid primary key default gen_random_uuid(),
  supplier_id  integer not null references suppliers (id),
  day          date not null default ist_today(),
  bill_no      text,
  po_id        uuid references purchase_orders (id),
  note         text,
  created_by   uuid default auth.uid(),
  created_at   timestamptz not null default now()
);

create table goods_receipt_lines (
  grn_id           uuid not null references goods_receipts (id) on delete cascade,
  ingredient_id    integer not null references ingredients (id),
  qty              numeric(12, 3) not null check (qty > 0),
  unit_cost_paise  integer not null check (unit_cost_paise >= 0),
  line_total_paise bigint generated always as (round(qty * unit_cost_paise)::bigint) stored,
  primary key (grn_id, ingredient_id)
);

create table supplier_payments (
  id            uuid primary key default gen_random_uuid(),
  supplier_id   integer not null references suppliers (id),
  day           date not null default ist_today(),
  amount_paise  integer not null check (amount_paise > 0),
  mode          text not null default 'cash' check (mode in ('cash', 'upi', 'bank', 'cheque')),
  reference     text,
  created_by    uuid default auth.uid(),
  created_at    timestamptz not null default now()
);

-- ─── Daily cash ─────────────────────────────────────────────────────────────
create table daily_cash (
  id                   uuid primary key default gen_random_uuid(),
  shop_id              smallint not null references shops (id),
  day                  date not null,
  opening_paise        integer not null default 0 check (opening_paise >= 0),
  closing_paise        integer not null default 0 check (closing_paise >= 0),
  closing_notes        jsonb,                  -- denomination counts, e.g. {"500": 12, "200": 5}
  upi_paise            integer not null default 0 check (upi_paise >= 0),
  card_paise           integer not null default 0 check (card_paise >= 0),
  credit_sales_paise   integer not null default 0 check (credit_sales_paise >= 0),
  cash_retained_paise  integer not null default 0 check (cash_retained_paise >= 0),
  walk_ins             integer not null default 0 check (walk_ins >= 0),
  note                 text,
  created_by           uuid default auth.uid(),
  updated_at           timestamptz not null default now(),
  unique (shop_id, day)
);

create table expenses (
  id            uuid primary key default gen_random_uuid(),
  shop_id       smallint not null references shops (id),
  day           date not null,
  category      text not null,
  description   text,
  amount_paise  integer not null check (amount_paise > 0),
  paid_from     text not null default 'cash' check (paid_from in ('cash', 'upi', 'bank')),
  created_by    uuid default auth.uid(),
  created_at    timestamptz not null default now()
);

-- ─── Audit log ──────────────────────────────────────────────────────────────
create table audit_log (
  id          bigserial primary key,
  at          timestamptz not null default now(),
  user_id     uuid,
  table_name  text not null,
  row_id      text,
  action      text not null,
  old_row     jsonb,
  new_row     jsonb
);
create index audit_log_at_idx on audit_log (at desc);

create function audit_trigger() returns trigger
language plpgsql security definer set search_path = public as $$
declare
  rid text;
begin
  rid := coalesce(
    (case when tg_op = 'DELETE' then to_jsonb(old) else to_jsonb(new) end) ->> 'id',
    (case when tg_op = 'DELETE' then to_jsonb(old) else to_jsonb(new) end) ->> 'count_id',
    (case when tg_op = 'DELETE' then to_jsonb(old) else to_jsonb(new) end) ->> 'order_id');
  insert into audit_log (user_id, table_name, row_id, action, old_row, new_row)
  values (auth.uid(), tg_table_name, rid, lower(tg_op),
          case when tg_op in ('UPDATE', 'DELETE') then to_jsonb(old) end,
          case when tg_op in ('INSERT', 'UPDATE') then to_jsonb(new) end);
  return coalesce(new, old);
end $$;

create function touch_updated_at() returns trigger language plpgsql as $$
begin new.updated_at := now(); return new; end $$;

-- ─── Business rules (triggers) ──────────────────────────────────────────────

-- The stock ledger can only grow. Mistakes are fixed with an 'adjustment' entry.
create function stock_ledger_is_append_only() returns trigger language plpgsql as $$
begin
  raise exception 'Stock history cannot be edited or deleted. Add an adjustment instead.';
end $$;

-- Current stock of one ingredient.
create function ingredient_stock_qty(p_ingredient integer) returns numeric
language sql stable as $$
  select coalesce(sum(qty), 0) from stock_movements where ingredient_id = p_ingredient
$$;

-- Goods received → stock goes up and the weighted average cost is updated.
create function grn_line_to_stock() returns trigger
language plpgsql security definer set search_path = public as $$
declare
  cur_qty   numeric;
  cur_avg   numeric;
  grn_day   date;
begin
  select day into grn_day from goods_receipts where id = new.grn_id;
  select greatest(ingredient_stock_qty(new.ingredient_id), 0), avg_cost_paise
    into cur_qty, cur_avg
    from ingredients where id = new.ingredient_id for update;
  update ingredients
     set avg_cost_paise = case when cur_qty + new.qty > 0
                               then (cur_qty * cur_avg + new.qty * new.unit_cost_paise) / (cur_qty + new.qty)
                               else new.unit_cost_paise end,
         updated_at = now()
   where id = new.ingredient_id;
  insert into stock_movements (ingredient_id, day, qty, kind, unit_cost_paise, ref_table, ref_id)
  values (new.ingredient_id, grn_day, new.qty, 'purchase', new.unit_cost_paise, 'goods_receipts', new.grn_id::text);
  return new;
end $$;

-- A receipt line is final once saved (its stock is already booked).
create function grn_line_is_final() returns trigger language plpgsql as $$
begin
  raise exception 'A received bill line cannot be changed. Record a return or adjustment instead.';
end $$;

-- A batch baked → its recipe's ingredients leave stock (with the recipe's scrap allowance).
create function batch_consumes_stock() returns trigger
language plpgsql security definer set search_path = public as $$
declare
  r recipes%rowtype;
  l record;
begin
  select * into r from recipes where product_id = new.product_id;
  if not found then
    raise exception 'No recipe for this product yet. Add the recipe before recording production.';
  end if;
  for l in select ingredient_id, qty from recipe_lines where recipe_id = r.id loop
    insert into stock_movements (ingredient_id, day, qty, kind, unit_cost_paise, ref_table, ref_id)
    select l.ingredient_id, new.day,
           -round(l.qty * new.qty_produced / r.yield_qty * (1 + r.scrap_pct / 100), 4),
           'production', i.avg_cost_paise, 'production_batches', new.id::text
      from ingredients i where i.id = l.ingredient_id;
  end loop;
  return new;
end $$;

create function batch_is_final() returns trigger language plpgsql as $$
begin
  raise exception 'A recorded batch cannot be changed. Record a correction batch or stock adjustment instead.';
end $$;

-- Closing count: once submitted, only the owner can change it.
create function closing_guard() returns trigger
language plpgsql security definer set search_path = public as $$
declare st text;
begin
  select status into st from closing_counts where id = coalesce(new.count_id, old.count_id);
  if st = 'submitted' and coalesce(my_role()::text, '') <> 'owner' then
    raise exception 'This closing count is already submitted. Ask the owner to correct it.';
  end if;
  return coalesce(new, old);
end $$;

create function closing_submit_guard() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if old.status = 'submitted' and coalesce(my_role()::text, '') <> 'owner' then
    raise exception 'This closing count is already submitted. Ask the owner to correct it.';
  end if;
  if new.status = 'submitted' and old.status <> 'submitted' then
    if exists (select 1 from closing_lines where count_id = new.id and leftover is null) then
      raise exception 'Enter the leftover quantity for every product before submitting.';
    end if;
    new.submitted_by := auth.uid();
    new.submitted_at := now();
  end if;
  new.updated_at := now();
  return new;
end $$;

-- Production order: shops can edit until production locks it.
create function production_order_guard() returns trigger
language plpgsql security definer set search_path = public as $$
declare st text;
begin
  select status into st from production_orders where id = coalesce(new.order_id, old.order_id);
  if st = 'locked' and coalesce(my_role()::text, '') not in ('owner', 'production') then
    raise exception 'Production has locked this order. Call the production unit for changes.';
  end if;
  return coalesce(new, old);
end $$;

create function production_order_header_guard() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if old.status = 'locked' and coalesce(my_role()::text, '') not in ('owner', 'production') then
    raise exception 'Production has locked this order.';
  end if;
  if new.status = 'locked' and old.status <> 'locked' and coalesce(my_role()::text, '') not in ('owner', 'production') then
    raise exception 'Only production or the owner can lock an order.';
  end if;
  if new.status = 'submitted' and old.status = 'draft' then new.submitted_at := now(); end if;
  new.updated_at := now();
  return new;
end $$;

-- ─── Ready-made helpers for the app ────────────────────────────────────────

-- Opens (or returns) today's closing count, pre-filled with what the shop received
-- and what it carried over from yesterday (only products that keep more than a day).
create function open_closing_count(p_shop smallint, p_day date default null)
returns uuid
language plpgsql security invoker set search_path = public as $$
declare
  d   date := coalesce(p_day, ist_today());
  cid uuid;
begin
  if not can_see_shop(p_shop) then raise exception 'No access to this shop'; end if;
  insert into closing_counts (shop_id, day) values (p_shop, d)
  on conflict (shop_id, day) do nothing;
  select id into cid from closing_counts where shop_id = p_shop and day = d;
  if (select status from closing_counts where id = cid) = 'submitted' then
    return cid;   -- already submitted: nothing to refresh
  end if;

  insert into closing_lines (count_id, product_id, carried_in, received)
  select cid, p.id,
         coalesce((select cl.leftover from closing_lines cl
                     join closing_counts cc on cc.id = cl.count_id
                    where cc.shop_id = p_shop and cc.day = d - 1 and cl.product_id = p.id
                      and p.shelf_life_days > 1), 0),
         coalesce((select sum(dl.qty) from dispatch_lines dl
                     join dispatches ds on ds.id = dl.dispatch_id
                    where ds.shop_id = p_shop and ds.day = d and dl.product_id = p.id), 0)
    from products p
   where p.active and p.sold_at_shops
     and (exists (select 1 from dispatch_lines dl join dispatches ds on ds.id = dl.dispatch_id
                   where ds.shop_id = p_shop and ds.day = d and dl.product_id = p.id)
          or exists (select 1 from closing_lines cl join closing_counts cc on cc.id = cl.count_id
                      where cc.shop_id = p_shop and cc.day = d - 1 and cl.product_id = p.id
                        and p.shelf_life_days > 1 and cl.leftover > 0))
  on conflict (count_id, product_id) do update
     set received = excluded.received;
  return cid;
end $$;

-- ─── Views (reports) ────────────────────────────────────────────────────────
-- security_invoker: views respect each user's row-level security.

create view daily_sales with (security_invoker = true) as
select cc.shop_id,
       cc.day,
       extract(isodow from cc.day)::int                         as weekday,  -- 1 = Monday
       cl.product_id,
       p.name                                                   as product,
       cl.carried_in, cl.received, cl.leftover, cl.wasted, cl.waste_reason,
       greatest(cl.carried_in + cl.received - coalesce(cl.leftover, 0) - cl.wasted, 0) as sold,
       (cl.carried_in + cl.received - coalesce(cl.leftover, 0) - cl.wasted < 0)        as count_mismatch,
       cl.sold_out_at,
       (cl.sold_out_at is not null)                             as sold_out,
       round(greatest(cl.carried_in + cl.received - coalesce(cl.leftover, 0) - cl.wasted, 0) * p.price_paise)::bigint as sales_value_paise,
       cd.is_holiday, cd.festival
  from closing_counts cc
  join closing_lines cl on cl.count_id = cc.id
  join products p       on p.id = cl.product_id
  left join calendar_days cd on cd.day = cc.day
 where cc.status = 'submitted';

create view ingredient_stock with (security_invoker = true) as
select i.id as ingredient_id, i.name, i.unit, i.reorder_level, i.reorder_qty, i.avg_cost_paise,
       coalesce(sum(m.qty), 0)                                   as stock_qty,
       round(coalesce(sum(m.qty), 0) * i.avg_cost_paise)::bigint as stock_value_paise,
       coalesce(sum(m.qty), 0) <= i.reorder_level                as needs_reorder
  from ingredients i
  left join stock_movements m on m.ingredient_id = i.id
 where i.active
 group by i.id;

-- Cost of one unit of each product, from its recipe and current average costs.
create view product_costing with (security_invoker = true) as
select p.id as product_id, p.name, p.price_paise, p.gst_rate,
       round(sum(rl.qty * i.avg_cost_paise) * (1 + r.scrap_pct / 100) / r.yield_qty, 2) as material_cost_paise,
       round(p.price_paise / (1 + p.gst_rate / 100), 2)                               as net_price_paise,
       case when p.price_paise > 0 then
         round(100 * (1 - (sum(rl.qty * i.avg_cost_paise) * (1 + r.scrap_pct / 100) / r.yield_qty)
                          / (p.price_paise / (1 + p.gst_rate / 100))), 1)
       end                                                                            as margin_pct
  from products p
  join recipes r       on r.product_id = p.id
  join recipe_lines rl on rl.recipe_id = r.id
  join ingredients i   on i.id = rl.ingredient_id
 group by p.id, r.id;

create view supplier_balances with (security_invoker = true) as
select s.id as supplier_id, s.name,
       coalesce((select sum(gl.line_total_paise) from goods_receipt_lines gl
                   join goods_receipts g on g.id = gl.grn_id where g.supplier_id = s.id), 0) as billed_paise,
       coalesce((select sum(sp.amount_paise) from supplier_payments sp where sp.supplier_id = s.id), 0) as paid_paise,
       coalesce((select sum(gl.line_total_paise) from goods_receipt_lines gl
                   join goods_receipts g on g.id = gl.grn_id where g.supplier_id = s.id), 0)
     - coalesce((select sum(sp.amount_paise) from supplier_payments sp where sp.supplier_id = s.id), 0) as balance_paise
  from suppliers s;

-- Cash check: what the counted sales say should have come in vs. what came in.
create view cash_vs_sales with (security_invoker = true) as
select dc.shop_id, dc.day,
       coalesce((select sum(ds.sales_value_paise) from daily_sales ds
                  where ds.shop_id = dc.shop_id and ds.day = dc.day), 0)                    as expected_sales_paise,
       dc.closing_paise + dc.cash_retained_paise - dc.opening_paise
         + dc.upi_paise + dc.card_paise + dc.credit_sales_paise
         + coalesce((select sum(e.amount_paise) from expenses e
                      where e.shop_id = dc.shop_id and e.day = dc.day and e.paid_from = 'cash'), 0) as collected_paise
  from daily_cash dc;

-- ─── Forecast ───────────────────────────────────────────────────────────────
-- Suggested quantity per product for a shop and day:
--   weighted average of the same weekday over the last N weeks (recent weeks count more),
--   raised for days that sold out, trimmed when wastage is above target,
--   adjusted for festivals using last year's same festival when available,
--   rounded up to the product's order multiple, plus confirmed advance orders.
create function forecast_demand(p_shop smallint, p_day date)
returns table (
  product_id     integer,
  product        text,
  suggested_qty  numeric,
  base_demand    numeric,
  advance_qty    numeric,
  samples        integer,
  sold_out_days  integer,
  waste_rate     numeric,
  festival_factor numeric,
  basis          text
)
language plpgsql stable security invoker set search_path = public as $$
#variable_conflict use_column
declare
  n_weeks   integer := coalesce((select value from erp_settings where key = 'forecast_weeks'), 8);
  uplift    numeric := coalesce((select value from erp_settings where key = 'stockout_uplift'), 1.15);
  w_target  numeric := coalesce((select value from erp_settings where key = 'waste_target'), 0.08);
  fest      text    := (select festival from calendar_days where day = p_day);
begin
  if not can_see_shop(p_shop) then raise exception 'No access to this shop'; end if;
  return query
  with hist as (
    select ds.product_id, ds.day, ds.sold, ds.wasted, ds.received + ds.carried_in as available,
           case when ds.sold_out then ds.sold * uplift else ds.sold end as demand,
           (n_weeks + 1 - ((p_day - ds.day) / 7))::numeric           as w
      from daily_sales ds
     where ds.shop_id = p_shop
       and ds.day >= p_day - 7 * n_weeks and ds.day < p_day
       and ds.weekday = extract(isodow from p_day)::int
       and coalesce(ds.festival, '') = ''         -- normal days only for the base
  ),
  base as (
    select h.product_id,
           sum(h.demand * h.w) / nullif(sum(h.w), 0)                 as demand,
           count(*)::int                                              as n,
           count(*) filter (where h.demand > h.sold)::int             as n_sold_out,
           sum(h.wasted) / nullif(sum(h.available), 0)                as wr
      from hist h group by h.product_id
  ),
  fallback as (   -- new products / missing weekdays: any day in the last 4 weeks
    select ds.product_id, avg(case when ds.sold_out then ds.sold * uplift else ds.sold end) as demand,
           count(*)::int as n
      from daily_sales ds
     where ds.shop_id = p_shop and ds.day >= p_day - 28 and ds.day < p_day
       and coalesce(ds.festival, '') = ''
     group by ds.product_id
  ),
  festival_hist as (  -- same festival in past years vs. normal days in the two weeks before it
    select x.product_id, avg(x.factor) as factor
      from (select ds.product_id,
                   ds.sold / nullif((select avg(n.sold) from daily_sales n
                                      where n.shop_id = p_shop and n.product_id = ds.product_id
                                        and n.day between ds.day - 14 and ds.day - 1
                                        and coalesce(n.festival, '') = ''), 0) as factor
              from daily_sales ds
             where fest is not null and ds.shop_id = p_shop and ds.festival = fest and ds.day < p_day) x
     where x.factor is not null
     group by x.product_id
  ),
  adv as (
    select l.product_id, sum(l.qty) as qty
      from advance_orders o join advance_order_lines l on l.order_id = o.id
     where o.shop_id = p_shop and o.delivery_date = p_day
       and o.status in ('placed', 'confirmed', 'ready') and l.product_id is not null
     group by l.product_id
  )
  select p.id,
         p.name,
         ceil(( coalesce(
                  case when coalesce(b.n, 0) >= 3 then b.demand else coalesce(f.demand, b.demand) end, 0)
                * case when coalesce(b.wr, 0) > w_target and coalesce(b.n_sold_out, 0) = 0
                       then 1 - least((b.wr - w_target) / 2, 0.3) else 1 end
                * coalesce(fh.factor, 1)
              ) / p.order_multiple) * p.order_multiple
           + coalesce(a.qty, 0),
         round(coalesce(case when coalesce(b.n, 0) >= 3 then b.demand else coalesce(f.demand, b.demand) end, 0), 2),
         coalesce(a.qty, 0),
         coalesce(b.n, 0),
         coalesce(b.n_sold_out, 0),
         round(coalesce(b.wr, 0), 3),
         round(coalesce(fh.factor, 1), 2),
         case
           when b.n is null and f.n is null and a.qty is null then 'no history yet'
           when coalesce(b.n, 0) >= 3 then 'same weekday, last ' || b.n || ' weeks'
           else 'recent days (few same-weekday records)'
         end
         || case when fest is not null and fh.factor is not null then '; ' || fest || ' adjustment from last time'
                 when fest is not null then '; ' || fest || ' — no past data, please review' else '' end
    from products p
    left join base b           on b.product_id = p.id
    left join fallback f       on f.product_id = p.id
    left join festival_hist fh on fh.product_id = p.id
    left join adv a            on a.product_id = p.id
   where p.active and p.sold_at_shops
     and (b.product_id is not null or f.product_id is not null or a.product_id is not null)
   order by p.name;
end $$;

-- Raw materials needed to produce the plan for a day, vs. stock → what to buy.
-- Plan = approved/requested production orders where they exist, otherwise the forecast.
create function raw_material_plan(p_day date)
returns table (
  ingredient_id   integer,
  ingredient      text,
  unit            text,
  required_qty    numeric,
  stock_qty       numeric,
  shortfall_qty   numeric,
  suggested_buy   numeric,
  est_cost_paise  bigint
)
language plpgsql stable security invoker set search_path = public as $$
#variable_conflict use_column
declare
  safety numeric := coalesce((select value from erp_settings where key = 'safety_stock_days'), 1);
begin
  if not has_role('owner', 'production', 'ordering') then raise exception 'Not allowed'; end if;
  return query
  with retail as (select id from shops where kind = 'retail' and active),
  ordered as (
    select o.shop_id, l.product_id, coalesce(l.approved_qty, l.requested_qty) as qty
      from production_orders o join production_order_lines l on l.order_id = o.id
     where o.for_date = p_day and o.status in ('submitted', 'locked')
  ),
  forecasted as (
    select s.id as shop_id, f.product_id, f.suggested_qty as qty
      from retail s cross join lateral forecast_demand(s.id, p_day) f
     where not exists (select 1 from production_orders o where o.shop_id = s.id and o.for_date = p_day
                         and o.status in ('submitted', 'locked'))
  ),
  plan as (
    select product_id, sum(qty) as qty from (select * from ordered union all select * from forecasted) x
     group by product_id
  ),
  need as (
    select rl.ingredient_id,
           sum(rl.qty * pl.qty / r.yield_qty * (1 + r.scrap_pct / 100)) as qty
      from plan pl
      join recipes r       on r.product_id = pl.product_id
      join recipe_lines rl on rl.recipe_id = r.id
     group by rl.ingredient_id
  )
  select i.id, i.name, i.unit,
         round(n.qty, 3),
         round(s.stock_qty, 3),
         round(greatest(n.qty - s.stock_qty, 0), 3),
         case when n.qty * (1 + safety) - s.stock_qty > 0
              then greatest(round(n.qty * (1 + safety) - s.stock_qty, 3), i.reorder_qty)
              else 0 end,
         round(case when n.qty * (1 + safety) - s.stock_qty > 0
                    then greatest(n.qty * (1 + safety) - s.stock_qty, i.reorder_qty) * i.avg_cost_paise
                    else 0 end)::bigint
    from need n
    join ingredients i      on i.id = n.ingredient_id
    join ingredient_stock s on s.ingredient_id = i.id
   order by greatest(n.qty - s.stock_qty, 0) desc, i.name;
end $$;

-- ─── Triggers wiring ────────────────────────────────────────────────────────
create trigger stock_append_only before update or delete on stock_movements
  for each row execute function stock_ledger_is_append_only();
create trigger grn_line_stock after insert on goods_receipt_lines
  for each row execute function grn_line_to_stock();
create trigger grn_line_final before update or delete on goods_receipt_lines
  for each row execute function grn_line_is_final();
create trigger batch_stock after insert on production_batches
  for each row execute function batch_consumes_stock();
create trigger batch_final before update or delete on production_batches
  for each row execute function batch_is_final();
create trigger closing_lines_guard before insert or update or delete on closing_lines
  for each row execute function closing_guard();
create trigger closing_counts_guard before update on closing_counts
  for each row execute function closing_submit_guard();
create trigger po_lines_guard before insert or update or delete on production_order_lines
  for each row execute function production_order_guard();
create trigger po_header_guard before update on production_orders
  for each row execute function production_order_header_guard();

do $$
declare t text;
begin
  foreach t in array array['products', 'ingredients', 'recipes', 'purchase_orders', 'advance_orders', 'daily_cash'] loop
    execute format('create trigger %I_touch before update on %I for each row execute function touch_updated_at()', t, t);
  end loop;
  foreach t in array array[
    'shops', 'profiles', 'product_categories', 'products', 'product_aliases', 'ingredients', 'suppliers',
    'recipes', 'recipe_lines', 'calendar_days', 'erp_settings',
    'production_orders', 'production_order_lines', 'dispatches', 'dispatch_lines',
    'closing_counts', 'closing_lines', 'advance_orders', 'advance_order_lines',
    'production_batches', 'stock_movements', 'purchase_orders', 'purchase_order_lines',
    'goods_receipts', 'goods_receipt_lines', 'supplier_payments', 'daily_cash', 'expenses'] loop
    execute format('create trigger %I_audit after insert or update or delete on %I for each row execute function audit_trigger()', t, t);
  end loop;
end $$;

-- ─── Row-level security ─────────────────────────────────────────────────────
-- Nothing is readable or writable unless a policy below allows it.
do $$
declare t text;
begin
  foreach t in array array[
    'shops', 'profiles', 'product_categories', 'products', 'product_aliases', 'ingredients', 'suppliers',
    'recipes', 'recipe_lines', 'calendar_days', 'erp_settings',
    'production_orders', 'production_order_lines', 'dispatches', 'dispatch_lines',
    'closing_counts', 'closing_lines', 'advance_orders', 'advance_order_lines',
    'production_batches', 'stock_movements', 'purchase_orders', 'purchase_order_lines',
    'goods_receipts', 'goods_receipt_lines', 'supplier_payments', 'daily_cash', 'expenses', 'audit_log'] loop
    execute format('alter table %I enable row level security', t);
  end loop;
end $$;

-- Masters: everyone signed in can read; owner maintains them.
do $$
declare t text;
begin
  foreach t in array array['shops', 'product_categories', 'products', 'product_aliases', 'calendar_days', 'erp_settings'] loop
    execute format('create policy %I_read on %I for select to authenticated using (my_role() is not null)', t, t);
    execute format('create policy %I_owner on %I for all to authenticated using (has_role(''owner'')) with check (has_role(''owner''))', t, t);
  end loop;
end $$;

create policy ingredients_read on ingredients for select to authenticated
  using (has_role('owner', 'production', 'ordering'));
create policy ingredients_write on ingredients for all to authenticated
  using (has_role('owner', 'ordering')) with check (has_role('owner', 'ordering'));
create policy suppliers_read on suppliers for select to authenticated
  using (has_role('owner', 'production', 'ordering'));
create policy suppliers_write on suppliers for all to authenticated
  using (has_role('owner', 'ordering')) with check (has_role('owner', 'ordering'));
create policy recipes_read on recipes for select to authenticated
  using (has_role('owner', 'production', 'ordering'));
create policy recipes_write on recipes for all to authenticated
  using (has_role('owner', 'production')) with check (has_role('owner', 'production'));
create policy recipe_lines_read on recipe_lines for select to authenticated
  using (has_role('owner', 'production', 'ordering'));
create policy recipe_lines_write on recipe_lines for all to authenticated
  using (has_role('owner', 'production')) with check (has_role('owner', 'production'));

create policy profiles_self on profiles for select to authenticated using (id = auth.uid() or has_role('owner'));
create policy profiles_owner on profiles for all to authenticated using (has_role('owner')) with check (has_role('owner'));

-- Shop-scoped headers.
create policy production_orders_rw on production_orders for all to authenticated
  using (can_see_shop(shop_id)) with check (can_see_shop(shop_id));
create policy closing_counts_read on closing_counts for select to authenticated
  using (can_see_shop(shop_id));
create policy closing_counts_write on closing_counts for insert to authenticated
  with check (can_see_shop(shop_id) and has_role('owner', 'shop'));
create policy closing_counts_update on closing_counts for update to authenticated
  using (can_see_shop(shop_id) and has_role('owner', 'shop'))
  with check (can_see_shop(shop_id) and has_role('owner', 'shop'));
create policy advance_orders_rw on advance_orders for all to authenticated
  using (can_see_shop(shop_id)) with check (can_see_shop(shop_id));
create policy daily_cash_rw on daily_cash for all to authenticated
  using (can_see_shop(shop_id) and has_role('owner', 'shop'))
  with check (can_see_shop(shop_id) and has_role('owner', 'shop'));
create policy expenses_rw on expenses for all to authenticated
  using (can_see_shop(shop_id) and has_role('owner', 'shop'))
  with check (can_see_shop(shop_id) and has_role('owner', 'shop'));
create policy dispatches_read on dispatches for select to authenticated using (can_see_shop(shop_id));
create policy dispatches_write on dispatches for all to authenticated
  using (has_role('owner', 'production')) with check (has_role('owner', 'production'));

-- Lines follow their header.
create policy production_order_lines_rw on production_order_lines for all to authenticated
  using (exists (select 1 from production_orders o where o.id = order_id and can_see_shop(o.shop_id)))
  with check (exists (select 1 from production_orders o where o.id = order_id and can_see_shop(o.shop_id)));
create policy closing_lines_rw on closing_lines for all to authenticated
  using (exists (select 1 from closing_counts c where c.id = count_id and can_see_shop(c.shop_id)))
  with check (exists (select 1 from closing_counts c where c.id = count_id and can_see_shop(c.shop_id))
              and has_role('owner', 'shop'));
create policy advance_order_lines_rw on advance_order_lines for all to authenticated
  using (exists (select 1 from advance_orders o where o.id = order_id and can_see_shop(o.shop_id)))
  with check (exists (select 1 from advance_orders o where o.id = order_id and can_see_shop(o.shop_id)));
create policy dispatch_lines_read on dispatch_lines for select to authenticated
  using (exists (select 1 from dispatches d where d.id = dispatch_id and can_see_shop(d.shop_id)));
create policy dispatch_lines_write on dispatch_lines for all to authenticated
  using (has_role('owner', 'production')) with check (has_role('owner', 'production'));

-- Central unit, stock and purchasing.
create policy batches_read on production_batches for select to authenticated using (has_role('owner', 'production', 'ordering'));
create policy batches_insert on production_batches for insert to authenticated with check (has_role('owner', 'production'));
create policy stock_read on stock_movements for select to authenticated using (has_role('owner', 'production', 'ordering'));
create policy stock_insert on stock_movements for insert to authenticated
  with check (has_role('owner', 'production', 'ordering') and kind in ('opening', 'adjustment', 'wastage', 'return'));
create policy po_rw on purchase_orders for all to authenticated
  using (has_role('owner', 'ordering')) with check (has_role('owner', 'ordering'));
create policy po_lines_rw on purchase_order_lines for all to authenticated
  using (has_role('owner', 'ordering')) with check (has_role('owner', 'ordering'));
create policy grn_read on goods_receipts for select to authenticated using (has_role('owner', 'production', 'ordering'));
create policy grn_insert on goods_receipts for insert to authenticated with check (has_role('owner', 'production', 'ordering'));
create policy grn_lines_read on goods_receipt_lines for select to authenticated using (has_role('owner', 'production', 'ordering'));
create policy grn_lines_insert on goods_receipt_lines for insert to authenticated with check (has_role('owner', 'production', 'ordering'));
create policy supplier_payments_rw on supplier_payments for all to authenticated
  using (has_role('owner')) with check (has_role('owner'));
create policy audit_owner on audit_log for select to authenticated using (has_role('owner'));

-- ─── Starting data ──────────────────────────────────────────────────────────
insert into shops (id, name, kind) values
  (1, 'Highway', 'retail'),
  (2, 'Mainroad', 'retail'),
  (3, 'Central Production', 'production');
insert into product_categories (name, sort_order) values ('Baking', 1), ('Oil', 2), ('Sweets', 3);

commit;
