# Akshay Bakery ERP

Replaces the Google Sheet backend of app.akshaybakery.com with a real PostgreSQL database (Supabase, free plan).
ops.akshaybakery.com is a separate system and is not touched.

## How it fits together
- **Database:** Supabase (PostgreSQL), free plan. Every table is protected by row-level security:
  each login sees only what its role allows (shop staff: own shop only; no costs or suppliers).
- **App:** static web app on GitHub Pages (app.akshaybakery.com), installable on phones, with offline autosave.
- **Backups:** Supabase's free plan has no automatic backups, so a nightly Google Apps Script job copies
  every table to your Google Drive (free; keeps 30 days).

## Modules (phase 1)
| Module | Who | What it does |
|---|---|---|
| Daily production order | Shops → Production | Shops order tomorrow's stock from the central unit; the app suggests quantities; production approves and locks |
| Dispatch | Production | What actually went to each shop (feeds the closing count) |
| Closing count | Shops | Leftover, wastage and sold-out time per product → **item-wise sales without billing software** |
| Stock & purchasing | Ordering, Production | Goods received add stock (weighted average cost), baking uses stock by recipe, reorder alerts, purchase orders, supplier balances |
| Recipes & costing | Production, Owner | Recipe per product, material cost per piece, margin |
| Forecasting | All (own shop) | Tomorrow's quantity per product (same weekday, last 8 weeks, sold-out and wastage adjusted, festivals from last year) + raw materials to buy |
| Daily cash & expenses | Shops, Owner | Cash vs counted sales check |
| Audit | Owner | Every change, by whom, when |

Stock is never a typed number: it's the sum of an append-only ledger. Mistakes are corrected with an adjustment entry, so the history can always be trusted.

## One-time setup (owner, about 10 minutes)
1. Create a free account at supabase.com → **New project**. Name `akshay-erp`, region **Mumbai (ap-south-1)**.
   Choose a strong database password and keep it safe (it is not needed in the app).
2. **SQL Editor → New query** → paste all of `supabase/001_schema.sql` → **Run**. It should say "Success".
3. **Project Settings → API**: copy the **Project URL** and the **publishable (anon) key** and send them to the developer.
   These two are safe to put in a website. **Never** share the `service_role` / secret key or the database password.
4. **Authentication → Users → Add user** for each login (e.g. `owner@akshaybakery.com`, `highway@…`, `mainroad@…`,
   `production@…`, `ordering@…`, `hr@…`) with a strong password. Then in the SQL Editor:
   ```sql
   insert into profiles (id, display_name, role, shop_id)
   select id, 'Owner', 'owner', null from auth.users where email = 'owner@akshaybakery.com';
   -- shop logins: role 'shop' with shop_id 1 (Highway) or 2 (Mainroad)
   ```

## Tests
`node erp/tests/schema.test.mjs` runs the full schema on an in-memory PostgreSQL with Supabase auth stubbed:
permissions per role, stock ledger rules, closing count, cash check, production orders, forecast maths, costing, audit.
