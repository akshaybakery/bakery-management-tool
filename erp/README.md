# Akshay Bakery ERP

Replaces the Google Sheet backend of app.akshaybakery.com with a real database on Cloudflare (free plan).
ops.akshaybakery.com is a separate system and is not touched.

## How it fits together
```
Phone / tablet app  ──HTTPS──▶  Cloudflare Worker (API)  ──▶  Cloudflare D1 (database)
(app.akshaybakery.com)          logins, roles, shop walls,          tables, stock ledger,
                                rules, audit log, forecast          triggers that protect history
                                        │
Google Apps Script (your account) ◀─────┘  nightly copy of every table → Google Drive
```
- **Database:** Cloudflare D1. Cloudflare also keeps 7 days of point-in-time recovery.
- **Worker:** the only thing allowed to touch the database. Checks the login, the role and the shop on every request,
  and writes every change to the audit log in the same transaction.
- **Backups:** `backup/BackupToDrive.gs` saves a full copy to your Google Drive every night (keeps 30 days).
- **Deploys:** merging to `main` runs the tests and deploys automatically (GitHub Actions). Nothing is deployed by hand.

## Modules
| Module | Who | What it does |
|---|---|---|
| Daily production order | Shops → Production | Shops order tomorrow's stock; the app suggests quantities; production approves and locks |
| Dispatch | Production | What went to each shop, trip by trip (feeds the closing count automatically) |
| Closing count | Shops | Leftover, wastage (with reason) and sold-out time per product → **item-wise sales without billing software** |
| Stock & purchasing | Ordering, Production | Goods received add stock at weighted average cost; baking uses stock by recipe (+scrap); reorder alerts; purchase orders; supplier balances |
| Recipes & costing | Production, Owner | Recipe per product, material cost per piece, margin |
| Forecasting | Shops (own), Managers | Tomorrow's quantity per product: same weekday over 8 weeks, sold-out and wastage adjusted, festival jump from last year, + advance orders → raw materials to buy |
| Daily cash & expenses | Shops, Owner | Owner sees money collected vs. what the counted sales say came in |
| Users & audit | Owner | Logins per person/role, lockout after 5 wrong passwords, full change history |

Rules the database itself enforces (even an administrator can't bypass them): stock history and received bills can't be
edited or deleted (corrections are new entries); recorded batches are final; a closing count can't be submitted until
every product is counted; the audit log can't be changed.

## One-time setup (owner, about 15 minutes)
1. **Cloudflare account** (free): dash.cloudflare.com → sign up.
2. **Create the database:** Storage & Databases → D1 → **Create** → name `akshay-erp`, location **Asia-Pacific**.
   Copy the **Database ID** and send it to the developer (not secret).
3. **Deploy access for GitHub:** My Profile → API Tokens → **Create Token** → template **Edit Cloudflare Workers** →
   add permission *Account → D1 → Edit* → Create. Copy the token.
   Also copy your **Account ID** (Workers & Pages overview, right side).
4. **GitHub:** repository → Settings → Secrets and variables → Actions → **New repository secret**:
   `CLOUDFLARE_API_TOKEN` (the token) and `CLOUDFLARE_ACCOUNT_ID`. You never need to share the token with anyone.
5. After the first deploy: Workers & Pages → `akshay-erp` → Settings → Variables and Secrets → add two **secrets**:
   `SETUP_KEY` (any long random text, used once to create your owner login) and
   `EXPORT_KEY` (another long random text, for the nightly backup).
6. **Nightly backup:** follow the steps at the top of `backup/BackupToDrive.gs`.

## Free-plan limits (checked Dec 2026)
- D1: 500 MB per database, 5 million rows read and 100,000 written per day. A two-shop bakery uses a small fraction of this.
- Workers: 100,000 requests per day; 10 ms CPU per request (passwords use 10,000 PBKDF2 rounds to fit; brute force is stopped by lockout).

## The app (`erp/app`)
A phone-first web app that installs to the home screen. Once merged it is served at
**app.akshaybakery.com/erp/app/**, next to the current app, so both can run side by side during the switch.
After the Worker's first deploy, put its address in `erp/app/config.js` (`apiBase`).
- Everyone sees only their own screens (shop staff: closing count, tomorrow's order, cash, customer orders, own sales).
- Everything typed is kept on the phone until saved; a refresh or an expired login loses nothing.
- Without internet, the closing count, cash and orders are queued on the phone and sent automatically when back online.
- First run shows a setup screen to create the owner login with the `SETUP_KEY`.

## Tests
```
cd erp/worker && npm install && npm test      # 28 API tests
npm run test:app                                # 15 browser tests: the real app in Chrome against the Worker
```
28 end-to-end tests run the real Worker on Cloudflare's local runtime with a real D1 database: logins and lockout,
every role and shop wall, stock ledger rules, closing count, cash check, production orders, forecast maths
(weekday weighting, sold-out uplift, festivals, advance orders), raw-material plan, costing, audit, backup export, CORS.
