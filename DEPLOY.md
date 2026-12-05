# Deploying the hardened backend (v2.0) — about 10 minutes

The web address and the Google Sheet stay the same. Existing data, PINs and screens keep working.
Do this at a quiet time (after closing, or before opening).

## 1. Back up the current script (1 min)
1. Open the Google Sheet behind app.akshaybakery.com → **Extensions → Apps Script**.
2. Select everything in `Code.gs`, copy it, then click **+ → Script**, name it `Code_backup_old` and paste.
   Then put `/*` on the first line and `*/` on the last line of that file, so it doesn't run.

## 2. Put in the new backend (2 min)
1. Open `Code.gs`, select all, delete, and paste the new `Code.gs` from this repository.
2. Click **Save** (disk icon).

## 3. Update the live deployment — keep the same URL (2 min)
1. **Deploy → Manage deployments**.
2. Click the **pencil (Edit)** on the existing *Web app* deployment. **Do not** click "New deployment": that would change the URL.
3. Version: **New version** → **Deploy**. If Google asks for permission, allow it.

## 4. Check it and turn on daily backups (2 min)
1. In the editor, pick `healthCheck` in the function dropdown → **Run** → open **Execution log**. It should show version 2.0.0.
2. Pick `setupDailyBackup` → **Run** → allow Google Drive access. A folder **"Akshay Ops Backups"** appears in Drive.
   From now on, a full copy of the sheet is saved there at 2 AM every day; the last 30 are kept. Free.

## 5. Publish the front end
Merge the pull request. GitHub Pages updates app.akshaybakery.com within a minute or two.
Phones pick up the new version the next time the app is opened (the cache version was bumped to v49).

## 6. Change every PIN (important)
The old default PINs were visible in this public repository. Log in as owner → **Settings** → set a new
password (8+ characters) for owner, highway, mainroad, production, ordering and hr.

## If anything goes wrong: roll back in 1 minute
- Backend: **Deploy → Manage deployments → Edit → Version:** pick the previous version → **Deploy**.
- Front end: revert the merged pull request on GitHub.
- Lost or wrongly changed a record? Every replaced or deleted row is in the **DeletedEntries** tab.
  To put one back: in the editor, open `restoreEntryById`, type the record's id between the quotes, **Run**.
- Locked out: open `resetRolePin`, fill in ROLE and NEW_PIN, **Run**, then clear them again.

## New tabs in the sheet (created automatically, don't rename)
| Tab | What it holds |
|---|---|
| AuditLog | who created/changed/deleted what, and when; failed-login lockouts |
| DeletedEntries | full copy of every replaced or deleted row (latest 20,000) |
| ErrorLog | server errors with details, for troubleshooting |
| Backup_Entries_… | created only if someone uses "Delete all" (last 3 kept) |

Do **not** delete the Script Property `PIN_PEPPER` (Project Settings → Script Properties). Passwords depend on it.
If it is ever lost, use `resetRolePin` to set new passwords.

## Running the tests (for developers)
```
TZ=Asia/Kolkata node tests/backend.test.js <path to old Code.gs, optional>
TZ=Asia/Kolkata node tests/e2e.test.js      # needs Playwright + Chrome
```
