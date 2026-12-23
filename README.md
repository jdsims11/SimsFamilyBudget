# Family Budget — phone app (PWA)

A small installable web app for Dina's and Justin's phones. It talks to the PC only through
OneDrive files (see `SPEC.md`):

| Screen   | What it does |
|----------|--------------|
| Dashboard | Month picker (each month + Year to date). KPI cards, budget vs actual by category (tap one for its transactions), where money goes (donut), Needs/Wants/Save/Tuition vs target, monthly trend, year-end projection, subscriptions, small charges, and a searchable, filterable transaction list. Also shows last PC sync, pending items and "Not found on a statement yet". Refresh button or pull down to refresh. The picker and charts need `history.json` from the PC; without it the screen shows the current month only. |
| Add      | Quick-add an expense or income. Writes `PhoneSync/inbox/entries/<uuid>.json`. |
| Review   | Categorize transactions the PC flagged (`review_queue.json`). Writes `PhoneSync/inbox/review_decisions/<uuid>.json`. |
| Upload   | Pick bank CSV export(s); uploads them unchanged to `PhoneSync/inbox/csv/<yyyyMMdd-HHmmss>_<name>_<file>.csv`. |
| Settings | Who am I (Dina/Justin), Microsoft sign-in/out, items waiting to upload, demo mode, version. |

Everything you do is saved on the phone first (IndexedDB) and then uploaded, so adds,
review decisions and CSVs made offline are uploaded automatically when the phone is back
online (the cloud badge in the top bar shows how many are waiting). The last status and
review queue are kept on the phone so you can look at them offline.

The app is plain HTML/CSS/JS: no build step, no npm. The only third-party code is
Microsoft's MSAL.js sign-in library, loaded from Microsoft's CDN at a pinned version with
an integrity hash (`config.js`). The app contains **no personal or financial data**;
the sample data in `mock/` is fictional.

## Files

```
index.html             app shell
app.js                 screens and logic
js/auth.js             Microsoft sign-in (MSAL, redirect flow)
js/drive.js            OneDrive via Microsoft Graph + the fake "mock" drive
js/queue.js            offline outbox (IndexedDB)
js/util.js             helpers
config.js              client ID, redirect URI, OneDrive folder  <- you edit this
styles.css             light + dark theme
sw.js                  service worker (offline app shell)
manifest.webmanifest   install-to-home-screen metadata
icons/                 app icons
mock/                  fictional sample status/review files + a sample CSV
```

## 1. Try it locally (mock mode, no account needed)

```powershell
cd "C:\Users\dhilt\OneDrive\Family Budget\budget_app"
py -m http.server 8000          # or: python -m http.server 8000
```

Open <http://localhost:8000/>. While `clientId` in `config.js` is still the placeholder the
app always runs in **mock mode**: fictional data, a fake drive kept in the browser, and a
"Demo data" pill in the top bar. In Settings → Demo you can:

- **Simulate offline** — new items queue on the phone; turn it off and they upload.
- **Simulate PC sync** — pretends to be `phone_bridge.py`: applies queued entries/review
  decisions to the sample status so you can see the full round trip.
- **Reset sample data**.

To see card matching in demo mode: on Add, save two **Card** expenses, "Farmers market" $23.50
dated 12/13/2026 (an exact match) and "Dinner out" $35.00 dated 12/12/2026 (a tip match).
Optionally add a **Cash** $15.00 dated 12/11/2026. Then upload `mock/sample_bank_export.csv`
on Upload and tap *Simulate PC sync*. The two card entries take the statement's
description and amount and get a "matched" tag. The cash entry is never matched, so the
$15.00 hardware row goes to Review. The sample "School book fair" entry shows under
"Not found on a statement yet".

Once a real client ID is configured you can still open `http://localhost:8000/?mock=1`
to switch to demo mode (and `?mock=0`, or the Settings toggle, to switch back).

To try it on your phone on the same Wi-Fi, note that sign-in and the service worker need
HTTPS (or `localhost`), so for real use host it as described in step 3.

## 2. Register the app with Microsoft (free, one time)

You need a free "app registration" so Microsoft will let the app request access to your
OneDrive. Do this while signed in with the Microsoft account that owns the
`Family Budget` OneDrive folder.

1. Go to <https://entra.microsoft.com> (or <https://portal.azure.com> → *Microsoft Entra ID*)
   → **Applications → App registrations → New registration**.
   A personal Microsoft account can do this; if asked, accept the free Azure/Entra
   directory setup.
2. **Name:** `Family Budget Phone` (anything).
3. **Supported account types:** *Personal Microsoft accounts only*.
4. **Redirect URI:** platform **Single-page application (SPA)**, URI = the exact address
   where the app will be hosted, with the trailing slash, e.g.
   `https://<your-github-name>.github.io/family-budget/`.
5. Click **Register**. Copy the **Application (client) ID**.
6. **Authentication** page → under *Single-page application* add a second redirect URI
   `http://localhost:8000/` if you want to test sign-in locally. (No client secret,
   no implicit-grant checkboxes are needed; SPA uses PKCE.)
7. **API permissions** → *Add a permission* → *Microsoft Graph* → *Delegated* →
   add **Files.ReadWrite** and **User.Read** (User.Read is usually there already).
   Nothing else. You'll consent to these the first time you sign in.
8. Edit `config.js`: set `clientId` to the ID from step 5. Leave `redirectUri: null`
   (it uses the folder the app is served from), or set it explicitly to the same URI
   you registered.

Both Dina and Justin sign in with the account that has the `Family Budget` folder in its
OneDrive (the app reads `/Family Budget/PhoneSync/` in the signed-in user's own drive).
If each of you uses your own Microsoft account, the folder has to be in that account's
OneDrive — see "Open questions" in `SPEC.md`.

## 3. Host it for free over HTTPS (GitHub Pages)

Any static HTTPS host works (GitHub Pages, Cloudflare Pages, Netlify, Azure Static Web
Apps). With GitHub Pages:

1. Create a new **public** repository, e.g. `family-budget`.
2. Upload **only the contents of `budget_app/`** (index.html, app.js, js/, icons/, mock/, …)
   to the repository root. Never put anything from `budget_tool/`, the `.xlsx`
   workbooks, CSV exports, or the `PhoneSync` folder in this repo. `budget_app/` itself
   holds no personal data: only fictional sample data, and the client ID, which is public
   by design.
3. Repository **Settings → Pages** → *Deploy from a branch* → `main` / `(root)` → Save.
4. After a minute the site is at `https://<your-github-name>.github.io/family-budget/`.
   Make sure that exact URL (with trailing slash) is a SPA redirect URI in the app
   registration.

**Updating:** upload the changed files. The service worker fetches fresh files whenever
the phone is online, so the next app launch picks them up. If you change `sw.js`, bump
`VERSION` in it.

## 4. Install on the phones ("Add to Home Screen")

**iPhone (Safari):** open the site in **Safari** → Share button → **Add to Home Screen** →
Add. Launch it from the new icon. Sign in once (Settings → Sign in, or the banner); the
sign-in is remembered inside the home-screen app. iOS keeps home-screen apps' storage
separate from Safari, so sign in from the installed icon, not Safari.

**Android (Chrome):** open the site in Chrome → ⋮ menu → **Install app** (or *Add to Home
screen*) → Install.

On first launch the app asks "Who's using this phone?" — pick Dina or Justin. Entries and
review decisions are tagged with that name (`added_by` / `decided_by`), and CSV file names
include it.

## How it works with the PC

- The phone only **reads** `status.json` and `review_queue.json` and **creates new files**
  in `PhoneSync/inbox/…` (one file per action, so two phones never conflict).
  `budget_tool/phone_bridge.py` on the PC processes the inbox into the workbook and
  publishes fresh status.
- Amounts follow the spec: negative = money out (expenses), positive = money in.
- **Card vs cash:** quick-adds paid by card (or income arriving by bank deposit) are matched
  by the PC to the statement transaction when the CSV is imported, so they're not counted
  twice. Your category choice is kept. Cash entries are never matched. Card entries that
  haven't matched after 10 days appear on Status under "Not found on a statement yet".
  The phone remembers your last Card/Cash choice.
- Category pickers only offer `valid_categories` from `status.json`. You need to have
  refreshed online at least once before you can add entries.
- Review items you decide disappear from the list on this phone right away; they stay
  hidden until a later refresh shows the PC has removed them.
- Uploads use Graph's simple upload (`PUT …:/content`), which creates missing
  `inbox/` sub-folders. Re-sending the same file name replaces it, so a retry after a
  dropped connection never creates duplicates. CSVs are limited to 4 MB.

## Troubleshooting

- **"No status.json found"** — the PC bridge hasn't published yet, or the folder isn't at
  `OneDrive/Family Budget/PhoneSync/` for the signed-in account.
- **Sign-in error AADSTS50011 (redirect URI mismatch)** — the URL in the address bar
  (with trailing slash) must exactly match a SPA redirect URI in the registration.
- **Stuck items in Settings → Waiting to upload** — each shows its last error. "Retry
  now" re-sends; "Discard" deletes the local copy (it was never uploaded).
- **Start over on a phone** — Settings → *Clear saved data on this phone* (keeps the
  upload queue), or clear the site's data in the browser settings.
