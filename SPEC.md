# Family Budget Phone App — Shared Spec

This is the agreement between the two halves of the system. Both build agents
must follow it exactly; if something here has to change, note it in
"Open questions / changes" at the bottom rather than silently diverging.

## Goals

Dina and Justin can, from their phones:
1. **Quick-add** an expense or income entry (amount, category, description, note).
2. **View budget status** — this month's spending vs budget by category, income, and recent transactions.
3. **Clear the review queue** — pick categories for transactions the categorizer flagged.
4. **Upload bank CSVs** (Chase / bank exports) to be categorized and imported.

## Architecture

```
 Phone (PWA, installed to home screen)
   │  Microsoft sign-in (MSAL.js, personal Microsoft account)
   │  Microsoft Graph API: read/write files under OneDrive "Family Budget/PhoneSync/"
   ▼
 OneDrive  ── syncs ──►  PC: C:\Users\dhilt\OneDrive\Family Budget\PhoneSync\
                                   ▲
                                   │ reads inbox, writes status
                         budget_tool/phone_bridge.py  (runs on a schedule)
                                   │ uses existing budget_tool modules
                                   ▼
                         2026_Home_Budget_Enhanced_v4.xlsx  (source of truth)
```

- The Excel workbook stays the single source of truth. Only the PC bridge writes to it.
- The phone never touches the workbook. It only reads `status.json` / `review_queue.json`
  and drops new files into `inbox/`.
- **One file per phone action** (never append to a shared file) so two phones never conflict.
- If the workbook is open/locked, the bridge leaves the inbox untouched and retries next run.

## PhoneSync folder layout

OneDrive path: `/Family Budget/PhoneSync/` (Graph: `/me/drive/root:/Family Budget/PhoneSync`)

```
PhoneSync/
├── status.json                 PC → phone
├── review_queue.json           PC → phone
├── inbox/
│   ├── entries/<id>.json       phone → PC   (quick-add)
│   ├── review_decisions/<id>.json  phone → PC
│   └── csv/<yyyyMMdd-HHmmss>_<added_by>_<original name>.csv   phone → PC
├── processed/                  PC moves handled inbox files here (same subfolders)
└── errors/                     PC moves rejected files here, with a sibling <name>.error.txt
```

## File formats (all JSON is UTF-8, dates ISO 8601)

### status.json (PC → phone)
```json
{
  "schema_version": 1,
  "generated_at": "2026-12-13T09:30:00-05:00",
  "month": "2026-12",
  "income": { "budget": 8000.00, "actual": 7964.31 },
  "totals": { "budget": 7500.00, "spent": 5123.45 },
  "categories": [
    { "name": "Food & Drink", "group": "Living", "type": "expense",
      "budget": 900.00, "spent": 612.40, "remaining": 287.60 }
  ],
  "valid_categories": ["Food & Drink", "Entertainment", "..."],
  "recent_transactions": [
    { "date": "2026-12-11", "description": "KROGER #123", "amount": -54.20,
      "category": "Food & Drink", "source": "chase" }
  ],
  "pending": { "entries": 0, "review_decisions": 0, "csv": 0 },
  "last_bridge_run": { "at": "2026-12-13T09:30:00-05:00", "ok": true, "message": "Added 3 entries" }
}
```
- `valid_categories` is the exact, case-sensitive list from the workbook; the phone's
  category pickers must use only these names.
- `recent_transactions`: last 30 days, newest first, max 100.
- Amount sign: **negative = money out, positive = money in** in all phone-facing JSON.
  The bridge converts to whatever convention the Transactions tab uses.
- `group`/`type` may be omitted if the workbook doesn't define them.

### review_queue.json (PC → phone)
```json
{
  "schema_version": 1,
  "generated_at": "2026-12-13T09:30:00-05:00",
  "items": [
    { "review_id": "a1b2c3d4e5f6", "date": "2026-12-08", "description": "VENMO *JOHN",
      "amount": -40.00, "reason": "UNCATEGORIZED", "suggested_pattern": "VENMO" }
  ]
}
```
- `review_id` = first 12 hex chars of SHA-1 of `"{date}|{description.upper()}|{amount:.2f}"`.

### inbox/entries/<id>.json (phone → PC: quick-add)
```json
{
  "schema_version": 1,
  "id": "3f6c1c0e-…-uuid",
  "date": "2026-12-13",
  "description": "Farmers market",
  "amount": -23.50,
  "category": "Food & Drink",
  "note": "cash",
  "added_by": "Dina",
  "created_at": "2026-12-13T10:02:11-05:00"
}
```
- Bridge dedupes by `id` (keep a record of processed ids) and by the existing
  date/description/amount duplicate rule.
- Unknown category → move to `errors/` with a reason; never guess.

### inbox/review_decisions/<id>.json (phone → PC)
```json
{
  "schema_version": 1,
  "id": "uuid",
  "review_id": "a1b2c3d4e5f6",
  "category": "Entertainment",
  "rule_pattern": "VENMO",
  "decided_by": "Justin",
  "decided_at": "2026-12-13T10:05:00-05:00"
}
```
- `rule_pattern`: string → save a learned rule (same behavior as the "Rule Pattern"
  column in needs_review.xlsx); `null` or `""` → categorize this one time only.

### inbox/csv/*.csv (phone → PC)
- Raw bank/credit card exports, unchanged. Bridge runs them through the existing
  `budget_update.py` pipeline (format auto-detection, rules, dedupe, review queue).

## Users
- Exactly two: `"Dina"` and `"Justin"`. The phone asks once on first launch and stores it locally.

## Privacy / safety rules (both agents)
- Never commit or embed real financial data in the web app. Sample/mock data must be fictional.
- The web app is static (HTML/JS/CSS) and holds no secrets; the MSAL client ID is a
  public identifier set in `budget_app/config.js`.
- Graph scope: `Files.ReadWrite` (delegated) plus `User.Read`. Nothing else.

## Ownership
- `budget_tool/phone_bridge.py` (+ helpers/tests under `budget_tool/`): **PC bridge agent**.
- `budget_app/` (except this SPEC.md): **phone app agent**.
- Neither agent edits the other's files.

## Open questions / changes
(append here)

### From the PC bridge agent (2026-12-13) — clarifications, no format changes
- `status.json` `categories[].group` = the workbook's "Overall Category" (e.g. "Food & Dining",
  "Housing & Utilities"). `type` is one of `"expense"`, `"save"`, `"sinking_fund"`, `"income"`.
  Re phone item 1 below: the pickable income categories ("Dina Income", "Justin Income") ARE
  included with `"type": "income"`, `"group": "Income"`, `spent` = received this month, and
  `budget`/`remaining` = 0 (the workbook budgets income as one combined "Dina & Justin Income"
  row, which is reported only in the top-level `income` object).
  `totals` = Expense + Save rows only (same as the workbook's "Total Expenses + Save";
  the School Tuition sinking-fund row is excluded there too).
- `recent_transactions[].source` is `"chase"` (credit card), `"bank"`, or `"phone"` (quick-adds).
- `review_queue.json` `reason` is `"UNCATEGORIZED"` or the rule's flag text, e.g. `"REVIEW - Venmo"`.
  `suggested_pattern` may be `""` (meaning one-time only is suggested).
- Validation the phone can mirror to avoid rejects: category must be an exact
  `valid_categories` entry; `amount` non-zero; income categories ("Dina Income",
  "Justin Income") need a positive amount; `date` no more than 7 days in the future;
  description/note max 200 chars.
- A decision for an item that was already decided (e.g. both phones answered) goes to
  `processed/`, not `errors/` — the first decision wins.
- The bridge ignores inbox files that arrived < 30 s ago (still syncing); they are counted in
  `pending` and handled on the next run (scheduled every 15 min).
- `PhoneSync/processed/processed_ids.json` is the bridge's own bookkeeping; the phone should ignore it.
- OPEN: a card purchase quick-added on the phone will also arrive later in the Chase CSV,
  usually with a different description (e.g. "Farmers market" vs "FARMERS MKT #12"), so the
  date/description/amount rule will NOT catch it and it would be counted twice. Suggest the
  phone quick-add UI is described as "cash / things that won't show up in a bank export",
  or we add a later reconciliation step. Not handled by the bridge today.

### From the phone app agent (2026-12-13)
1. **Income categories.** The phone shows only `categories[]` with `type != "income"` as
   budget progress bars, and uses `type == "income"` to put income categories first in the
   picker when the user adds income or reviews a positive amount. If the bridge leaves out
   `type`, everything is treated as an expense category (still works; only the ordering
   changes). Suggest the bridge include income categories with `"type": "income"` when the
   workbook defines them.
2. **CSV file name `<original name>`.** The phone strips the `.csv` extension and replaces
   characters OneDrive disallows (`" * : < > ? / \ | # %`) with `_`, trims to 80 chars, then
   appends `.csv`. Example: `inbox/csv/20261213-202241_Dina_Chase Activity.csv`. Spaces are kept.
3. **Re-uploads.** The phone may PUT the same `inbox/.../<id>.json` more than once if a
   response is lost (Graph's simple upload replaces the file). Bridge should dedupe by `id`
   as already specified; it will never see two *different* files with the same `id`.
4. **`note`** is always present in entries (empty string `""` when the user left it blank).
   **`rule_pattern`** is `null` for "just this once" and also when the user cleared the pattern.
5. **`schema_version`** is checked loosely: the phone logs a warning but still renders if
   `status.json` has a version other than 1.
6. **Which OneDrive?** The phone reads/writes `/me/drive/root:/Family Budget/PhoneSync/` of
   whoever signs in. If Dina and Justin use different Microsoft accounts, the PhoneSync
   folder must be in each signer's own drive (or they both sign in with the account that
   owns the synced folder). Shared-folder access (`/drives/{id}/items/...`) is not
   implemented; it would also need `Files.ReadWrite.All`, which the spec excludes.
7. **MSAL version.** Microsoft's own CDN (`alcdn.msauth.net`) only publishes msal-browser
   up to **2.38.2**; v3/v4 are npm-only. The app pins 2.38.2 from Microsoft's CDN with an SRI
   hash (redirect flow, `consumers` authority, PKCE). Swapping to a vendored newer build is a
   one-line change in `config.js` (v3+ also needs `await pca.initialize()`, already handled).

## DECISION (2026-12-13, from Dina): quick-add includes card purchases → bridge reconciles

Resolves the double-counting OPEN item above. Spec changes, schema_version stays 1
(all additions are optional fields):

### entries: new field `payment`
- `"payment": "card" | "cash"` in `inbox/entries/<id>.json`. Phone shows a Card/Cash toggle
  on Add (expense AND income: income can be "card" = arrives via bank deposit), defaulting to
  the user's last choice (initial default "card"). Missing field → bridge treats as `"card"`.
- `"cash"` entries are never matched against bank/card imports.

### Bridge: matching on CSV import (and on review decisions that append a bank row)
For each incoming CSV transaction (after the existing duplicate check, before appending),
look for an UNMATCHED phone `card` entry already in the Transactions tab (Source `phone`) with:
1. **Exact match:** same direction, same amount (to the cent), and bank date between
   phone date − 2 days and phone date + 7 days.
2. **Tip/adjust match** (only if no exact match): expense, bank amount ≥ phone amount and
   ≤ phone amount × 1.30, same date window.
If several candidates: closest date, then closest amount, then oldest entry. One bank row
matches at most one phone entry and vice versa.

On a match: do NOT append the bank row. Instead UPDATE the phone row in place: date,
description, amount and Source become the bank's (so the existing date/description/amount
duplicate rule catches future overlapping CSV re-imports); **Category is kept from the phone
entry** (the person's choice wins over the rules); Memo keeps `Phone (Dina): <note>` and gets
` | matched <source> <bank date>` appended (plus ` | amount was 23.50` if a tip match changed it).
Record matched entry ids in bridge bookkeeping. Matched bank rows never go to the review queue
(the phone category already resolved them). Never touch formula columns; backup first as usual.

### status.json additions
- `recent_transactions[]` gains optional `"matched": true` for reconciled phone entries.
- New `"unmatched_card_entries": [ { "id", "date", "description", "amount", "category",
  "added_by", "days_waiting" } ]` — phone `card` entries still unmatched after 10 days
  (likely a typo in amount, paid in cash, or a missing CSV upload). Phone shows these on the
  Status screen as a gentle "not found on a statement yet" list. No phone action needed (v1).

### Phone app agent: card/cash implemented (2026-12-13)
- Add screen has a "Paid with: Card / bank | Cash" toggle for both expense and income,
  remembered per device (localStorage `fb.payment`, first-time default `card`). Every new entry
  is written with `"payment": "card"` or `"cash"`.
- Phone-side validation mirrors the bridge so entries aren't rejected: category must be in
  `valid_categories`; amount > 0 before signing; a category whose `categories[].type` is
  `"income"` can't be saved as an expense (the user is told to switch to Income); date at most
  7 days ahead (date picker `max` plus a check); description and note max 200 chars.
- Status shows "Not found on a statement yet" from `unmatched_card_entries` (hidden when the
  field is missing or empty) and a small "matched" tag on `recent_transactions` with
  `matched: true`. Transactions with `source: "phone"` get a "phone" label.
- Review: when `suggested_pattern` is `""`, "Just this once" starts switched on.
- Mock mode's "Simulate PC sync" now implements the matching rules above (exact, then
  tip/adjust up to 130%, date window phone −2/+7 days, phone category kept, cash never
  matched, duplicate check first) on the uploaded CSV, using fictional sample data only.

### PC bridge agent: card reconciliation implemented (2026-12-13) — interpretations
- Window is inclusive: bank date − phone date ∈ [−2, +7] days. Tip/adjust: expenses only,
  phone ≤ bank ≤ round(phone × 1.30, 2). Income entries match exactly only.
- Assignment is done in two passes over the whole batch: all exact matches first, then tip
  matches among what's left, each pass best-pair-first (closest date, closest amount, oldest
  entry, then CSV row order). So a bank row is never tip-matched to an entry that another bank
  row in the same batch matches exactly.
- Bank-side rows considered: CSV rows that aren't IGNORE'd and aren't already duplicates
  (incl. ones still needing review), phone review decisions, and rows the PC user decided in
  needs_review.xlsx (they also append a bank row in the same run).
- Memo suffix `<source>` uses the status.json labels (`chase` / `bank`); date is ISO.
  Post Date is set to the bank date too (the sheet's monthly formulas read Post Date).
- `unmatched_card_entries`: `days_waiting` = today − phone `date`; listed when ≥ 10.
  `amount` uses the phone sign. If someone edits/deletes the phone row by hand in Excel, that
  entry silently drops out of matching and of this list.
- Bookkeeping: `processed/processed_ids.json` gains `card_entries` (ledger) and
  `matched_entry_ids`. Cash entries aren't tracked there.
- ~~OPEN 1~~ RESOLVED (Dina approved, 2026-12-13): reverse matching implemented — see below.
- ~~OPEN 2~~ RESOLVED (Dina approved, 2026-12-13): the weekly CLI import now reconciles — see below.

### PC bridge agent: reverse matching + CLI reconciliation (2026-12-13)
- **Reverse matching.** A new phone `card` entry is also checked against Chase/bank rows
  already in Transactions that were never paired with a phone entry. The rules are the same
  (direction, exact then tip/adjust, bank − phone date ∈ [−2, +7], same tie-breaks,
  one-to-one), and it runs as one assignment together with forward matching for that run.
  Existing sheet bank rows are only paired with entries arriving in this run, never with older
  unmatched entries; those pairs were already ruled out in earlier runs.
  On a match no row is appended. The bank row keeps date/description/amount/Source; Category
  becomes the phone's; Type is re-derived (`determine_type`: Income/Save/Sinking Fund depend
  on category); Memo gets `Phone (<added_by>): <note> | matched phone entry`, appended after any
  existing memo with ` | `. When the note is empty the bridge writes `Phone (<added_by>)` without
  a colon, the same as quick-add memos. The row is removed from needs_review.xlsx /
  review_queue.json if it was listed there. In status.json the row gets `matched: true`.
  Ledger records carry `"direction": "forward" | "reverse"`.
- **Weekly CLI.** `budget_update.py --xlsx …` (and `run.ps1`) runs the same matching code (it lives in
  `phone_bridge.py`; the CLI imports it). It reads the ledger from `--sync-dir` (default
  `../PhoneSync`). With no folder or no ledger file it behaves byte-for-byte as before. With a
  ledger it records matches, removes matched or already-decided rows from its needs_review.xlsx,
  and regenerates status.json + review_queue.json; `last_bridge_run` is preserved, because it
  describes the bridge. The CLI only matches incoming statement rows against waiting card entries.
  It has no phone entries of its own, so reverse matching doesn't apply there.
- **Lock.** The bridge and the CLI (when given `--xlsx`) share one OS lock per workbook, so they
  never run at the same time. The bridge exits 3; the CLI prints an error and exits 1.
## DECISION (2026-12-22, from Dina): phone dashboard visuals + month filter

Dina wants the phone Status screen to show the budget dashboard visuals (like
budget_tool/output/budget_dashboard.html) and to filter to a specific month. New PC→phone
file; status.json is unchanged and stays the small "fast first paint" file.

### PhoneSync/history.json (PC → phone, rewritten every bridge run and every CLI import)
```json
{
  "schema_version": 1,
  "generated_at": "2026-12-22T09:30:00-05:00",
  "year": 2026,
  "current_month": "2026-12",
  "months": [
    { "month": "2026-01",
      "income":  { "budget": 14000.00, "actual": 13950.12 },
      "totals":  { "budget": 12887.34, "spent": 11020.55 },
      "categories": [ { "name": "Food & Drink", "group": "Food & Dining", "type": "expense",
                        "budget": 900.00, "spent": 812.40 } ],
      "spending_groups": [ { "name": "Needs", "amount": 5400.00 } ]
    }
  ],
  "spending_group_targets": [ { "name": "Needs", "target_pct": 40 } ],
  "projections": [ { "name": "Travel", "ytd": 4200.00, "projected": 6100.00,
                     "annual_budget": 5000.00, "pattern": "lumpy" } ],
  "subscriptions": [ { "merchant": "DEMO STREAMING", "category": "Entertainment",
                       "monthly_amount": 15.99, "months_seen": 11 } ],
  "small_charges": [ { "merchant": "DEMO COFFEE", "category": "Food & Drink",
                       "visits": 42, "total": 230.10, "annualized": 251.00 } ],
  "transactions": [ { "date": "2026-12-11", "description": "KROGER #123", "amount": -54.20,
                      "category": "Food & Drink", "group": "Food & Dining",
                      "source": "chase", "matched": false, "memo": "" } ]
}
```
- `months`: every month Jan..current_month of the workbook year, oldest first, computed the
  same verified way as status.json (Transactions rows + Monthly Budget budgets). Same `type`
  values and income handling as status.json (income categories listed with type "income").
- `spending_groups` / `spending_group_targets`: the Needs / Wants / Save / Tuition split and
  40/20/20/20 targets exactly as the existing dashboard defines them (reuse analysis.py logic).
  Omit both if the mapping can't be derived reliably.
- `projections`, `subscriptions`, `small_charges`: from the existing analysis.py logic (same
  as the HTML dashboard), year-to-date as of generated_at. Empty arrays if unavailable.
- `transactions`: ALL Transactions rows for the year (newest first), same sign convention as
  status.json (negative = money out). `memo` is the sheet's Memo column ("" if blank).
- Write atomically like the other JSON files. Expected size well under 1 MB.

### Phone
- Status screen becomes a "Dashboard" with a month picker (each month in `months`, newest
  first, plus "Year to date"). Default = current month. Everything below follows the picker.
- Fast path: render status.json immediately (current month), then load history.json and
  enable the picker. If history.json is missing, the screen behaves as today (picker hidden).
- Cache history.json for offline viewing like status.json.

### Phone app agent: dashboard + month filter implemented (2026-12-22, app v1.2.0)
- Reads `PhoneSync/history.json` after status.json/review_queue.json, as a second, non-blocking
  request. 404 → the cached copy is dropped and the picker is hidden (same screen as v1.1). Other
  errors keep the cached copy. Cached in localStorage for offline viewing.
- Picker: every `months[].month` newest first, then "Year to date". Default = current month.
- **Current month uses status.json** (KPIs, categories, income), because it renders first and is
  the freshest. History is used for other months and YTD. For the current month the phone takes
  `spending_groups` from history, and adds any `status.recent_transactions` of that month that
  history doesn't have yet (matched on date + upper-cased description + amount).
- YTD = sum of all `months[]`. Category budget/spent are summed by name; `remaining` = budget − spent.
- KPI "categories over" counts non-income categories with budget > 0 and spent > budget.
- Donut groups by `categories[].group` (falls back to the category name), top 5 + "Other".
- Needs/Wants/Save/Tuition: shares are `amount / sum(spending_groups.amount)`. Hidden when
  `spending_groups` or `spending_group_targets` is missing.
- Projection list: entries with `annual_budget > 0` and `projected ≥ 90%` of it, top 8 by ratio.
- Transactions are filtered by `date` prefix (month, or the year for YTD). Search covers
  description, memo, category and amount.
- Mock: `budget_app/mock/history.json` holds 12 months of FICTIONAL data. Its December equals
  mock/status.json.

### PC bridge agent: history.json implemented (2026-12-22) — interpretations
- Written on every bridge run (incl. "No new phone files", and the locked-workbook path — Excel
  allows reading, so numbers stay fresh; if the workbook can't be read the previous file is kept)
  and by `budget_update.py --xlsx` whenever it refreshes status.json. A failure building
  history.json never breaks status.json. Written atomically, **compact JSON** (no indentation):
  ~345 KB for the real 2026 workbook (1,428 rows).
- `months[]`: same code path as status.json (`compute_month`), so the current month is identical to
  status.json (`categories` drop the `remaining` field, per the schema above). Verified against
  Excel's cached Monthly Budget values: 564 monthly values (12 months × 44 rows + totals/income)
  and 45 Annual Actual (YTD) values, 0 mismatches.
- `spending_groups` / `spending_group_targets`: taken verbatim from analysis.py's
  `analyze_budget_group_breakdown` (= the HTML dashboard chart). **Heads-up for the phone:** that
  definition counts School Tuition "Sinking Fund" draws as Tuition, counts category rows of any
  of Expense/Save/Income/Sinking Fund type, and goes by *transaction* date — so the four amounts do
  NOT sum to the month's `totals.spent` (real 2026 YTD: groups ≈ 200.8k vs totals ≈ 169.1k).
  Show them as their own chart (shares of their own sum, as v1.2.0 does), not as a split of totals.
- `projections` (extra field `status`: ok / warn / over, from analysis.py), `subscriptions`
  (`merchant` = dashboard display name, `monthly_amount` = analysis `monthly_cost`, `months_seen` =
  count), `small_charges` (`annualized` = total × 12 / current month, as the dashboard). These use
  analysis.py's own data, so a projection's `ytd` can differ slightly from the sum of `months[]`
  (real copy: 6 categories; the biggest is a 6,000 transfer whose Type the Monthly Budget row
  formula doesn't count but analysis.py does).
- `transactions[]`: rows whose Post Date OR Transaction Date is in the year; extra field
  `post_date`. `months[]` are by Post Date (like Excel), so a purchase dated Dec 30 last year and
  posted Jan 2 is in January's numbers but its `date` starts with last year — the phone may want
  to filter by `post_date` to match the month totals exactly (today it filters by `date`). `group`
  is the Overall Category ("Income" for income categories); `matched` is always present (bool).
- analysis.py fix (affects the HTML dashboard / budget_health.md too): Monthly Budget category
  rows are now located by headings instead of fixed rows 3–46, which had counted the header row as
  a category and skipped Travel (row 47).
