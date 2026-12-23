// Access to the OneDrive "PhoneSync" folder.
// LiveDrive talks to Microsoft Graph; MockDrive is a fake drive kept in localStorage
// and seeded from the fictional files in ./mock/.
import { CONFIG } from "../config.js";
import { getToken, AuthRequiredError } from "./auth.js";
import { isoLocal, store } from "./util.js";

export class NetworkError extends Error {
  constructor(msg = "Network unavailable") {
    super(msg);
    this.name = "NetworkError";
  }
}
export class HttpError extends Error {
  constructor(status, msg) {
    super(msg || `HTTP ${status}`);
    this.name = "HttpError";
    this.status = status;
  }
}
export class NotFoundError extends HttpError {
  constructor(msg) {
    super(404, msg || "Not found");
    this.name = "NotFoundError";
  }
}

const GRAPH = "https://graph.microsoft.com/v1.0";

/** "/Family Budget/PhoneSync" + "inbox/entries/x.json" -> URL-encoded drive path */
function drivePath(rel) {
  const full = `${CONFIG.phoneSyncPath.replace(/\/+$/, "")}/${rel}`;
  return full
    .split("/")
    .map((seg) => encodeURIComponent(seg))
    .join("/");
}

async function safeFetch(url, opts) {
  try {
    return await fetch(url, opts);
  } catch (e) {
    throw new NetworkError(e && e.message);
  }
}

async function graphError(res) {
  let msg = `Graph error ${res.status}`;
  try {
    const j = await res.json();
    if (j && j.error && j.error.message) msg = j.error.message;
  } catch {}
  if (res.status === 401) return new AuthRequiredError("Please sign in again");
  if (res.status === 404) return new NotFoundError(msg);
  return new HttpError(res.status, msg);
}

export class LiveDrive {
  constructor() {
    this.mode = "live";
  }

  async readJson(rel) {
    const token = await getToken();
    // Get item metadata (includes a short-lived pre-authenticated download URL),
    // then download without the auth header. Avoids cross-origin redirect quirks of /content.
    const res = await safeFetch(`${GRAPH}/me/drive/root:${drivePath(rel)}`, {
      headers: { Authorization: `Bearer ${token}` },
      cache: "no-store",
    });
    if (!res.ok) throw await graphError(res);
    const meta = await res.json();
    const dl = meta["@microsoft.graph.downloadUrl"];
    if (!dl) throw new HttpError(500, `No download URL for ${rel}`);
    const body = await safeFetch(dl, { cache: "no-store" });
    if (!body.ok) throw new HttpError(body.status, `Download failed for ${rel}`);
    return await body.json();
  }

  /** Simple upload (PUT .../path:/content). Creates missing folders. Re-sending the
   *  same file name replaces it, so a retry after a timeout never duplicates. */
  async putFile(rel, body, contentType) {
    const token = await getToken();
    const res = await safeFetch(`${GRAPH}/me/drive/root:${drivePath(rel)}:/content`, {
      method: "PUT",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": contentType || "application/octet-stream" },
      body,
    });
    if (!res.ok) throw await graphError(res);
    return await res.json();
  }
}

// ---------------------------------------------------------------------------
// Mock drive (no sign-in). State lives in localStorage under MOCK_KEY.
// simulateBridgeRun() imitates phone_bridge.py closely enough to demo the
// round trip, including card-entry matching from SPEC.md "DECISION (2026-12-13)".
// ---------------------------------------------------------------------------
const MOCK_KEY = "fb.mockdrive.v2";
const MOCK_DELAY = 350;
const UNMATCHED_AFTER_DAYS = 10;

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const round2 = (n) => Math.round(n * 100) / 100;
const cents = (n) => Math.round(Math.abs(n) * 100);

/** "2026-12-13" -> day number (timezone-free) */
function dayNum(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || "");
  return m ? Date.UTC(+m[1], +m[2] - 1, +m[3]) / 864e5 : NaN;
}
function todayIso() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

/** Minimal CSV parser (quoted fields, commas). */
function parseCsv(text) {
  const rows = [];
  for (const line of text.split(/\r?\n/)) {
    if (!line.trim()) continue;
    const cells = [];
    let cur = "";
    let q = false;
    for (let i = 0; i < line.length; i++) {
      const c = line[i];
      if (q) {
        if (c === '"' && line[i + 1] === '"') { cur += '"'; i++; }
        else if (c === '"') q = false;
        else cur += c;
      } else if (c === '"') q = true;
      else if (c === ",") { cells.push(cur); cur = ""; }
      else cur += c;
    }
    cells.push(cur);
    rows.push(cells.map((x) => x.trim()));
  }
  return rows;
}

/** Bank CSV -> [{date, description, amount}] (negative = money out). */
function csvTransactions(text) {
  const rows = parseCsv(text);
  if (rows.length < 2) return [];
  const hdr = rows[0].map((x) => x.toLowerCase());
  const di = hdr.findIndex((x) => x.includes("date"));
  const de = hdr.findIndex((x) => x.includes("description"));
  const am = hdr.findIndex((x) => x === "amount" || x.includes("amount"));
  if (di < 0 || de < 0 || am < 0) return [];
  const out = [];
  for (const r of rows.slice(1)) {
    let d = r[di] || "";
    const us = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(d);
    if (us) d = `${us[3]}-${us[1].padStart(2, "0")}-${us[2].padStart(2, "0")}`;
    const amount = parseFloat(String(r[am]).replace(/[$,]/g, ""));
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d) || !isFinite(amount) || amount === 0) continue;
    out.push({ date: d, description: r[de], amount });
  }
  return out;
}

export class MockDrive {
  constructor({ isOffline }) {
    this.mode = "mock";
    this.isOffline = isOffline || (() => false);
  }

  async _state() {
    let s = store.get(MOCK_KEY);
    if (!s || !s.status || !s.review) {
      const [status, review] = await Promise.all([
        fetch("mock/status.json", { cache: "no-cache" }).then((r) => r.json()),
        fetch("mock/review_queue.json", { cache: "no-cache" }).then((r) => r.json()),
      ]);
      // Phone entries the fake "workbook" knows about (seeded with the fictional unmatched one).
      const phoneEntries = (status.unmatched_card_entries || []).map((u) => ({
        ...u, payment: "card", matched: false, created_at: `${u.date}T12:00:00`,
      }));
      s = { status, review, inbox: [], processed: [], errors: [], phoneEntries };
      this._recomputeUnmatched(s);
      store.set(MOCK_KEY, s);
    }
    return s;
  }

  _save(s) {
    store.set(MOCK_KEY, s);
  }

  _recomputeUnmatched(s) {
    const today = dayNum(todayIso());
    s.status.unmatched_card_entries = s.phoneEntries
      .filter((p) => p.payment === "card" && !p.matched)
      .map((p) => ({
        id: p.id, date: p.date, description: p.description, amount: p.amount,
        category: p.category, added_by: p.added_by, days_waiting: Math.max(0, today - dayNum(p.date)),
      }))
      .filter((p) => p.days_waiting >= UNMATCHED_AFTER_DAYS)
      .sort((a, b) => b.days_waiting - a.days_waiting);
  }

  async _net() {
    await sleep(MOCK_DELAY);
    if (this.isOffline()) throw new NetworkError("Offline (simulated)");
  }

  async readJson(rel) {
    await this._net();
    const s = await this._state();
    if (rel === "status.json") {
      const status = structuredClone(s.status);
      const count = (k) => s.inbox.filter((f) => f.kind === k).length;
      status.pending = { entries: count("entry"), review_decisions: count("review"), csv: count("csv") };
      for (const t of status.recent_transactions) delete t._id;
      return status;
    }
    if (rel === "history.json") {
      // Seeded from the fictional mock/history.json; the current month follows the fake
      // status so a simulated PC sync shows up in month and YTD views too.
      if (!this._historySeed) {
        const res = await fetch("mock/history.json", { cache: "no-cache" });
        if (!res.ok) throw new NotFoundError("history.json");
        this._historySeed = await res.json();
      }
      const hist = structuredClone(this._historySeed);
      const st = s.status;
      const cur = hist.months.find((m) => m.month === st.month);
      if (cur) {
        cur.income = { ...st.income };
        cur.totals = { ...st.totals };
        cur.categories = st.categories.map(({ name, group, type, budget, spent }) => ({ name, group, type, budget, spent }));
      }
      const key = (t) => `${t.date}|${String(t.description).toUpperCase()}|${Number(t.amount).toFixed(2)}`;
      const have = new Set(hist.transactions.map(key));
      const extra = st.recent_transactions
        .filter((t) => String(t.date).startsWith(st.month) && !have.has(key(t)))
        .map(({ _id, ...t }) => ({ group: st.categories.find((c) => c.name === t.category)?.group || "", matched: false, memo: "", ...t }));
      hist.transactions = [...extra, ...hist.transactions].sort((a, b) => String(b.date).localeCompare(String(a.date)));
      hist.generated_at = st.generated_at;
      return hist;
    }
    if (rel === "review_queue.json") {
      const review = structuredClone(s.review);
      for (const i of review.items) delete i._source;
      return review;
    }
    throw new NotFoundError(rel);
  }

  async putFile(rel, body, contentType) {
    await this._net();
    const s = await this._state();
    const kind = rel.startsWith("inbox/entries/") ? "entry" : rel.startsWith("inbox/review_decisions/") ? "review" : rel.startsWith("inbox/csv/") ? "csv" : "other";
    let text;
    let size;
    if (typeof body === "string") {
      text = body;
      size = new Blob([body]).size;
    } else {
      size = body.byteLength;
      text = new TextDecoder().decode(body.slice(0, 64 * 1024)); // mock keeps up to 64 KB
    }
    s.inbox = s.inbox.filter((f) => f.path !== rel);
    s.inbox.push({ path: rel, kind, size, contentType, text, at: isoLocal() });
    this._save(s);
    return { name: rel.split("/").pop(), size };
  }

  // ---- helpers for the Settings screen (mock only) ----
  async files() {
    const s = await this._state();
    return { inbox: s.inbox, processed: s.processed, errors: s.errors };
  }

  reset() {
    store.remove(MOCK_KEY);
    store.remove("fb.mockdrive"); // v1 key from older builds
  }

  /** Pretend to be phone_bridge.py: apply inbox files to the fake status/review queue. */
  async simulateBridgeRun() {
    const s = await this._state();
    const st = s.status;
    const valid = new Set(st.valid_categories);
    const incomeCats = new Set(st.categories.filter((c) => c.type === "income").map((c) => c.name));
    let added = 0;
    let decided = 0;
    let csvs = 0;
    let matched = 0;
    let imported = 0;
    let dupes = 0;
    const errs = [];

    const bump = (date, amount, category, sign = 1) => {
      if (!String(date).startsWith(st.month)) return;
      const cat = st.categories.find((c) => c.name === category);
      if (amount < 0) {
        st.totals.spent = round2(st.totals.spent - sign * amount);
        if (cat) {
          cat.spent = round2(cat.spent - sign * amount);
          cat.remaining = round2(cat.budget - cat.spent);
        }
      } else {
        st.income.actual = round2(st.income.actual + sign * amount);
        if (cat && cat.type === "income") cat.spent = round2(cat.spent + sign * amount);
      }
    };
    const applyTx = (tx) => {
      st.recent_transactions.unshift(tx);
      st.recent_transactions = st.recent_transactions.slice(0, 100);
      bump(tx.date, tx.amount, tx.category);
    };

    // Same rules as the real bridge: exact amount first, then tip/adjust (expense,
    // bank between 100% and 130% of the phone amount); bank date in [phone-2d, phone+7d];
    // tie-break closest date, closest amount, oldest entry.
    const findMatch = (b) => {
      const cands = s.phoneEntries.filter(
        (p) => p.payment === "card" && !p.matched && Math.sign(p.amount) === Math.sign(b.amount) &&
          dayNum(b.date) >= dayNum(p.date) - 2 && dayNum(b.date) <= dayNum(p.date) + 7
      );
      const rank = (list) =>
        list.sort((x, y) =>
          Math.abs(dayNum(b.date) - dayNum(x.date)) - Math.abs(dayNum(b.date) - dayNum(y.date)) ||
          Math.abs(cents(b.amount) - cents(x.amount)) - Math.abs(cents(b.amount) - cents(y.amount)) ||
          String(x.created_at).localeCompare(String(y.created_at))
        )[0];
      const exact = cands.filter((p) => cents(p.amount) === cents(b.amount));
      if (exact.length) return rank(exact);
      if (b.amount < 0) {
        const tip = cands.filter((p) => cents(b.amount) >= cents(p.amount) && cents(b.amount) <= Math.round(cents(p.amount) * 1.3));
        if (tip.length) return rank(tip);
      }
      return null;
    };

    // Entries and review decisions first, then CSVs (so a card entry added just before
    // a statement upload can match in the same run).
    const order = { entry: 0, review: 1, csv: 2, other: 3 };
    const inbox = [...s.inbox].sort((a, b) => order[a.kind] - order[b.kind]);
    for (const f of inbox) {
      try {
        if (f.kind === "entry") {
          const e = JSON.parse(f.text);
          if (!valid.has(e.category)) throw new Error(`Unknown category "${e.category}"`);
          if (!e.amount) throw new Error("Amount is zero");
          if (incomeCats.has(e.category) && e.amount < 0) throw new Error(`"${e.category}" needs a positive amount`);
          if (dayNum(e.date) > dayNum(todayIso()) + 7) throw new Error("Date more than 7 days ahead");
          if (!s.phoneEntries.some((p) => p.id === e.id)) { // dedupe by id
            const payment = e.payment === "cash" ? "cash" : "card"; // missing -> card
            s.phoneEntries.push({ ...e, payment, matched: false });
            applyTx({ date: e.date, description: e.description, amount: e.amount, category: e.category, source: "phone", _id: e.id });
            added++;
          }
        } else if (f.kind === "review") {
          const d = JSON.parse(f.text);
          if (!valid.has(d.category)) throw new Error(`Unknown category "${d.category}"`);
          const item = s.review.items.find((i) => i.review_id === d.review_id);
          if (item) {
            applyTx({ date: item.date, description: item.description, amount: item.amount, category: d.category, source: item._source || "chase" });
            s.review.items = s.review.items.filter((i) => i.review_id !== d.review_id);
          }
          decided++;
        } else if (f.kind === "csv") {
          csvs++;
          const source = /bank|checking|savings/i.test(f.path) ? "bank" : "chase";
          for (const b of csvTransactions(f.text)) {
            const dup = st.recent_transactions.some(
              (t) => t.date === b.date && cents(t.amount) === cents(b.amount) && Math.sign(t.amount) === Math.sign(b.amount) &&
                String(t.description).toUpperCase() === String(b.description).toUpperCase()
            );
            if (dup) { dupes++; continue; }
            const p = findMatch(b);
            if (p) {
              // Update the phone row in place; the phone's category wins.
              p.matched = true;
              matched++;
              const row = st.recent_transactions.find((t) => t._id === p.id);
              if (row) {
                bump(row.date, row.amount, row.category, -1);
                Object.assign(row, { date: b.date, description: b.description, amount: b.amount, source, matched: true });
                bump(row.date, row.amount, row.category);
              }
              continue;
            }
            // Mock has no rules engine: anything else goes to the review queue.
            const review_id = Math.random().toString(16).slice(2, 14).padEnd(12, "0");
            s.review.items.push({
              review_id, date: b.date, description: b.description, amount: b.amount,
              reason: "UNCATEGORIZED", suggested_pattern: String(b.description).split(/\s+#?\d/)[0].trim(), _source: source,
            });
            imported++;
          }
        }
        s.processed.push({ ...f, processedAt: isoLocal() });
      } catch (e) {
        errs.push(`${f.path.split("/").pop()}: ${e.message}`);
        s.errors.push({ ...f, error: e.message });
      }
    }
    s.inbox = [];
    st.recent_transactions.sort((a, b) => String(b.date).localeCompare(String(a.date)));
    this._recomputeUnmatched(s);
    const now = isoLocal();
    const parts = [];
    if (added) parts.push(`Added ${added} entr${added === 1 ? "y" : "ies"}`);
    if (decided) parts.push(`applied ${decided} review decision${decided === 1 ? "" : "s"}`);
    if (csvs) {
      parts.push(
        `imported ${csvs} CSV${csvs === 1 ? "" : "s"}: ${matched} matched to phone entries, ` +
        `${imported} sent to review, ${dupes} duplicate${dupes === 1 ? "" : "s"} skipped`
      );
    }
    if (!parts.length) parts.push("Nothing to do");
    st.generated_at = now;
    s.review.generated_at = now;
    st.last_bridge_run = {
      at: now,
      ok: errs.length === 0,
      message: parts.join(", ") + (errs.length ? `. ${errs.length} rejected: ${errs.join("; ")}` : ""),
    };
    this._save(s);
    return st.last_bridge_run;
  }
}

