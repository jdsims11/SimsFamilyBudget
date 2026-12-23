// Family Budget phone app — main module.
// Contract with the PC bridge: see SPEC.md.
import { CONFIG, APP_VERSION, PLACEHOLDER_CLIENT_ID } from "./config.js";
import { initAuth, signIn, signOut, getAccount, reauthenticate, AuthRequiredError, getLoadError } from "./js/auth.js";
import { LiveDrive, MockDrive, NetworkError, NotFoundError } from "./js/drive.js";
import { outboxPut, outboxDelete, outboxList } from "./js/queue.js";
import {
  isoLocal, todayLocal, stampLocal, uuid, fmtMoney, fmtMoney0, fmtSigned, fmtBytes, fmtMonth,
  fmtDate, fmtDateTime, fmtAgo, escapeHtml as h, safeName, store,
} from "./js/util.js";
import {
  YTD, hasHistory, periodOptions, buildView, kpisHtml, barClass, sortedCategories, categoryRowHtml,
  donutHtml, splitHtml, trendHtml, projectionsHtml, subsHtml, smallHtml, txRowHtml, filterTxs,
} from "./js/dashboard.js";

// ---------------------------------------------------------------------------
// Mode: live (Microsoft Graph) or mock (fictional sample data, no sign-in)
// ---------------------------------------------------------------------------
const params = new URLSearchParams(location.search);
if (params.get("mock") === "1") store.set("fb.mock", true);
if (params.get("mock") === "0") store.set("fb.mock", false);
const NO_CLIENT_ID = !CONFIG.clientId || CONFIG.clientId === PLACEHOLDER_CLIENT_ID;
const MOCK = NO_CLIENT_ID || store.get("fb.mock", false) === true;
const MODE = MOCK ? "mock" : "live";
const K = (name) => `fb.${MODE}.${name}`; // per-mode localStorage keys

const isOnline = () => navigator.onLine && !(MOCK && store.get("fb.mock.offline", false));
const drive = MOCK ? new MockDrive({ isOffline: () => !isOnline() }) : new LiveDrive();

const state = {
  status: store.get(K("status")),
  review: store.get(K("review")),
  fetchedAt: store.get(K("fetchedAt")),
  hidden: store.get(K("hiddenReviews"), {}), // review_id -> decided_at
  csvHistory: store.get(K("csvHistory"), []),
  user: store.get("fb.user"),
  refreshing: false,
  history: store.get(K("history")),
  period: null, // null = current month; "YYYY-MM" or "ytd"
  view: null,
  catShowAll: false,
  txLimit: 30,
  txCat: "",
  txQuery: "",
  outbox: [],
  pickedFiles: [],
  reviewing: null,
};

const $ = (id) => document.getElementById(id);
const VIEWS = ["home", "add", "review", "upload", "settings"];

// ---------------------------------------------------------------------------
// Toast + banner
// ---------------------------------------------------------------------------
let toastTimer;
function toast(msg, kind = "ok", ms = 3200) {
  const t = $("toast");
  t.textContent = msg;
  t.className = `toast ${kind}`;
  t.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (t.hidden = true), ms);
}

function setBanner(text, { error = false, action = null } = {}) {
  const b = $("banner");
  if (!text) {
    b.hidden = true;
    b.textContent = "";
    return;
  }
  b.className = `banner${error ? " err" : ""}`;
  b.innerHTML = `<span>${h(text)}</span>`;
  if (action) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "btn btn-primary";
    btn.textContent = action.label;
    btn.addEventListener("click", action.fn);
    b.appendChild(btn);
  }
  b.hidden = false;
}

function handleError(e, context) {
  console.warn(`[${context}]`, e);
  if (e instanceof AuthRequiredError) {
    setBanner(MOCK ? e.message : "Sign in with Microsoft to sync with the PC.", {
      action: { label: "Sign in", fn: () => doSignIn() },
    });
  } else if (e instanceof NetworkError) {
    const when = state.fetchedAt ? ` Showing data saved ${fmtAgo(state.fetchedAt)}.` : "";
    setBanner(`You're offline.${when} New items are saved on this phone and upload later.`);
  } else if (e instanceof NotFoundError && context === "refresh") {
    setBanner(`No status.json found in OneDrive${CONFIG.phoneSyncPath}. Has the PC bridge run yet?`, { error: true });
  } else {
    setBanner(`Sync problem: ${e.message || e}`, { error: true });
  }
}

// ---------------------------------------------------------------------------
// Routing / tabs
// ---------------------------------------------------------------------------
function currentView() {
  const v = location.hash.replace(/^#/, "");
  return VIEWS.includes(v) ? v : "home";
}

function route() {
  const v = currentView();
  for (const name of VIEWS) $(`view-${name}`).hidden = name !== v;
  document.querySelectorAll(".tab").forEach((a) => {
    if (a.dataset.view === v) a.setAttribute("aria-current", "page");
    else a.removeAttribute("aria-current");
  });
  $("view-title").textContent = $(`view-${v}`).dataset.title;
  document.title = `${$(`view-${v}`).dataset.title} · Family Budget`;
  window.scrollTo(0, 0);
  if (v === "add") renderAdd();
  if (v === "settings") renderSettings();
}

// ---------------------------------------------------------------------------
// Data refresh
// ---------------------------------------------------------------------------
async function refresh({ quiet = false } = {}) {
  if (state.refreshing) return;
  state.refreshing = true;
  $("refresh-btn").classList.add("spinning");
  $("refresh-btn").disabled = true;
  try {
    if (!isOnline()) throw new NetworkError();
    const [status, review] = await Promise.all([
      drive.readJson("status.json"),
      drive.readJson("review_queue.json").catch((e) => {
        if (e instanceof NotFoundError) return { schema_version: 1, items: [] };
        throw e;
      }),
    ]);
    if (!status || typeof status !== "object" || !Array.isArray(status.categories)) {
      throw new Error("status.json is not in the expected format");
    }
    if (status.schema_version !== 1) console.warn("Unexpected status schema_version", status.schema_version);
    state.status = status;
    state.review = review && Array.isArray(review.items) ? review : { items: [] };
    state.fetchedAt = isoLocal();
    store.set(K("status"), state.status);
    store.set(K("review"), state.review);
    store.set(K("fetchedAt"), state.fetchedAt);
    // Un-hide decided items once the PC has removed them from the queue.
    const live = new Set(state.review.items.map((i) => i.review_id));
    for (const id of Object.keys(state.hidden)) if (!live.has(id)) delete state.hidden[id];
    store.set(K("hiddenReviews"), state.hidden);
    setBanner(null);
    if (!quiet) toast("Updated");
  } catch (e) {
    handleError(e, "refresh");
  } finally {
    state.refreshing = false;
    $("refresh-btn").classList.remove("spinning");
    $("refresh-btn").disabled = false;
    renderHome();
    renderReview();
    renderAdd();
  }
  flushOutbox();
  loadHistory(); // second, bigger file: enables the month picker when it arrives
}

// ---------------------------------------------------------------------------
// Outbox (IndexedDB) — every action is saved locally first, then uploaded.
// ---------------------------------------------------------------------------
let flushChain = Promise.resolve();
function flushOutbox() {
  const p = flushChain.then(doFlush);
  flushChain = p.catch(() => {});
  return p;
}

async function doFlush() {
  const sent = new Set();
  let items = await outboxList(MODE);
  if (items.length && isOnline()) {
    for (const it of items) {
      try {
        await drive.putFile(it.path, it.body, it.contentType);
        await outboxDelete(it.id);
        sent.add(it.id);
        onItemSent(it);
      } catch (e) {
        it.attempts = (it.attempts || 0) + 1;
        it.lastError = e.message || String(e);
        await outboxPut(it);
        if (e instanceof NetworkError || e instanceof AuthRequiredError) {
          handleError(e, "upload");
          break; // no point trying the rest now
        }
        // Other HTTP errors: leave this one queued, keep going with the rest.
      }
    }
  }
  await updateOutboxUi();
  return sent;
}

function onItemSent(it) {
  if (it.kind === "csv") {
    const rec = state.csvHistory.find((r) => r.id === it.id);
    if (rec) {
      rec.state = "uploaded";
      store.set(K("csvHistory"), state.csvHistory);
      renderCsvHistory();
    }
  }
}

/** Save an action to the outbox and try to upload it right away. Returns true if uploaded. */
async function submitAction({ kind, path, body, contentType, label }) {
  const item = {
    id: uuid(), mode: MODE, kind, path, body, contentType, label,
    createdAt: isoLocal(), attempts: 0, lastError: null,
  };
  await outboxPut(item);
  const sent = await flushOutbox();
  return { id: item.id, uploaded: sent.has(item.id) };
}

async function updateOutboxUi() {
  state.outbox = await outboxList(MODE);
  const n = state.outbox.length;
  $("outbox-badge").hidden = n === 0;
  $("outbox-count").textContent = n;
  $("outbox-badge").setAttribute("aria-label", `${n} item${n === 1 ? "" : "s"} waiting to upload`);
  renderPendingLine();
  if (currentView() === "settings") renderOutboxList();
}

// ---------------------------------------------------------------------------
// HOME
// ---------------------------------------------------------------------------
function renderHome() {
  const s = state.status;
  const hist = hasHistory(state.history) ? state.history : null;
  const any = !!(s || hist);
  $("home-empty").hidden = any;
  $("home-content").hidden = !any;
  renderPeriodPicker();
  if (!any) {
    $("home-month").textContent = fmtMonth(todayLocal().slice(0, 7));
    $("home-updated").textContent = "never";
    $("home-empty-detail").textContent = MOCK
      ? "Tap refresh to load the sample data."
      : getAccount()
        ? "Tap refresh. If this persists, the PC bridge may not have published status.json yet."
        : "Sign in with Microsoft (Settings), then refresh.";
    return;
  }
  const v = buildView(state.period, s, hist);
  state.view = v;
  $("home-month").textContent = v.label;
  const gen = s?.generated_at || hist?.generated_at;
  const ageH = (Date.now() - new Date(gen).getTime()) / 36e5;
  $("home-updated").innerHTML =
    `${h(fmtDateTime(gen))} <span class="muted">(${h(fmtAgo(gen))})</span>` +
    (ageH > 36 ? ` <strong style="color:var(--warn)">· may be out of date</strong>` : "");

  $("kpis").innerHTML = kpisHtml(v);

  // Bridge status + pending + unmatched (always about "now", not the selected period)
  const run = s?.last_bridge_run;
  $("bridge-dot").className = `dot ${run ? (run.ok ? "ok" : "bad") : ""}`;
  $("bridge-at").textContent = run ? `${fmtDateTime(run.at)} · ${run.ok ? "OK" : "Problem"}` : "unknown";
  $("bridge-msg").textContent = run?.message || "";
  renderPendingLine();
  const unmatched = Array.isArray(s?.unmatched_card_entries) ? s.unmatched_card_entries : [];
  $("unmatched-section").hidden = unmatched.length === 0;
  $("unmatched-list").innerHTML = unmatched
    .map(
      (u) => `<li class="tx">
        <div class="tx-main"><div class="tx-desc">${h(u.description)}</div>
        <div class="tx-meta">${h(fmtDate(u.date))} · ${h(u.category || "")}${u.added_by ? ` · ${h(u.added_by)}` : ""}${
          u.days_waiting != null ? ` · waiting ${h(u.days_waiting)} day${u.days_waiting === 1 ? "" : "s"}` : ""
        }</div></div>
        <span class="amt${u.amount > 0 ? " in" : ""}">${fmtSigned(u.amount)}</span></li>`
    )
    .join("");

  // Budget vs actual
  const cats = sortedCategories(v);
  const CAT_LIMIT = 8;
  const shownCats = state.catShowAll ? cats : cats.slice(0, CAT_LIMIT);
  $("cat-h").firstChild.textContent = `Budget vs actual `;
  $("cat-list").innerHTML = shownCats.map(categoryRowHtml).join("") || `<li class="muted small">No categories.</li>`;
  $("cat-more").hidden = cats.length <= CAT_LIMIT;
  $("cat-more").textContent = state.catShowAll ? "Show fewer" : `Show all ${cats.length} categories`;

  // Charts
  $("donut").innerHTML = donutHtml(v);
  const split = splitHtml(v, hist?.spending_group_targets);
  $("split-sec").hidden = !split;
  $("split").innerHTML = split || "";
  const trend = trendHtml(hist, v.period, s);
  $("trend-sec").hidden = !trend;
  $("trend").innerHTML = trend || "";
  const proj = hist ? projectionsHtml(hist) : null;
  $("proj-sec").hidden = !proj;
  $("proj").innerHTML = proj || "";
  if (hist) {
    const sb = subsHtml(hist);
    const sm = smallHtml(hist);
    $("subs-sum").textContent = sb.summary;
    $("subs-list").innerHTML = sb.list;
    $("small-sum").textContent = sm.summary;
    $("small-list").innerHTML = sm.list;
  }
  $("extras-sec").hidden = !hist;

  renderTransactions();
}

function renderPeriodPicker() {
  const sel = $("period-select");
  const opts = periodOptions(state.history);
  sel.hidden = opts.length === 0;
  $("home-month").hidden = opts.length > 0;
  if (!opts.length) return;
  const cur = state.period || state.status?.month || state.history.current_month;
  const html = opts.map((o) => `<option value="${h(o.value)}">${h(o.label)}</option>`).join("");
  if (sel.dataset.html !== html) {
    sel.innerHTML = html;
    sel.dataset.html = html;
  }
  sel.value = opts.some((o) => o.value === cur) ? cur : opts[0].value;
}

function renderTransactions() {
  const v = state.view;
  if (!v) return;
  // Category filter: categories present in this period
  const catsInPeriod = [...new Set(v.txs.map((t) => t.category).filter(Boolean))].sort();
  if (state.txCat && !catsInPeriod.includes(state.txCat)) state.txCat = "";
  $("tx-cat").innerHTML =
    `<option value="">All categories</option>` + catsInPeriod.map((c) => `<option value="${h(c)}">${h(c)}</option>`).join("");
  $("tx-cat").value = state.txCat;
  $("tx-h").textContent = v.txSource === "recent" ? "Recent transactions" : `Transactions · ${v.label}`;
  const list = filterTxs(v.txs, { category: state.txCat, query: state.txQuery });
  const out = list.filter((t) => t.amount < 0).reduce((a, t) => a - t.amount, 0);
  const inn = list.filter((t) => t.amount > 0).reduce((a, t) => a + t.amount, 0);
  $("tx-summary").textContent = list.length
    ? `${list.length} transaction${list.length === 1 ? "" : "s"} · ${fmtMoney0(out)} out · ${fmtMoney0(inn)} in` +
      (v.txSource === "recent" ? " · last 30 days" : "")
    : "No matching transactions.";
  $("tx-list").innerHTML = list.slice(0, state.txLimit).map(txRowHtml).join("");
  $("tx-more").hidden = list.length <= state.txLimit;
  $("tx-more").textContent = `Show more (${list.length - state.txLimit} left)`;
}

function openCategory(name) {
  const v = state.view;
  const c = v?.categories.find((x) => x.name === name);
  if (!c) return;
  const txs = v.txs.filter((t) => t.category === name);
  $("cd-title").textContent = name;
  const pctText = c.budget > 0 ? `${Math.round(c.pct * 100)}% used` : "no budget";
  $("cd-sub").textContent =
    `${v.label}: ${fmtMoney(c.spent)} of ${fmtMoney(c.budget)} · ${pctText}` +
    (c.over ? ` · ${fmtMoney(c.spent - c.budget)} over` : "") +
    (v.txSource === "recent" ? " · transactions: last 30 days only" : "");
  $("cd-bar").innerHTML = `<div class="${barClass(c.pct, c.over)}" role="img" aria-label="${h(pctText)}"><span style="width:${Math.min(c.pct, 1) * 100}%"></span></div>`;
  $("cd-list").innerHTML = txs.map(txRowHtml).join("") || `<li class="muted small">No transactions in this period.</li>`;
  $("cat-dialog").showModal();
}

async function loadHistory() {
  if (!isOnline()) return;
  try {
    const hist = await drive.readJson("history.json");
    if (!hist || !Array.isArray(hist.months)) throw new Error("history.json is not in the expected format");
    state.history = hist;
    store.set(K("history"), hist);
  } catch (e) {
    if (e instanceof NotFoundError) {
      // Bridge hasn't published history yet: behave as before (picker hidden).
      state.history = null;
      state.period = null;
      store.remove(K("history"));
    } else {
      console.warn("history.json not loaded; keeping saved copy", e);
    }
  }
  renderHome();
}
function renderPendingLine() {
  const s = state.status;
  const p = s?.pending || {};
  const parts = [];
  const plural = (n, one, many) => `${n} ${n === 1 ? one : many}`;
  if (p.entries) parts.push(plural(p.entries, "entry", "entries"));
  if (p.review_decisions) parts.push(plural(p.review_decisions, "review decision", "review decisions"));
  if (p.csv) parts.push(plural(p.csv, "CSV", "CSVs"));
  let text = parts.length ? `In OneDrive, waiting for the PC: ${parts.join(" · ")}.` : "Nothing waiting for the PC.";
  const local = state.outbox.length;
  if (local) text += ` ${local} item${local === 1 ? "" : "s"} still on this phone (not uploaded yet).`;
  $("pending-line").textContent = text;
}

// ---------------------------------------------------------------------------
// Category picker (shared by Add + Review)
// ---------------------------------------------------------------------------
const recentKey = () => `fb.recentCats.${state.user || "anon"}`;
const validCategories = () => state.status?.valid_categories || [];
const incomeCategories = () =>
  new Set((state.status?.categories || []).filter((c) => c.type === "income").map((c) => c.name));

function recentCategories() {
  const valid = new Set(validCategories());
  return store.get(recentKey(), []).filter((c) => valid.has(c));
}

function rememberCategory(cat) {
  const list = [cat, ...store.get(recentKey(), []).filter((c) => c !== cat)].slice(0, 8);
  store.set(recentKey(), list);
}

function fillCategoryPicker(select, chipsEl, { income = false, keep = true } = {}) {
  const prev = keep ? select.value : "";
  const valid = validCategories();
  const recent = recentCategories();
  const incomeSet = incomeCategories();
  const rest = valid.filter((c) => !recent.includes(c));
  // Income entries: income categories first. Expenses: income categories last.
  const preferred = rest.filter((c) => incomeSet.has(c) === income);
  const others = rest.filter((c) => incomeSet.has(c) !== income);
  const opt = (c) => `<option value="${h(c)}">${h(c)}</option>`;
  let html = `<option value="">${valid.length ? "Choose a category…" : "No categories yet — refresh first"}</option>`;
  if (recent.length) html += `<optgroup label="Recently used">${recent.map(opt).join("")}</optgroup>`;
  if (preferred.length) html += `<optgroup label="${income ? "Income" : "All categories"}">${preferred.map(opt).join("")}</optgroup>`;
  if (others.length) html += `<optgroup label="${income ? "Other categories" : "Income"}">${others.map(opt).join("")}</optgroup>`;
  select.innerHTML = html;
  select.disabled = !valid.length;
  if (prev && valid.includes(prev)) select.value = prev;

  const chips = recent.slice(0, 4);
  chipsEl.innerHTML = chips
    .map((c) => `<button type="button" class="chip" data-cat="${h(c)}" aria-pressed="${c === select.value}">${h(c)}</button>`)
    .join("");
}

function wireChips(select, chipsEl) {
  chipsEl.addEventListener("click", (e) => {
    const b = e.target.closest(".chip");
    if (!b) return;
    select.value = b.dataset.cat;
    select.dispatchEvent(new Event("change"));
  });
  select.addEventListener("change", () => {
    chipsEl.querySelectorAll(".chip").forEach((c) => c.setAttribute("aria-pressed", String(c.dataset.cat === select.value)));
    select.removeAttribute("aria-invalid");
  });
}

// ---------------------------------------------------------------------------
// ADD
// ---------------------------------------------------------------------------
const addKind = () => document.querySelector('input[name="kind"]:checked').value;

function renderAdd() {
  const income = addKind() === "income";
  $("amount-sign").textContent = income ? "+$" : "−$";
  $("amount-sign").classList.toggle("in", income);
  fillCategoryPicker($("add-category"), $("add-recent"), { income });
  if (!$("add-date").value) $("add-date").value = todayLocal();
  $("add-date").max = maxEntryDate();
  const payment = paymentChoice();
  document.querySelectorAll('input[name="payment"]').forEach((r) => (r.checked = r.value === payment));
  $("pay-help").textContent =
    payment === "card"
      ? income
        ? "Arrives by bank deposit. The PC matches it to the bank statement so it isn't counted twice."
        : "The PC matches it to the card/bank statement later so it isn't counted twice."
      : "Cash is never matched against statements.";
  $("add-save").disabled = !validCategories().length;
}

// Card/Cash choice is remembered per device; first-time default is "card".
const paymentChoice = () => (store.get("fb.payment", "card") === "cash" ? "cash" : "card");

/** Bridge rejects dates more than 7 days in the future. */
function maxEntryDate() {
  const d = new Date();
  d.setDate(d.getDate() + 7);
  return todayLocal(d);
}

const MAX_TEXT = 200; // bridge limit for description and note

function parseAmount(str) {
  const clean = String(str).replace(/[$,\s]/g, "");
  if (!/^\d*\.?\d{0,2}$/.test(clean) || clean === "" || clean === ".") return NaN;
  return Math.round(parseFloat(clean) * 100) / 100;
}

function setErr(inputId, errId, msg) {
  $(errId).textContent = msg || "";
  if (msg) $(inputId).setAttribute("aria-invalid", "true");
  else $(inputId).removeAttribute("aria-invalid");
}

async function onAddSubmit(e) {
  e.preventDefault();
  const amt = parseAmount($("add-amount").value);
  const category = $("add-category").value;
  const description = $("add-desc").value.trim();
  const date = $("add-date").value;
  let bad = null;
  if (!(amt > 0) || amt >= 1e7) { setErr("add-amount", "amount-err", "Enter an amount greater than 0 (e.g. 23.50)."); bad = bad || "add-amount"; }
  else setErr("add-amount", "amount-err", "");
  if (!validCategories().includes(category)) { setErr("add-category", "cat-err", "Pick a category."); bad = bad || "add-category"; }
  else setErr("add-category", "cat-err", "");
  const income = addKind() === "income";
  if (validCategories().includes(category) && incomeCategories().has(category) && !income) {
    setErr("add-category", "cat-err", `"${category}" is an income category. Switch to Income, or pick another category.`);
    bad = bad || "add-category";
  }
  if (!description) { setErr("add-desc", "desc-err", "Add a short description."); bad = bad || "add-desc"; }
  else if (description.length > MAX_TEXT) { setErr("add-desc", "desc-err", `Keep it under ${MAX_TEXT} characters.`); bad = bad || "add-desc"; }
  else setErr("add-desc", "desc-err", "");
  const note = $("add-note").value.trim().slice(0, MAX_TEXT);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) { $("add-date").value = todayLocal(); setErr("add-date", "date-err", ""); }
  else if (date > maxEntryDate()) { setErr("add-date", "date-err", "Date can't be more than 7 days ahead."); bad = bad || "add-date"; }
  else setErr("add-date", "date-err", "");
  if (bad) return $(bad).focus();
  if (!ensureUserSync()) return;

  const payment = paymentChoice();
  const id = uuid();
  const entry = {
    schema_version: 1,
    id,
    date: $("add-date").value,
    description,
    amount: income ? amt : -amt, // SPEC: negative = money out, positive = money in
    category,
    note,
    payment,
    added_by: state.user,
    created_at: isoLocal(),
  };
  const btn = $("add-save");
  btn.disabled = true;
  btn.classList.add("busy");
  try {
    const { uploaded } = await submitAction({
      kind: "entry",
      path: `inbox/entries/${id}.json`,
      body: JSON.stringify(entry, null, 2),
      contentType: "application/json",
      label: `${fmtSigned(entry.amount)} ${category} (${payment}) — ${description}`,
    });
    rememberCategory(category);
    toast(
      uploaded
        ? `Saved ${fmtMoney(amt)} · ${category}. The PC will add it on its next sync.`
        : `Saved ${fmtMoney(amt)} on this phone. It will upload when you're back online.`,
      uploaded ? "ok" : "info",
      4200
    );
    $("add-amount").value = "";
    $("add-desc").value = "";
    $("add-note").value = "";
    $("add-date").value = todayLocal();
    $("add-category").value = "";
    renderAdd();
  } catch (err) {
    console.error(err);
    toast(`Could not save: ${err.message}`, "err", 5000);
  } finally {
    btn.classList.remove("busy");
    btn.disabled = !validCategories().length;
  }
}

// ---------------------------------------------------------------------------
// REVIEW
// ---------------------------------------------------------------------------
function visibleReviewItems() {
  return (state.review?.items || []).filter((i) => !state.hidden[i.review_id]);
}

function renderReview() {
  const items = visibleReviewItems();
  const total = (state.review?.items || []).length;
  const hiddenCount = total - items.length;
  $("review-list").innerHTML = items
    .map(
      (i) => `<li><button type="button" class="review-item" data-id="${h(i.review_id)}">
        <div class="tx-main"><div class="tx-desc">${h(i.description)}</div>
        <div class="tx-meta">${h(fmtDate(i.date))}<span class="reason">${h(i.reason || "REVIEW")}</span></div></div>
        <span class="amt${i.amount > 0 ? " in" : ""}">${fmtSigned(i.amount)}</span></button></li>`
    )
    .join("");
  $("review-empty").hidden = items.length > 0 || !state.review;
  $("review-sub").hidden = items.length === 0;
  $("review-hidden-note").hidden = hiddenCount === 0;
  $("review-hidden-note").textContent = `${hiddenCount} decided on this phone — they'll drop off after the PC's next sync.`;
  const badge = $("review-badge");
  badge.hidden = items.length === 0;
  badge.textContent = items.length;
  badge.setAttribute("aria-label", `${items.length} to review`);
}

function openReview(id) {
  const item = (state.review?.items || []).find((i) => i.review_id === id);
  if (!item) return;
  state.reviewing = item;
  $("rd-desc").textContent = item.description;
  $("rd-date").textContent = fmtDate(item.date);
  $("rd-amount").textContent = fmtSigned(item.amount);
  $("rd-reason").textContent = item.reason || "Review";
  fillCategoryPicker($("rd-category"), $("rd-recent"), { income: item.amount > 0, keep: false });
  $("rd-once").checked = false;
  $("rd-pattern").value = item.suggested_pattern || "";
  $("rd-once").checked = item.suggested_pattern === ""; // bridge: "" means one-time is suggested
  syncOnce();
  setErr("rd-category", "rd-cat-err", "");
  $("review-dialog").showModal();
}

function syncOnce() {
  const once = $("rd-once").checked;
  $("rd-pattern").disabled = once;
  $("rd-pattern-field").setAttribute("aria-disabled", String(once));
}

async function onReviewSubmit(e) {
  e.preventDefault();
  const item = state.reviewing;
  if (!item) return;
  const category = $("rd-category").value;
  if (!validCategories().includes(category)) {
    setErr("rd-category", "rd-cat-err", "Pick a category.");
    return $("rd-category").focus();
  }
  if (!ensureUserSync()) return;
  const pattern = $("rd-pattern").value.trim();
  const id = uuid();
  const decision = {
    schema_version: 1,
    id,
    review_id: item.review_id,
    category,
    rule_pattern: $("rd-once").checked || !pattern ? null : pattern,
    decided_by: state.user,
    decided_at: isoLocal(),
  };
  const btn = $("rd-submit");
  btn.disabled = true;
  btn.classList.add("busy");
  try {
    const { uploaded } = await submitAction({
      kind: "review",
      path: `inbox/review_decisions/${id}.json`,
      body: JSON.stringify(decision, null, 2),
      contentType: "application/json",
      label: `Review: ${item.description} → ${category}`,
    });
    rememberCategory(category);
    state.hidden[item.review_id] = decision.decided_at;
    store.set(K("hiddenReviews"), state.hidden);
    $("review-dialog").close();
    renderReview();
    toast(uploaded ? `${category} saved for “${item.description}”.` : "Decision saved on this phone; it will upload when online.", uploaded ? "ok" : "info");
  } catch (err) {
    console.error(err);
    toast(`Could not save: ${err.message}`, "err", 5000);
  } finally {
    btn.disabled = false;
    btn.classList.remove("busy");
  }
}

// ---------------------------------------------------------------------------
// UPLOAD
// ---------------------------------------------------------------------------
function fileProblem(f) {
  if (!/\.csv$/i.test(f.name)) return "Not a .csv file";
  if (f.size === 0) return "File is empty";
  if (f.size > CONFIG.maxCsvBytes) return `Too large (max ${fmtBytes(CONFIG.maxCsvBytes)})`;
  return null;
}

function renderPicked() {
  $("csv-list").innerHTML = state.pickedFiles
    .map((f, idx) => {
      const prob = fileProblem(f);
      return `<li class="file-item"><div><div class="file-name">${h(f.name)}</div>
        <div class="small ${prob ? "" : "muted"}" ${prob ? 'style="color:var(--danger)"' : ""}>${fmtBytes(f.size)}${prob ? ` · ${h(prob)}` : ""}</div></div>
        <button type="button" class="btn btn-ghost" data-remove="${idx}" aria-label="Remove ${h(f.name)}">Remove</button></li>`;
    })
    .join("");
  $("csv-upload").disabled = !state.pickedFiles.some((f) => !fileProblem(f));
  const n = state.pickedFiles.filter((f) => !fileProblem(f)).length;
  $("csv-upload").textContent = n > 1 ? `Upload ${n} files` : "Upload";
}

function renderCsvHistory() {
  const hist = state.csvHistory;
  $("csv-history-empty").hidden = hist.length > 0;
  $("csv-history").innerHTML = hist
    .map(
      (r) => `<li class="file-item"><div><div class="file-name">${h(r.name)}</div>
      <div class="small muted">${fmtBytes(r.size)} · ${h(fmtDateTime(r.at))}</div></div>
      <span class="file-state ${r.state === "uploaded" ? "ok" : "queued"}">${r.state === "uploaded" ? "Uploaded" : "Waiting"}</span></li>`
    )
    .join("");
}

async function onUpload() {
  const files = state.pickedFiles.filter((f) => !fileProblem(f));
  if (!files.length || !ensureUserSync()) return;
  const btn = $("csv-upload");
  btn.disabled = true;
  btn.classList.add("busy");
  let ok = 0;
  let queued = 0;
  try {
    for (const f of files) {
      const buf = await f.arrayBuffer(); // raw bytes, unchanged
      const path = `inbox/csv/${stampLocal()}_${state.user}_${safeName(f.name)}.csv`;
      const res = await submitAction({ kind: "csv", path, body: buf, contentType: "text/csv", label: `CSV: ${f.name}` });
      state.csvHistory.unshift({ id: res.id, name: f.name, size: f.size, path, at: isoLocal(), state: res.uploaded ? "uploaded" : "queued" });
      res.uploaded ? ok++ : queued++;
    }
    state.csvHistory = state.csvHistory.slice(0, 20);
    store.set(K("csvHistory"), state.csvHistory);
    state.pickedFiles = [];
    $("csv-input").value = "";
    renderPicked();
    renderCsvHistory();
    if (queued === 0) toast(`Uploaded ${ok} file${ok === 1 ? "" : "s"}. The PC will import on its next sync.`);
    else if (ok === 0) toast(`Saved ${queued} file${queued === 1 ? "" : "s"} on this phone. ${queued === 1 ? "It" : "They"} will upload when you're back online.`, "info", 4500);
    else toast(`${ok} uploaded, ${queued} saved on this phone to upload when online.`, "info", 4500);
  } catch (err) {
    console.error(err);
    toast(`Upload failed: ${err.message}`, "err", 5000);
  } finally {
    btn.classList.remove("busy");
    renderPicked();
  }
}

// ---------------------------------------------------------------------------
// SETTINGS
// ---------------------------------------------------------------------------
function renderSettings() {
  $("who-seg").innerHTML = CONFIG.users
    .map(
      (u) => `<label class="seg-opt"><input type="radio" name="who" value="${h(u)}" ${u === state.user ? "checked" : ""}><span>${h(u)}</span></label>`
    )
    .join("");

  const acct = getAccount();
  if (MOCK) {
    $("account-line").textContent = "Mock mode — no Microsoft sign-in needed. Nothing is sent to OneDrive.";
    $("signin-btn").hidden = true;
    $("signout-btn").hidden = true;
  } else if (acct) {
    $("account-line").textContent = `Signed in as ${acct.name || ""} (${acct.username})`;
    $("signin-btn").hidden = true;
    $("signout-btn").hidden = false;
  } else {
    const le = getLoadError();
    $("account-line").textContent = le ? `Sign-in unavailable: ${le.message}` : "Not signed in.";
    $("signin-btn").hidden = false;
    $("signout-btn").hidden = true;
  }

  $("mock-toggle").checked = MOCK;
  $("mock-toggle").disabled = NO_CLIENT_ID;
  $("mock-note").textContent = NO_CLIENT_ID
    ? "Always on until a Microsoft client ID is set in config.js."
    : "Fictional sample data stored only on this phone.";
  $("mock-tools").hidden = !MOCK;
  $("offline-toggle").checked = !!store.get("fb.mock.offline", false);
  $("app-version").textContent = APP_VERSION;
  renderOutboxList();
  if (MOCK) renderMockFiles();
}

function renderOutboxList() {
  const items = state.outbox;
  $("outbox-summary").textContent = items.length
    ? `${items.length} item${items.length === 1 ? "" : "s"} saved on this phone, waiting to upload.`
    : "Nothing waiting. Everything has been uploaded.";
  $("outbox-retry").hidden = items.length === 0;
  $("outbox-list").innerHTML = items
    .map(
      (i) => `<li class="file-item"><div><div class="file-name">${h(i.label || i.path)}</div>
      <div class="small muted">${h(fmtDateTime(i.createdAt))}${i.lastError ? ` · last error: ${h(i.lastError)}` : ""}</div></div>
      <button type="button" class="btn btn-ghost" data-discard="${h(i.id)}" aria-label="Discard ${h(i.label || "item")}">Discard</button></li>`
    )
    .join("");
}

async function renderMockFiles() {
  const f = await drive.files();
  const line = (x, extra = "") => `<li>${h(x.path)}${extra}</li>`;
  $("mock-files").innerHTML =
    [
      ...f.inbox.map((x) => line(x, " (waiting)")),
      ...f.processed.slice(-10).map((x) => line(x, " (processed)")),
      ...f.errors.slice(-10).map((x) => line(x, ` (error: ${h(x.error)})`)),
    ].join("") || "<li>Empty</li>";
}

function updateNetUi() {
  $("net-pill").hidden = isOnline();
  $("mock-pill").hidden = !MOCK;
}

async function doSignIn() {
  try {
    if (getAccount()) await reauthenticate(); // token expired: re-consent for the same account
    else await signIn();
  } catch (e) {
    handleError(e, "signin");
  }
}

// ---------------------------------------------------------------------------
// Who am I (first launch)
// ---------------------------------------------------------------------------
function ensureUserSync() {
  if (state.user && CONFIG.users.includes(state.user)) return true;
  askUser();
  return false;
}

function askUser() {
  return new Promise((resolve) => {
    const dlg = $("who-dialog");
    $("who-buttons").innerHTML = CONFIG.users
      .map((u) => `<button type="button" class="btn btn-primary btn-big" data-user="${h(u)}">I'm ${h(u)}</button>`)
      .join("");
    const onClick = (e) => {
      const b = e.target.closest("[data-user]");
      if (!b) return;
      setUser(b.dataset.user);
      $("who-buttons").removeEventListener("click", onClick);
      dlg.close();
      resolve(state.user);
    };
    $("who-buttons").addEventListener("click", onClick);
    if (!dlg.open) dlg.showModal();
  });
}

function setUser(u) {
  state.user = u;
  store.set("fb.user", u);
}

// ---------------------------------------------------------------------------
// Pull to refresh (home)
// ---------------------------------------------------------------------------
function wirePullToRefresh() {
  const ptr = $("ptr");
  let startY = null;
  let dist = 0;
  window.addEventListener("touchstart", (e) => {
    if (currentView() !== "home" || window.scrollY > 0 || state.refreshing || document.querySelector("dialog[open]")) return;
    startY = e.touches[0].clientY;
    dist = 0;
  }, { passive: true });
  window.addEventListener("touchmove", (e) => {
    if (startY == null) return;
    dist = e.touches[0].clientY - startY;
    if (dist <= 0 || window.scrollY > 0) { ptr.style.height = "0px"; return; }
    ptr.style.height = `${Math.min(dist / 2, 56)}px`;
    $("ptr-text").textContent = dist > 110 ? "Release to refresh" : "Pull to refresh";
  }, { passive: true });
  window.addEventListener("touchend", async () => {
    if (startY == null) return;
    const go = dist > 110;
    startY = null;
    if (!go) { ptr.style.height = "0px"; return; }
    ptr.classList.add("loading");
    $("ptr-text").textContent = "Refreshing…";
    await refresh();
    ptr.classList.remove("loading");
    ptr.style.height = "0px";
  });
}

// ---------------------------------------------------------------------------
// Wiring
// ---------------------------------------------------------------------------
function wire() {
  window.addEventListener("hashchange", route);
  $("refresh-btn").addEventListener("click", () => refresh());
  $("tx-more").addEventListener("click", () => { state.txLimit += 50; renderTransactions(); });
  $("cat-more").addEventListener("click", () => { state.catShowAll = !state.catShowAll; renderHome(); });
  $("period-select").addEventListener("change", (e) => {
    const cur = state.status?.month || state.history?.current_month;
    state.period = e.target.value === cur ? null : e.target.value;
    state.txLimit = 30;
    renderHome();
  });
  $("cat-list").addEventListener("click", (e) => {
    const b = e.target.closest("[data-cat]");
    if (b) openCategory(b.dataset.cat);
  });
  $("cd-close").addEventListener("click", () => $("cat-dialog").close());
  $("cat-dialog").addEventListener("click", (e) => { if (e.target === $("cat-dialog")) $("cat-dialog").close(); });
  $("tx-cat").addEventListener("change", (e) => { state.txCat = e.target.value; state.txLimit = 30; renderTransactions(); });
  let searchTimer;
  $("tx-search").addEventListener("input", (e) => {
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => { state.txQuery = e.target.value; state.txLimit = 30; renderTransactions(); }, 150);
  });
  $("outbox-badge").addEventListener("click", () => {
    location.hash = "#settings";
    setTimeout(() => $("outbox-summary").scrollIntoView({ block: "center" }), 50);
  });

  // Add
  $("add-form").addEventListener("submit", onAddSubmit);
  for (const [inp, err] of [["add-amount", "amount-err"], ["add-category", "cat-err"], ["add-desc", "desc-err"]]) {
    $(inp).addEventListener(inp === "add-category" ? "change" : "input", () => setErr(inp, err, ""));
  }
  document.querySelectorAll('input[name="kind"]').forEach((r) => r.addEventListener("change", () => { setErr("add-category", "cat-err", ""); renderAdd(); }));
  document.querySelectorAll('input[name="payment"]').forEach((r) =>
    r.addEventListener("change", () => { store.set("fb.payment", r.value); renderAdd(); })
  );
  $("add-date").addEventListener("change", () => setErr("add-date", "date-err", ""));
  wireChips($("add-category"), $("add-recent"));
  $("add-amount").addEventListener("input", (e) => {
    // keep digits and one decimal point, max 2 decimals
    let v = e.target.value.replace(/[^\d.]/g, "");
    const i = v.indexOf(".");
    if (i >= 0) v = v.slice(0, i + 1) + v.slice(i + 1).replace(/\./g, "").slice(0, 2);
    if (v !== e.target.value) e.target.value = v;
  });

  // Review
  $("review-list").addEventListener("click", (e) => {
    const b = e.target.closest(".review-item");
    if (b) openReview(b.dataset.id);
  });
  wireChips($("rd-category"), $("rd-recent"));
  $("rd-once").addEventListener("change", syncOnce);
  $("review-form").addEventListener("submit", onReviewSubmit);
  $("rd-cancel").addEventListener("click", () => $("review-dialog").close());
  $("review-dialog").addEventListener("click", (e) => {
    if (e.target === $("review-dialog")) $("review-dialog").close(); // tap on backdrop
  });

  // Upload
  $("csv-input").addEventListener("change", (e) => {
    for (const f of e.target.files) {
      if (!state.pickedFiles.some((p) => p.name === f.name && p.size === f.size)) state.pickedFiles.push(f);
    }
    e.target.value = "";
    renderPicked();
  });
  $("csv-list").addEventListener("click", (e) => {
    const b = e.target.closest("[data-remove]");
    if (!b) return;
    state.pickedFiles.splice(Number(b.dataset.remove), 1);
    renderPicked();
  });
  $("csv-upload").addEventListener("click", onUpload);

  // Settings
  $("who-seg").addEventListener("change", (e) => {
    if (e.target.name === "who") {
      setUser(e.target.value);
      renderAdd();
      toast(`Hi ${state.user}! New items will be tagged with your name.`);
    }
  });
  $("signin-btn").addEventListener("click", doSignIn);
  $("signout-btn").addEventListener("click", async () => {
    if (!confirm("Sign out of Microsoft on this phone? Saved status stays until you clear it.")) return;
    try { await signOut(); } catch (e) { handleError(e, "signout"); }
  });
  $("outbox-retry").addEventListener("click", async () => {
    const before = state.outbox.length;
    await flushOutbox();
    const after = state.outbox.length;
    toast(after === 0 ? "All items uploaded." : `${before - after} uploaded, ${after} still waiting.`, after ? "info" : "ok");
  });
  $("outbox-list").addEventListener("click", async (e) => {
    const b = e.target.closest("[data-discard]");
    if (!b) return;
    if (!confirm("Discard this item? It has not been uploaded and will be lost.")) return;
    await outboxDelete(b.dataset.discard);
    await updateOutboxUi();
  });
  $("mock-toggle").addEventListener("change", (e) => {
    store.set("fb.mock", e.target.checked);
    const u = new URL(location.href);
    if (u.searchParams.has("mock")) {
      u.searchParams.delete("mock"); // otherwise ?mock=1 would switch it straight back on
      location.replace(u.pathname + u.search + u.hash);
    } else {
      location.reload();
    }
  });
  $("offline-toggle").addEventListener("change", (e) => {
    store.set("fb.mock.offline", e.target.checked);
    updateNetUi();
    if (!e.target.checked) { setBanner(null); refresh({ quiet: true }); }
    else setBanner("You're offline (simulated). New items are saved on this phone and upload later.");
  });
  $("mock-bridge").addEventListener("click", async () => {
    if (!MOCK) return;
    const run = await drive.simulateBridgeRun();
    toast(`Mock PC sync: ${run.message}`, run.ok ? "ok" : "info", 4500);
    await refresh({ quiet: true });
    renderMockFiles();
  });
  $("mock-reset").addEventListener("click", async () => {
    if (!confirm("Reset the sample data and fake drive?")) return;
    drive.reset();
    for (const k of ["status", "review", "fetchedAt", "hiddenReviews", "csvHistory", "history"]) store.remove(K(k));
    state.history = null;
    state.period = null;
    for (const i of await outboxList("mock")) await outboxDelete(i.id);
    state.hidden = {};
    state.csvHistory = [];
    renderCsvHistory();
    await refresh({ quiet: true });
    renderSettings();
    toast("Sample data reset.");
  });
  $("clear-cache").addEventListener("click", () => {
    if (!confirm("Clear saved budget data on this phone? Items waiting to upload are kept.")) return;
    for (const k of ["status", "review", "fetchedAt", "csvHistory", "history"]) store.remove(K(k));
    state.status = null;
    state.history = null;
    state.period = null;
    state.review = null;
    state.csvHistory = [];
    renderHome();
    renderReview();
    renderCsvHistory();
    toast("Saved data cleared.");
  });

  // Who-dialog must be answered
  $("who-dialog").addEventListener("cancel", (e) => e.preventDefault());

  // Connectivity
  window.addEventListener("online", () => { updateNetUi(); setBanner(null); refresh({ quiet: true }); });
  window.addEventListener("offline", () => { updateNetUi(); handleError(new NetworkError(), "net"); });
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState !== "visible") return;
    const age = state.fetchedAt ? Date.now() - new Date(state.fetchedAt).getTime() : Infinity;
    if (age > 5 * 60 * 1000) refresh({ quiet: true });
    else flushOutbox();
  });

  wirePullToRefresh();
}

function registerServiceWorker() {
  if (!("serviceWorker" in navigator)) return;
  navigator.serviceWorker.register("sw.js").catch((e) => console.warn("Service worker registration failed", e));
}

// ---------------------------------------------------------------------------
// Start
// ---------------------------------------------------------------------------
async function main() {
  registerServiceWorker();
  wire();
  updateNetUi();
  route();
  renderHome();
  renderReview();
  renderAdd();
  renderPicked();
  renderCsvHistory();
  await updateOutboxUi();

  if (!MOCK) {
    try {
      await initAuth();
    } catch (e) {
      console.warn("Auth init failed", e);
      if (!isOnline()) handleError(new NetworkError(), "auth");
      else setBanner(`Microsoft sign-in could not start: ${e.message}`, { error: true });
    }
  }

  if (!state.user || !CONFIG.users.includes(state.user)) await askUser();
  renderAdd();
  if (currentView() === "settings") renderSettings();

  if (!MOCK && !getAccount()) {
    if (isOnline()) {
      setBanner("Sign in with your Microsoft account to sync with the PC.", {
        action: { label: "Sign in", fn: doSignIn },
      });
    }
    return;
  }
  await refresh({ quiet: true });
}

main().catch((e) => {
  console.error(e);
  setBanner(`Something went wrong starting the app: ${e.message}`, { error: true });
});
