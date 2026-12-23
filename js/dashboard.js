// Dashboard: period views and hand-rolled SVG charts (no chart library).
// Data contract: status.json (fast, current month) + history.json (SPEC "DECISION 2026-12-22").
import { fmtMoney, fmtMoney0, fmtSigned, fmtMonth, fmtDate, escapeHtml as h } from "./util.js";

export const YTD = "ytd";
const MONTHS_SHORT = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const num = (x) => Number(x) || 0;
const monthShort = (ym) => MONTHS_SHORT[Number(String(ym).slice(5, 7)) - 1] || ym;

// ---------------------------------------------------------------------------
// Period model
// ---------------------------------------------------------------------------
export function hasHistory(history) {
  return !!(history && Array.isArray(history.months) && history.months.length);
}

export function periodOptions(history) {
  if (!hasHistory(history)) return [];
  const opts = [...history.months].reverse().map((m) => ({ value: m.month, label: fmtMonth(m.month) }));
  opts.push({ value: YTD, label: `Year to date (${history.year || String(history.months[0].month).slice(0, 4)})` });
  return opts;
}

export function periodLabel(period, history) {
  if (period === YTD) return `Year to date ${history?.year || ""}`.trim();
  return fmtMonth(period);
}

/**
 * Everything the dashboard shows for one period.
 * Current month uses status.json (rendered first, freshest); other months and YTD use history.json.
 */
export function buildView(period, status, history) {
  const hist = hasHistory(history) ? history : null;
  const curMonth = status?.month || hist?.current_month;
  const isYtd = period === YTD && !!hist;
  if (!isYtd && (!period || period === curMonth || !hist)) period = curMonth;

  let src;
  if (isYtd) {
    src = aggregate(hist.months);
  } else if (status && period === status.month) {
    const hm = hist?.months.find((m) => m.month === period);
    src = { ...status, spending_groups: hm?.spending_groups || null };
  } else {
    src = hist.months.find((m) => m.month === period) || hist.months[hist.months.length - 1];
  }

  // Transactions for the period
  let txs;
  let txSource;
  if (hist && Array.isArray(hist.transactions)) {
    const prefix = isYtd ? String(hist.year || curMonth.slice(0, 4)) : period;
    // Month totals follow the workbook's Post Date, so filter the list the same way.
    txs = hist.transactions.filter((t) => String(t.post_date || t.date).startsWith(prefix));
    // Status can be newer than history for the current month (e.g. a quick-add just synced).
    if (!isYtd && status && period === status.month) txs = mergeRecent(txs, status.recent_transactions, period);
    if (isYtd && status?.month) txs = mergeRecent(txs, status.recent_transactions, status.month);
    txSource = "history";
  } else {
    txs = status?.recent_transactions || [];
    txSource = "recent";
  }

  const categories = (src.categories || []).map((c) => {
    const budget = num(c.budget);
    const spent = num(c.spent);
    const remaining = c.remaining != null && !isYtd ? num(c.remaining) : budget - spent;
    const pct = budget > 0 ? spent / budget : spent > 0 ? Infinity : 0;
    return { ...c, budget, spent, remaining, pct, over: c.type !== "income" && budget > 0 && spent - budget > 0.005 };
  });

  return {
    period: isYtd ? YTD : period,
    label: isYtd ? periodLabel(YTD, hist) : fmtMonth(period),
    isYtd,
    isCurrent: !isYtd && period === curMonth,
    income: { budget: num(src.income?.budget), actual: num(src.income?.actual) },
    totals: { budget: num(src.totals?.budget), spent: num(src.totals?.spent) },
    categories,
    groups: Array.isArray(src.spending_groups) && src.spending_groups.length ? src.spending_groups : null,
    txs,
    txSource,
  };
}

function aggregate(months) {
  const cats = new Map();
  const groups = new Map();
  let anyGroups = false;
  const out = { income: { budget: 0, actual: 0 }, totals: { budget: 0, spent: 0 } };
  for (const m of months) {
    out.income.budget += num(m.income?.budget);
    out.income.actual += num(m.income?.actual);
    out.totals.budget += num(m.totals?.budget);
    out.totals.spent += num(m.totals?.spent);
    for (const c of m.categories || []) {
      const a = cats.get(c.name) || { name: c.name, group: c.group, type: c.type, budget: 0, spent: 0 };
      a.budget += num(c.budget);
      a.spent += num(c.spent);
      a.group = c.group ?? a.group;
      a.type = c.type ?? a.type;
      cats.set(c.name, a);
    }
    if (Array.isArray(m.spending_groups)) {
      anyGroups = true;
      for (const g of m.spending_groups) groups.set(g.name, (groups.get(g.name) || 0) + num(g.amount));
    }
  }
  out.categories = [...cats.values()];
  out.spending_groups = anyGroups ? [...groups].map(([name, amount]) => ({ name, amount })) : null;
  return out;
}

function mergeRecent(txs, recent, prefix) {
  if (!Array.isArray(recent)) return txs;
  const key = (t) => `${t.date}|${String(t.description).toUpperCase()}|${num(t.amount).toFixed(2)}`;
  const seen = new Set(txs.map(key));
  const extra = recent.filter((t) => String(t.date).startsWith(prefix) && !seen.has(key(t)));
  if (!extra.length) return txs;
  return [...extra, ...txs].sort((a, b) => String(b.date).localeCompare(String(a.date)));
}

// ---------------------------------------------------------------------------
// KPI cards
// ---------------------------------------------------------------------------
export function kpisHtml(v) {
  const tb = v.totals.budget;
  const ts = v.totals.spent;
  const left = tb - ts;
  const spentPct = tb > 0 ? ts / tb : 0;
  const incPct = v.income.budget > 0 ? v.income.actual / v.income.budget : 0;
  const over = v.categories.filter((c) => c.over);
  const bar = (pct, cls, label) =>
    `<div class="bar ${cls}" role="img" aria-label="${h(label)}"><span style="width:${Math.min(pct, 1) * 100}%"></span></div>`;
  const spentCls = ts > tb && tb > 0 ? "over" : spentPct >= 0.85 ? "warn" : "";
  return `
    <div class="card kpi">
      <p class="kpi-label">Income</p>
      <p class="kpi-value">${fmtMoney0(v.income.actual)}</p>
      <p class="kpi-sub">of ${fmtMoney0(v.income.budget)} expected</p>
      ${bar(incPct, "bar-income", `Income ${Math.round(incPct * 100)}% of expected`)}
    </div>
    <div class="card kpi">
      <p class="kpi-label">Spent</p>
      <p class="kpi-value${spentCls === "over" ? " over" : ""}">${fmtMoney0(ts)}</p>
      <p class="kpi-sub">of ${fmtMoney0(tb)} budget</p>
      ${bar(spentPct, spentCls, `Spent ${Math.round(spentPct * 100)}% of budget`)}
    </div>
    <div class="card kpi">
      <p class="kpi-label">${left >= 0 ? "Left to spend" : "Over budget"}</p>
      <p class="kpi-value${left < 0 ? " over" : ""}">${fmtMoney0(Math.abs(left))}</p>
      <p class="kpi-sub">${tb > 0 ? `${Math.round(Math.abs(left / tb) * 100)}% of budget` : "no budget"}</p>
    </div>
    <div class="card kpi">
      <p class="kpi-label">Categories over</p>
      <p class="kpi-value${over.length ? " over" : ""}">${over.length ? `<span aria-hidden="true">&#9650; </span>` : ""}${over.length}</p>
      <p class="kpi-sub">${over.length ? h(over.slice(0, 2).map((c) => c.name).join(", ")) + (over.length > 2 ? "…" : "") : "all within budget"}</p>
    </div>`;
}

// ---------------------------------------------------------------------------
// Budget vs actual (horizontal bars, sorted by % used)
// ---------------------------------------------------------------------------
export function barClass(pct, over) {
  return over ? "bar over" : pct >= 0.85 ? "bar warn" : "bar";
}

export function sortedCategories(v) {
  return v.categories
    .filter((c) => c.type !== "income" && (c.budget > 0 || c.spent > 0))
    .sort((a, b) => b.pct - a.pct || b.spent - a.spent);
}

export function categoryRowHtml(c) {
  const pctText = c.budget > 0 ? `${Math.round(c.pct * 100)}%` : c.spent > 0 ? "No budget" : "—";
  const right = c.over ? `<span class="over-amt">${fmtMoney(c.spent - c.budget)} over</span>` : `${fmtMoney(c.budget - c.spent)} left`;
  const label = `${c.name}: ${fmtMoney(c.spent)} of ${fmtMoney(c.budget)}, ${pctText} used${c.over ? ", over budget" : ""}`;
  return `<li><button type="button" class="cat${c.over ? " is-over" : ""}" data-cat="${h(c.name)}" aria-label="${h(label)}. Show transactions">
    <span class="cat-top">
      <span class="cat-name">${h(c.name)}${c.over ? '<span class="over-flag">OVER</span>' : ""}</span>
      <span class="cat-pct">${h(pctText)}</span>
    </span>
    <span class="${barClass(c.pct, c.over)}"><span style="width:${Math.min(c.pct, 1) * 100}%"></span></span>
    <span class="cat-sub"><span>${fmtMoney(c.spent)} of ${fmtMoney(c.budget)}</span><span>${right}</span></span>
  </button></li>`;
}

// ---------------------------------------------------------------------------
// Donut: where money goes, by group (top 5 + Other)
// ---------------------------------------------------------------------------
export function donutHtml(v) {
  const byGroup = new Map();
  for (const c of v.categories) {
    if (c.type === "income" || c.spent <= 0) continue;
    const g = c.group || c.name;
    byGroup.set(g, (byGroup.get(g) || 0) + c.spent);
  }
  let slices = [...byGroup].map(([name, amount]) => ({ name, amount })).sort((a, b) => b.amount - a.amount);
  if (!slices.length) return `<p class="muted small">No spending in this period.</p>`;
  if (slices.length > 6) {
    const rest = slices.slice(5).reduce((s, x) => s + x.amount, 0);
    slices = [...slices.slice(0, 5), { name: "Other", amount: rest, other: true }];
  }
  const total = slices.reduce((s, x) => s + x.amount, 0);
  const R = 62;
  const SW = 24;
  const C = 2 * Math.PI * R;
  const GAP = slices.length > 1 ? 2 : 0;
  let offset = 0;
  const arcs = slices
    .map((s, i) => {
      const len = (s.amount / total) * C;
      const color = s.other ? "var(--series-other)" : `var(--series-${i + 1})`;
      const dash = Math.max(len - GAP, 0.5);
      const el = `<circle cx="80" cy="80" r="${R}" fill="none" stroke="${color}" stroke-width="${SW}"
        stroke-dasharray="${dash.toFixed(2)} ${(C - dash).toFixed(2)}" stroke-dashoffset="${(-offset).toFixed(2)}"
        transform="rotate(-90 80 80)"><title>${h(s.name)}: ${fmtMoney0(s.amount)} (${Math.round((s.amount / total) * 100)}%)</title></circle>`;
      offset += len;
      s.color = color;
      return el;
    })
    .join("");
  const summary = slices.map((s) => `${s.name} ${Math.round((s.amount / total) * 100)}%`).join(", ");
  return `<div class="donut-wrap">
    <svg class="donut" viewBox="0 0 160 160" role="img" aria-label="${h(`Spending by group, total ${fmtMoney0(total)}: ${summary}`)}">
      ${arcs}
      <text x="80" y="76" text-anchor="middle" class="donut-total">${h(fmtMoney0(total))}</text>
      <text x="80" y="94" text-anchor="middle" class="donut-cap">spent</text>
    </svg>
    <ul class="legend">
      ${slices
        .map(
          (s) => `<li><span class="swatch" style="background:${s.color}"></span><span class="lg-name">${h(s.name)}</span>
          <span class="lg-val">${fmtMoney0(s.amount)}</span><span class="lg-pct">${Math.round((s.amount / total) * 100)}%</span></li>`
        )
        .join("")}
    </ul>
  </div>`;
}

// ---------------------------------------------------------------------------
// Needs / Wants / Save / Tuition vs targets
// ---------------------------------------------------------------------------
export function splitHtml(v, targets) {
  if (!v.groups || !Array.isArray(targets) || !targets.length) return null;
  const total = v.groups.reduce((s, g) => s + num(g.amount), 0);
  if (total <= 0) return null;
  const tmap = new Map(targets.map((t) => [t.name, num(t.target_pct)]));
  const names = [...new Set([...targets.map((t) => t.name), ...v.groups.map((g) => g.name)])];
  const rows = names.map((name) => {
    const amount = num(v.groups.find((g) => g.name === name)?.amount);
    const pct = (amount / total) * 100;
    const target = tmap.get(name);
    return { name, amount, pct, target };
  });
  const scale = Math.max(60, ...rows.map((r) => Math.max(r.pct, r.target || 0))) * 1.05;
  return `<p class="small muted">Share of ${fmtMoney0(total)} spending vs your target.</p>
  <ul class="split-list">
    ${rows
      .map((r) => {
        const diff = r.target != null ? r.pct - r.target : null;
        const off = diff != null && Math.abs(diff) > 5;
        const note =
          diff == null
            ? "no target"
            : `target ${r.target}% · ${diff >= 0 ? "+" : "−"}${Math.abs(Math.round(diff))} pt`;
        const label = `${r.name}: ${Math.round(r.pct)}% (${fmtMoney0(r.amount)}), ${note}`;
        return `<li class="split-row">
          <div class="split-top"><span class="split-name">${h(r.name)}</span>
            <span class="split-pct">${Math.round(r.pct)}%</span></div>
          <div class="split-track" role="img" aria-label="${h(label)}">
            <span class="split-fill" style="width:${(r.pct / scale) * 100}%"></span>
            ${r.target != null ? `<span class="split-target" style="left:${(r.target / scale) * 100}%"></span>` : ""}
          </div>
          <div class="split-sub"><span>${fmtMoney0(r.amount)}</span>
            <span class="${off ? "split-off" : ""}">${off ? `<span aria-hidden="true">${diff > 0 ? "&#9650;" : "&#9660;"} </span>` : ""}${h(note)}</span></div>
        </li>`;
      })
      .join("")}
  </ul>
  <p class="legend-inline small muted"><span class="swatch" style="background:var(--series-1)"></span> actual
    <span class="tick-key" aria-hidden="true"></span> target</p>`;
}

// ---------------------------------------------------------------------------
// Monthly trend: spent (columns) vs budget (ticks), one y-axis
// ---------------------------------------------------------------------------
function niceMax(v) {
  if (v <= 0) return 1000;
  const p = Math.pow(10, Math.floor(Math.log10(v)));
  for (const m of [1, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10]) if (m * p >= v) return m * p;
  return 10 * p;
}
const kfmt = (v) => (v >= 1000 ? `$${(v / 1000).toFixed(v % 1000 ? 1 : 0)}k` : `$${Math.round(v)}`);

export function trendHtml(history, selected, status) {
  if (!hasHistory(history)) return null;
  const months = history.months.map((m) => {
    if (status && m.month === status.month) return { month: m.month, spent: num(status.totals?.spent), budget: num(status.totals?.budget) };
    return { month: m.month, spent: num(m.totals?.spent), budget: num(m.totals?.budget) };
  });
  const W = 340;
  const H = 190;
  const L = 40;
  const Rr = 6;
  const T = 18;
  const B = 24;
  const pw = W - L - Rr;
  const ph = H - T - B;
  const max = niceMax(Math.max(...months.map((m) => Math.max(m.spent, m.budget))) * 1.05);
  const y = (v) => T + ph - (v / max) * ph;
  const band = pw / months.length;
  const bw = Math.max(6, Math.min(22, band * 0.62));
  const grid = [0, max / 2, max]
    .map((g) => `<line x1="${L}" x2="${W - Rr}" y1="${y(g)}" y2="${y(g)}" class="${g === 0 ? "axis" : "grid"}"/>
      <text x="${L - 6}" y="${y(g) + 4}" text-anchor="end" class="tick">${kfmt(g)}</text>`)
    .join("");
  const bars = months
    .map((m, i) => {
      const cx = L + band * i + band / 2;
      const sel = selected === YTD || m.month === selected;
      const top = y(m.spent);
      const hgt = Math.max(0, T + ph - top);
      const r = Math.min(4, bw / 2, hgt);
      const over = m.budget > 0 && m.spent > m.budget;
      const x0 = cx - bw / 2;
      // rounded top corners only, anchored to the baseline
      const path = hgt > 0
        ? `M${x0},${T + ph} V${top + r} Q${x0},${top} ${x0 + r},${top} H${x0 + bw - r} Q${x0 + bw},${top} ${x0 + bw},${top + r} V${T + ph} Z`
        : "";
      const tip = `${fmtMonth(m.month)}: spent ${fmtMoney0(m.spent)} of ${fmtMoney0(m.budget)} budget${over ? " (over)" : ""}`;
      return `<g class="tbar${sel ? " sel" : ""}"><title>${h(tip)}</title>
        <rect x="${cx - band / 2}" y="${T}" width="${band}" height="${ph}" fill="transparent"/>
        ${path ? `<path d="${path}" class="col"/>` : ""}
        ${m.budget > 0 ? `<line x1="${cx - band * 0.42}" x2="${cx + band * 0.42}" y1="${y(m.budget)}" y2="${y(m.budget)}" class="btick"/>` : ""}
        <text x="${cx}" y="${H - 8}" text-anchor="middle" class="tick${sel && selected !== YTD ? " tick-sel" : ""}">${monthShort(m.month).slice(0, selected === YTD || months.length > 9 ? 1 : 3)}</text>
        ${sel && selected !== YTD ? `<text x="${cx}" y="${Math.max(11, Math.min(top, m.budget > 0 ? y(m.budget) : top) - 6)}" text-anchor="middle" class="val">${kfmt(m.spent)}</text>` : ""}
      </g>`;
    })
    .join("");
  const overN = months.filter((m) => m.budget > 0 && m.spent > m.budget).length;
  const aria = `Monthly spending vs budget, ${months.length} months. ${overN} month${overN === 1 ? "" : "s"} over budget. Table below.`;
  return `<svg class="trend" viewBox="0 0 ${W} ${H}" role="img" aria-label="${h(aria)}">${grid}${bars}</svg>
  <p class="legend-inline small muted"><span class="swatch" style="background:var(--series-1)"></span> spent
    <span class="tick-key" aria-hidden="true"></span> budget${selected !== YTD ? " · selected month highlighted" : ""}</p>
  <details class="small table-fold"><summary>Show as table</summary>
    <table class="mini-table"><thead><tr><th>Month</th><th class="num">Spent</th><th class="num">Budget</th><th class="num">Diff</th></tr></thead>
    <tbody>${months
      .slice()
      .reverse()
      .map((m) => `<tr${m.month === selected ? ' class="sel"' : ""}><td>${h(monthShort(m.month))}</td><td class="num">${fmtMoney0(m.spent)}</td>
        <td class="num">${fmtMoney0(m.budget)}</td><td class="num${m.spent > m.budget ? " neg" : ""}">${m.spent > m.budget ? "+" : "−"}${fmtMoney0(Math.abs(m.spent - m.budget))}</td></tr>`)
      .join("")}</tbody></table></details>`;
}

// ---------------------------------------------------------------------------
// Year-end projection
// ---------------------------------------------------------------------------
export function projectionsHtml(history) {
  const list = (history?.projections || [])
    .filter((p) => num(p.annual_budget) > 0 && num(p.projected) >= 0.9 * num(p.annual_budget))
    .sort((a, b) => num(b.projected) / num(b.annual_budget) - num(a.projected) / num(a.annual_budget))
    .slice(0, 8);
  if (!Array.isArray(history?.projections)) return null;
  if (!list.length) return `<p class="small muted">No categories are on track to go over their annual budget.</p>`;
  return `<p class="small muted">Categories projected to go over, or within 10% of, their annual budget.</p>
  <ul class="proj-list">${list
    .map((p) => {
      const ytd = num(p.ytd);
      const proj = Math.max(num(p.projected), ytd);
      const bud = num(p.annual_budget);
      const scale = Math.max(proj, bud) * 1.04;
      const over = proj > bud;
      const diff = proj - bud;
      const status = over ? "Over" : "Near";
      const label = `${p.name}: ${fmtMoney0(ytd)} so far, projected ${fmtMoney0(proj)} of ${fmtMoney0(bud)} budget (${over ? "+" : "−"}${fmtMoney0(Math.abs(diff))})`;
      return `<li class="proj-row">
        <div class="split-top"><span class="split-name">${h(p.name)}
          <span class="badge ${over ? "badge-over" : "badge-near"}"><span aria-hidden="true">${over ? "&#9650;" : "&#9679;"}</span> ${status}</span></span>
          <span class="split-pct">${fmtMoney0(proj)}</span></div>
        <div class="proj-track ${over ? "is-over" : "is-near"}" role="img" aria-label="${h(label)}">
          <span class="proj-proj" style="width:${(proj / scale) * 100}%"></span>
          <span class="proj-ytd" style="width:${(ytd / scale) * 100}%"></span>
          <span class="split-target" style="left:${(bud / scale) * 100}%"></span>
        </div>
        <div class="split-sub"><span>${fmtMoney0(ytd)} so far${p.pattern ? ` · ${h(p.pattern)}` : ""}</span>
          <span>budget ${fmtMoney0(bud)} (${over ? "+" : "−"}${fmtMoney0(Math.abs(diff))})</span></div>
      </li>`;
    })
    .join("")}</ul>
  <p class="legend-inline small muted"><span class="swatch swatch-solid"></span> so far
    <span class="swatch swatch-soft"></span> projected <span class="tick-key" aria-hidden="true"></span> budget</p>`;
}

// ---------------------------------------------------------------------------
// Subscriptions / small charges
// ---------------------------------------------------------------------------
export function subsHtml(history) {
  const subs = history?.subscriptions || [];
  const total = subs.reduce((s, x) => s + num(x.monthly_amount), 0);
  return {
    summary: subs.length ? `${subs.length} · ${fmtMoney(total)}/mo · ${fmtMoney0(total * 12)}/yr` : "none found",
    list: subs
      .slice()
      .sort((a, b) => num(b.monthly_amount) - num(a.monthly_amount))
      .map((s) => `<li class="tx"><div class="tx-main"><div class="tx-desc">${h(s.merchant)}</div>
        <div class="tx-meta">${h(s.category || "")}${s.months_seen ? ` · seen ${h(s.months_seen)} months` : ""}</div></div>
        <span class="amt">${fmtMoney(s.monthly_amount)}<span class="muted small">/mo</span></span></li>`)
      .join("") || `<li class="muted small">No recurring charges detected.</li>`,
  };
}

export function smallHtml(history) {
  const list = history?.small_charges || [];
  const total = list.reduce((s, x) => s + num(x.annualized), 0);
  return {
    summary: list.length ? `${list.length} · ~${fmtMoney0(total)}/yr pace` : "none found",
    list: list
      .slice()
      .sort((a, b) => num(b.annualized) - num(a.annualized))
      .map((s) => `<li class="tx"><div class="tx-main"><div class="tx-desc">${h(s.merchant)}</div>
        <div class="tx-meta">${h(s.category || "")} · ${h(s.visits)} visits · ${fmtMoney0(s.total)} so far</div></div>
        <span class="amt">${fmtMoney0(s.annualized)}<span class="muted small">/yr</span></span></li>`)
      .join("") || `<li class="muted small">Nothing notable.</li>`,
  };
}

// ---------------------------------------------------------------------------
// Transactions
// ---------------------------------------------------------------------------
export function txRowHtml(t) {
  return `<li class="tx">
    <div class="tx-main"><div class="tx-desc">${h(t.description)}</div>
    <div class="tx-meta">${h(fmtDate(t.date))} · ${h(t.category || "Uncategorized")}${t.source === "phone" ? " · phone" : ""}${
      t.matched === true
        ? `<span class="matched-tag" title="A phone entry matched to this statement transaction"><span aria-hidden="true">&#10003;</span> matched<span class="sr-only"> to a phone entry</span></span>`
        : ""
    }</div></div>
    <span class="amt${num(t.amount) > 0 ? " in" : ""}">${fmtSigned(t.amount)}</span></li>`;
}

export function filterTxs(txs, { category = "", query = "" } = {}) {
  const q = query.trim().toUpperCase();
  return txs.filter(
    (t) =>
      (!category || t.category === category) &&
      (!q || String(t.description).toUpperCase().includes(q) || String(t.memo || "").toUpperCase().includes(q) ||
        String(t.category || "").toUpperCase().includes(q) || num(t.amount).toFixed(2).includes(q.replace(/[$,]/g, "")))
  );
}
