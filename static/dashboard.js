/* DocHub dashboard — Power BI-style, single window, cross-filtering.
   Every mark is clickable: clicking filters all other visuals (click again to clear),
   and the Details table lists the documents behind the current selection.
   Loaded before app.js; uses its helpers ($, esc, I, getJSON, …) at call time. */
"use strict";

const SEQ = ["#cce3fd", "#b6d5f8", "#9dc8f7", "#84b9f3", "#6aabf1", "#519ced", "#338ced", "#257de0", "#2370cd", "#1b64be", "#1757ac", "#0f4a96", "#0e3d7e"];
const D = { data: null, filters: {}, resize: null };
const DIMS = { model: "Model", milestone: "Milestone", variant: "Variant", type: "Document type", status: "Sign-off status" };
const DAY = 86400000;

// ---------------------------------------------------------------- data helpers
const statusOf = (name) => D.data.statuses.find((s) => s.name === name) || { name, color: "#c2c2c2", signedOff: false, order: 999 };
const signedOff = (d) => statusOf(d.status).signedOff;
const labelOf = (dim, key) => {
  if (dim === "model") return D.data.docs.find((d) => d.model === key)?.modelLabel ?? key;
  if (dim === "milestone") return D.data.docs.find((d) => d.milestone === key)?.milestoneLabel ?? key;
  if (dim === "variant") return D.data.docs.find((d) => d.variant === key)?.variantLabel ?? key;
  return key;
};
function filtered(ignore = []) {
  const f = D.filters;
  return D.data.docs.filter((d) => Object.entries(f).every(([k, v]) => v == null || ignore.includes(k) || d[k] === v));
}
function setFilter(patch) {
  // clicking the active selection again clears it (toggle)
  const same = Object.entries(patch).every(([k, v]) => D.filters[k] === v);
  for (const [k, v] of Object.entries(patch)) D.filters[k] = same ? null : v;
  paintDashboard();
}
const statuses = () => D.data.statuses.slice().sort((a, b) => a.order - b.order);
const pct = (a, b) => (b ? Math.round((a / b) * 100) : 0);
const fmt = (n) => n.toLocaleString();
function seqColor(p) { // p in 0..1 → sequential blue step
  return SEQ[Math.min(SEQ.length - 1, Math.round(p * (SEQ.length - 1)))];
}
const inkOn = (hex) => {
  const h = hex.replace("#", "");
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16) / 255).map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  return 0.2126 * r + 0.7152 * g + 0.0722 * b > 0.35 ? "#0b0b0b" : "#ffffff";
};
const tip = (html) => `data-tip="${esc(html)}"`;

// status of a document at time t (from its status-change history)
function statusAt(doc, t, byPath) {
  const ev = byPath[doc.path];
  if (!ev || !ev.length) return doc.status;
  let s = ev[0].from || D.data.statuses[0]?.name;
  for (const e of ev) { if (Date.parse(e.time) <= t) s = e.to; else break; }
  return s;
}

// ---------------------------------------------------------------- page
async function renderDashboard() {
  const main = $("#main");
  if (!D.data) main.innerHTML = `<div class="loading"><div class="spinner"></div>Building dashboard…</div>`;
  try {
    D.data = await getJSON("/api/analytics");
  } catch (err) {
    main.innerHTML = `<div class="page"><div class="empty-state"><div class="big">${I.alert}</div><h3>Could not load the dashboard</h3><p>${esc(err.message)}</p></div></div>`;
    return;
  }
  main.innerHTML = `<div class="dash" id="dash">
    <div class="dash-head">
      <div class="dash-title"><h1>${esc(D.data.title)}</h1><span>${esc(D.data.organisation || "")}${D.data.organisation ? " · " : ""}${D.data.mode === "register"
        ? `Source: ${esc(D.data.source.split(/[\\/]/).pop())} · saved ${D.data.sourceModified ? fullTime(D.data.sourceModified) : "—"}`
        : `Updated ${new Date(D.data.now).toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" })}`}</span></div>
      <div class="slicers" id="slicers"></div>
      <button class="btn sm ghost" id="dashRefresh" title="Reload the data">${I.restore}Refresh</button>
    </div>
    <div class="kpis6" id="kpis"></div>
    <section class="tile t-status"><header><h3>Sign-off status</h3><span class="sub" id="stSub"></span>${tableBtn()}</header><div class="body" id="vStatus"></div></section>
    <section class="tile t-mile"><header><h3>Progress by milestone</h3><span class="sub">documents per stage</span>${tableBtn()}</header><div class="body" id="vMile"></div></section>
    <section class="tile t-heat"><header><h3>Signed off · model × milestone</h3><span class="sub">% of documents</span>${tableBtn()}</header><div class="body" id="vHeat"></div></section>
    <section class="tile t-model"><header><h3>Documents by model</h3><span class="sub">by sign-off status</span>${tableBtn()}</header><div class="body" id="vModel"></div></section>
    <section class="tile t-trend"><header><h3 id="trendTitle">Signed off over time</h3><span class="sub" id="trendSub">last 12 weeks</span>${tableBtn()}</header><div class="body" id="vTrend"></div></section>
    <section class="tile t-detail"><header><h3>Details</h3><span class="sub" id="detSub"></span><button class="btn sm ghost" id="csvBtn" title="Download the listed documents as CSV">${I.download}CSV</button></header><div class="body scroll" id="vDetail"></div></section>
    <div class="viz-tip" id="vizTip" hidden></div>
  </div>
  ${D.data.sourceErrors?.length ? `<div class="banner warn dash-warn">${I.alert}<span>${D.data.sourceErrors.map(esc).join("<br>")}</span></div>` : ""}`;
  $("#dashRefresh").addEventListener("click", () => renderDashboard());
  $("#csvBtn").addEventListener("click", downloadCsv);
  $$(".tile .tbl-toggle").forEach((b) => b.addEventListener("click", () => {
    b.closest(".tile").classList.toggle("as-table");
    b.classList.toggle("on");
    paintDashboard();
  }));
  bindTooltip($("#dash"));
  if (D.resize) D.resize.disconnect();
  let t;
  D.resize = new ResizeObserver(() => { clearTimeout(t); t = setTimeout(paintDashboard, 80); });
  D.resize.observe($("#dash"));
  paintDashboard();
}
const tableBtn = () => `<button class="btn sm icon ghost tbl-toggle" title="Show as a table">${I.grid}</button>`;

function paintDashboard() {
  if (!D.data || !$("#dash")) return;
  paintSlicers();
  paintKpis();
  paintStatus();
  paintMilestones();
  paintHeatmap();
  paintModels();
  paintTrend();
  paintDetails();
}

// ---------------------------------------------------------------- slicers
function paintSlicers() {
  const docs = D.data.docs;
  const opts = {
    model: D.data.models.map((m) => [m.name, m.label]),
    milestone: D.data.milestones.map((m) => [m.name, m.label]),
    variant: [...new Map(filtered(["variant"]).filter((d) => d.variant).map((d) => [d.variant, d.variantLabel])).entries()]
      .sort((a, b) => a[1].localeCompare(b[1])),
    type: D.data.types.filter((t) => docs.some((d) => d.type === t)).map((t) => [t, t]),
    status: statuses().map((s) => [s.name, s.name]),
  };
  const active = Object.entries(D.filters).filter(([, v]) => v != null);
  $("#slicers").innerHTML = Object.keys(DIMS).map((k) => `<label class="slicer ${D.filters[k] != null ? "on" : ""}">
      <span>${DIMS[k]}</span>
      <select data-dim="${k}"><option value="">All</option>${opts[k].map(([v, l]) => `<option value="${esc(v)}" ${D.filters[k] === v ? "selected" : ""}>${esc(l)}</option>`).join("")}</select>
    </label>`).join("") + (active.length ? `<button class="btn sm ghost clear-all" id="clearAll">${I.x}Clear filters</button>` : "");
  $$("#slicers select").forEach((s) => s.addEventListener("change", () => { D.filters[s.dataset.dim] = s.value || null; paintDashboard(); }));
  $("#clearAll")?.addEventListener("click", () => { D.filters = {}; paintDashboard(); });
}

// ---------------------------------------------------------------- KPI tiles
function weekly(events, weeks, now) {
  const out = Array(weeks).fill(0);
  for (const e of events) {
    const age = Math.floor((now - Date.parse(e.time)) / (7 * DAY));
    if (age >= 0 && age < weeks) out[weeks - 1 - age]++;
  }
  return out;
}
function sparkline(values, w = 96, h = 26) {
  const max = Math.max(1, ...values);
  const step = w / (values.length - 1 || 1);
  const pts = values.map((v, i) => [i * step, h - 3 - (v / max) * (h - 6)]);
  const d = pts.map((p, i) => `${i ? "L" : "M"}${p[0].toFixed(1)},${p[1].toFixed(1)}`).join("");
  const last = pts[pts.length - 1];
  return `<svg class="spark" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><path d="${d}" fill="none" stroke="#c2c2c2" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>
    <circle cx="${last[0]}" cy="${last[1]}" r="3.5" fill="#257de0" stroke="#fff" stroke-width="2"/></svg>`;
}
function paintKpis() {
  const docs = filtered();
  const so = docs.filter(signedOff).length;
  const sts = statuses();
  const tiles = [
    { k: "Documents", v: fmt(docs.length), sub: `${plural(new Set(docs.map((d) => d.model)).size, "model")} · ${plural(new Set(docs.map((d) => d.milestone)).size, "milestone")}`, hero: true },
    { k: "Signed off", v: `${pct(so, docs.length)}%`, sub: `${so} of ${docs.length} documents`, meter: pct(so, docs.length) },
    ...sts.slice(0, 4).map((s) => {
      const n = docs.filter((d) => d.status === s.name).length;
      return { k: s.name, v: fmt(n), sub: `${pct(n, docs.length)}% of documents${s.signedOff ? " · signed off" : ""}`, swatch: s.color, click: { status: s.name } };
    }),
  ];
  $("#kpis").innerHTML = tiles.map((t, i) => `<button class="kpi-tile ${t.click || t.go ? "clickable" : ""} ${t.click && D.filters.status === t.click.status ? "sel" : ""}" data-i="${i}">
      <span class="k">${t.swatch ? `<i style="background:${t.swatch}"></i>` : ""}${esc(t.k)}</span>
      <span class="v ${t.hero ? "big" : ""}">${t.v}</span>
      ${t.meter != null ? `<span class="meter"><b style="width:${t.meter}%"></b></span>` : ""}
      ${t.spark ? sparkline(t.spark) : ""}
      <span class="s">${esc(t.sub)}</span></button>`).join("");
  $$("#kpis .kpi-tile").forEach((el) => el.addEventListener("click", () => {
    const t = tiles[+el.dataset.i];
    if (t.click) setFilter(t.click);
    else if (t.go) location.hash = t.go;
  }));
}

// ---------------------------------------------------------------- visuals
function box(id) {
  const el = $(id);
  const cs = getComputedStyle(el);
  const w = el.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight);   // content box
  const h = el.clientHeight - parseFloat(cs.paddingTop) - parseFloat(cs.paddingBottom);
  return { el, w: Math.max(120, Math.floor(w)), h: Math.max(120, Math.floor(h)), table: el.closest(".tile").classList.contains("as-table") };
}
function htmlTable(head, rows) {
  return `<table class="viz-table"><thead><tr>${head.map((h) => `<th>${esc(h)}</th>`).join("")}</tr></thead><tbody>${rows.map((r) => `<tr>${r.map((c, i) => `<td class="${i ? "num" : ""}">${esc(c)}</td>`).join("")}</tr>`).join("")}</tbody></table>`;
}
function bindClicks(el) {
  el.querySelectorAll("[data-f]").forEach((m) => m.addEventListener("click", (e) => {
    e.stopPropagation();
    setFilter(JSON.parse(m.dataset.f));
  }));
}
const fAttr = (obj) => `data-f='${esc(JSON.stringify(obj))}'`;
const dimmed = (k, v) => D.filters[k] != null && D.filters[k] !== v;

// 1 · Sign-off status: tall segmented bar + legend rows
function paintStatus() {
  const { el, w, table } = box("#vStatus");
  const docs = filtered(["status"]);
  const sts = statuses();
  const counts = sts.map((s) => docs.filter((d) => d.status === s.name).length);
  const total = docs.length;
  $("#stSub").textContent = `${fmt(total)} documents`;
  if (table) { el.innerHTML = htmlTable(["Status", "Documents", "Share"], sts.map((s, i) => [s.name, counts[i], `${pct(counts[i], total)}%`])); return; }
  let x = 0;
  const gap = 2, inner = w - gap * Math.max(0, counts.filter(Boolean).length - 1);
  const segs = sts.map((s, i) => {
    if (!counts[i]) return "";
    const sw = (counts[i] / total) * inner;
    const label = `${pct(counts[i], total)}%`;
    const fits = sw > label.length * 7.5 + 14;
    const seg = `<g class="mark ${dimmed("status", s.name) ? "dim" : ""}" ${fAttr({ status: s.name })} ${tip(`<b>${s.name}</b><br>${counts[i]} documents · ${label}`)}>
      <rect x="${x}" y="0" width="${Math.max(sw, 1)}" height="28" rx="4" fill="${s.color}"/>
      ${fits ? `<text x="${x + 8}" y="18.5" class="in" fill="${inkOn(s.color)}">${label}</text>` : ""}</g>`;
    x += sw + gap;
    return seg;
  }).join("");
  el.innerHTML = `<svg width="${w}" height="30" class="segbar" role="img" aria-label="Sign-off status">${total ? segs : `<rect width="${w}" height="28" rx="4" fill="#efefef"/>`}</svg>
    <div class="legend-rows">${sts.map((s, i) => `<button class="lrow ${D.filters.status === s.name ? "sel" : ""} ${dimmed("status", s.name) ? "dim" : ""}" ${fAttr({ status: s.name })}>
      <i style="background:${s.color}"></i><span class="n">${esc(s.name)}${s.signedOff ? ` <em title="Counts as signed off">✓</em>` : ""}</span>
      <span class="c">${counts[i]}</span><span class="p">${pct(counts[i], total)}%</span></button>`).join("")}</div>`;
  bindClicks(el);
}

// 2 · Progress by milestone: stacked columns (signed-off stages at the base)
function paintMilestones() {
  const { el, w, h, table } = box("#vMile");
  const docs = filtered(["milestone", "status"]);
  const sts = statuses();
  const stackOrder = sts.slice().reverse();                       // most advanced at the baseline
  const ms = D.data.milestones.filter((m) => docs.some((d) => d.milestone === m.name));
  if (docs.some((d) => !d.milestone)) ms.push({ name: "", label: "(no milestone)" });
  const rows = ms.map((m) => {
    const md = docs.filter((d) => d.milestone === m.name);
    return { m, total: md.length, so: md.filter(signedOff).length, by: Object.fromEntries(sts.map((s) => [s.name, md.filter((d) => d.status === s.name).length])) };
  });
  if (table) {
    el.innerHTML = htmlTable(["Milestone", ...sts.map((s) => s.name), "Total", "Signed off"], rows.map((r) => [r.m.label, ...sts.map((s) => r.by[s.name]), r.total, `${pct(r.so, r.total)}%`]));
    return;
  }
  if (!rows.length) { el.innerHTML = `<div class="empty">No documents in this selection</div>`; return; }
  const pad = { l: 34, r: 8, t: 18, b: 46 };
  const ph = h - pad.t - pad.b, pw = w - pad.l - pad.r;
  const max = Math.max(1, ...rows.map((r) => r.total));
  const tickStep = niceStep(max, 4);
  const top = Math.ceil(max / tickStep) * tickStep;
  const band = pw / rows.length;
  const bw = Math.min(24, band * 0.5);
  const y = (v) => pad.t + ph - (v / top) * ph;
  let g = "";
  for (let v = 0; v <= top; v += tickStep) {
    g += `<line x1="${pad.l}" x2="${w - pad.r}" y1="${y(v)}" y2="${y(v)}" class="${v ? "grid" : "base"}"/><text x="${pad.l - 6}" y="${y(v) + 3.5}" class="tick" text-anchor="end">${v}</text>`;
  }
  const now = Date.parse(D.data.now);
  rows.forEach((r, i) => {
    const cx = pad.l + band * i + band / 2, x0 = cx - bw / 2;
    let acc = 0;
    const parts = stackOrder.filter((s) => r.by[s.name]);
    parts.forEach((s, j) => {
      const v = r.by[s.name];
      const y1 = y(acc + v), y0 = y(acc);
      const hgt = Math.max(1, y0 - y1 - (j < parts.length - 1 ? 2 : 0));
      const isTop = j === parts.length - 1;
      g += `<g class="mark ${dimmed("milestone", r.m.name) || dimmed("status", s.name) ? "dim" : ""}" ${fAttr({ milestone: r.m.name, status: s.name })}
          ${tip(`<b>${r.m.label}</b> · ${s.name}<br>${v} of ${r.total} documents`)}>
        ${isTop ? roundedTopRect(x0, y1, bw, hgt, 4, s.color) : `<rect x="${x0}" y="${y1}" width="${bw}" height="${hgt}" fill="${s.color}"/>`}
        <rect x="${x0 - 8}" y="${y1}" width="${bw + 16}" height="${hgt + 2}" fill="transparent"/></g>`;
      acc += v;
    });
    g += `<text x="${cx}" y="${y(r.total) - 6}" class="cap" text-anchor="middle">${r.total}</text>`;
    const due = r.m.target ? Date.parse(r.m.target) : null;
    const late = due && due < now && r.so < r.total;
    g += `<g class="axis-label ${D.filters.milestone === r.m.name ? "sel" : ""}" ${fAttr({ milestone: r.m.name })} ${tip(`<b>${r.m.label}</b><br>${r.so} of ${r.total} signed off (${pct(r.so, r.total)}%)${due ? `<br>Target ${new Date(due).toLocaleDateString(undefined, { day: "numeric", month: "short", year: "numeric" })}${late ? " — overdue" : ""}` : ""}`)}>
      <text x="${cx}" y="${h - pad.b + 16}" text-anchor="middle" class="xl">${esc(clip(r.m.label, band / 6.4))}</text>
      <text x="${cx}" y="${h - pad.b + 31}" text-anchor="middle" class="xs">${pct(r.so, r.total)}% signed off${late ? " · ⚠ overdue" : due ? ` · due ${new Date(due).toLocaleDateString(undefined, { day: "numeric", month: "short" })}` : ""}</text>
      <rect x="${cx - band / 2}" y="${h - pad.b + 2}" width="${band}" height="36" fill="transparent"/></g>`;
  });
  el.innerHTML = `<svg width="${w}" height="${h}" role="img" aria-label="Progress by milestone">${g}</svg>`;
  bindClicks(el);
}

// 3 · Heatmap: % signed off per model × milestone
function paintHeatmap() {
  const { el, w, h, table } = box("#vHeat");
  const docs = filtered(["model", "milestone"]);
  const models = D.data.models.filter((m) => docs.some((d) => d.model === m.name));
  const ms = D.data.milestones.filter((m) => docs.some((d) => d.milestone === m.name));
  const cell = (m, s) => { const c = docs.filter((d) => d.model === m.name && d.milestone === s.name); return { n: c.length, so: c.filter(signedOff).length }; };
  if (table) {
    el.innerHTML = htmlTable(["Model", ...ms.map((s) => s.label)], models.map((m) => [m.label, ...ms.map((s) => { const c = cell(m, s); return c.n ? `${pct(c.so, c.n)}% (${c.so}/${c.n})` : "—"; })]));
    return;
  }
  if (!models.length || !ms.length) { el.innerHTML = `<div class="empty">No documents in this selection</div>`; return; }
  const pad = { l: Math.min(120, 12 + Math.max(...models.map((m) => m.label.length)) * 6.6), t: 34, r: 4, b: 26 };
  const cw = (w - pad.l - pad.r) / ms.length, chh = Math.min(46, (h - pad.t - pad.b) / models.length);
  let g = ms.map((s, j) => `<g class="axis-label ${D.filters.milestone === s.name ? "sel" : ""}" ${fAttr({ milestone: s.name })}><text x="${pad.l + cw * j + cw / 2}" y="${pad.t - 10}" text-anchor="middle" class="xl">${esc(clip(s.label, cw / 6.4))}</text></g>`).join("");
  models.forEach((m, i) => {
    const yy = pad.t + chh * i;
    g += `<g class="axis-label ${D.filters.model === m.name ? "sel" : ""}" ${fAttr({ model: m.name })}><text x="${pad.l - 8}" y="${yy + chh / 2 + 4}" text-anchor="end" class="xl">${esc(m.label)}</text></g>`;
    ms.forEach((s, j) => {
      const c = cell(m, s), x = pad.l + cw * j;
      if (!c.n) { g += `<rect x="${x + 1}" y="${yy + 1}" width="${cw - 2}" height="${chh - 2}" rx="4" fill="#f5f5f5"/><text x="${x + cw / 2}" y="${yy + chh / 2 + 4}" text-anchor="middle" class="xs">—</text>`; return; }
      const p = c.so / c.n, fill = seqColor(p);
      const sel = D.filters.model === m.name && D.filters.milestone === s.name;
      const dim = (D.filters.model && D.filters.model !== m.name) || (D.filters.milestone && D.filters.milestone !== s.name);
      g += `<g class="mark ${dim ? "dim" : ""} ${sel ? "sel" : ""}" ${fAttr({ model: m.name, milestone: s.name })} ${tip(`<b>${m.label} · ${s.label}</b><br>${c.so} of ${c.n} signed off (${pct(c.so, c.n)}%)`)}>
        <rect x="${x + 1}" y="${yy + 1}" width="${cw - 2}" height="${chh - 2}" rx="4" fill="${fill}"/>
        <text x="${x + cw / 2}" y="${yy + chh / 2 + 4}" text-anchor="middle" class="in" fill="${inkOn(fill)}">${pct(c.so, c.n)}%</text></g>`;
    });
  });
  // scale legend
  const ly = Math.min(h - 12, pad.t + chh * models.length + 16), lw = Math.min(160, w - pad.l - 60);
  g += SEQ.map((c, i) => `<rect x="${pad.l + (lw / SEQ.length) * i}" y="${ly - 6}" width="${lw / SEQ.length + 0.5}" height="6" fill="${c}"/>`).join("") +
    `<text x="${pad.l - 6}" y="${ly}" text-anchor="end" class="xs">0%</text><text x="${pad.l + lw + 6}" y="${ly}" class="xs">100% signed off</text>`;
  el.innerHTML = `<svg width="${w}" height="${h}" role="img" aria-label="Signed off by model and milestone">${g}</svg>`;
  bindClicks(el);
}

// 4 · Documents by model: stacked horizontal bars
function paintModels() {
  const { el, w, h, table } = box("#vModel");
  const docs = filtered(["model", "status"]);
  const sts = statuses().slice().reverse();
  const models = D.data.models.map((m) => ({ m, list: docs.filter((d) => d.model === m.name) })).filter((r) => r.list.length);
  if (table) {
    el.innerHTML = htmlTable(["Model", ...statuses().map((s) => s.name), "Total"], models.map((r) => [r.m.label, ...statuses().map((s) => r.list.filter((d) => d.status === s.name).length), r.list.length]));
    return;
  }
  if (!models.length) { el.innerHTML = `<div class="empty">No documents in this selection</div>`; return; }
  const pad = { l: Math.min(110, 12 + Math.max(...models.map((r) => r.m.label.length)) * 6.6), r: 34, t: 6, b: 6 };
  const band = Math.min(44, (h - pad.t - pad.b) / models.length), bh = Math.min(20, band * 0.55);
  const max = Math.max(...models.map((r) => r.list.length));
  const sx = (v) => (v / max) * (w - pad.l - pad.r);
  let g = "";
  models.forEach((r, i) => {
    const cy = pad.t + band * i + band / 2, y0 = cy - bh / 2;
    let x = pad.l;
    const parts = sts.filter((s) => r.list.some((d) => d.status === s.name));
    parts.forEach((s, j) => {
      const v = r.list.filter((d) => d.status === s.name).length;
      const wd = Math.max(1, sx(v) - (j < parts.length - 1 ? 2 : 0));
      const last = j === parts.length - 1;
      g += `<g class="mark ${dimmed("model", r.m.name) || dimmed("status", s.name) ? "dim" : ""}" ${fAttr({ model: r.m.name, status: s.name })} ${tip(`<b>${r.m.label}</b> · ${s.name}<br>${v} of ${r.list.length} documents`)}>
        ${last ? roundedRightRect(x, y0, wd, bh, 4, s.color) : `<rect x="${x}" y="${y0}" width="${wd}" height="${bh}" fill="${s.color}"/>`}
        <rect x="${x}" y="${cy - band / 2}" width="${wd + 2}" height="${band}" fill="transparent"/></g>`;
      x += sx(v);
    });
    g += `<text x="${x + 6}" y="${cy + 4}" class="cap">${r.list.length}</text>`;
    g += `<g class="axis-label ${D.filters.model === r.m.name ? "sel" : ""}" ${fAttr({ model: r.m.name })}><text x="${pad.l - 8}" y="${cy + 4}" text-anchor="end" class="xl">${esc(r.m.label)}</text></g>`;
  });
  g += `<line x1="${pad.l}" x2="${pad.l}" y1="${pad.t}" y2="${pad.t + band * models.length}" class="base"/>`;
  el.innerHTML = `<svg width="${w}" height="${h}" role="img" aria-label="Documents by model">${g}</svg>`;
  bindClicks(el);
}

// 5 · Signed off over time: cumulative line with area wash + crosshair
function paintTrend() {
  if (D.data.mode === "register") { paintOwners(); return; }
  const { el, w, h, table } = box("#vTrend");
  const docs = filtered();
  const now = Date.parse(D.data.now);
  const byPath = {};
  for (const e of D.data.statusEvents) (byPath[e.path] = byPath[e.path] || []).push(e);
  const pts = [];
  for (let k = 12; k >= 0; k--) {
    const t = now - k * 7 * DAY;
    pts.push({ t, v: docs.filter((d) => statusOf(statusAt(d, t, byPath)).signedOff).length });
  }
  const dateLbl = (t) => new Date(t).toLocaleDateString(undefined, { day: "numeric", month: "short" });
  if (table) { el.innerHTML = htmlTable(["Week ending", "Signed off", "Of"], pts.map((p) => [dateLbl(p.t), p.v, docs.length])); return; }
  const pad = { l: 30, r: 44, t: 14, b: 24 };
  const top = Math.max(4, Math.ceil(docs.length / niceStep(docs.length, 4)) * niceStep(docs.length, 4));
  const step = niceStep(top, 4);
  const x = (i) => pad.l + (i / (pts.length - 1)) * (w - pad.l - pad.r);
  const y = (v) => pad.t + (h - pad.t - pad.b) * (1 - v / top);
  let g = "";
  for (let v = 0; v <= top; v += step) g += `<line x1="${pad.l}" x2="${w - pad.r}" y1="${y(v)}" y2="${y(v)}" class="${v ? "grid" : "base"}"/><text x="${pad.l - 6}" y="${y(v) + 3.5}" text-anchor="end" class="tick">${v}</text>`;
  // total documents reference line
  g += `<line x1="${pad.l}" x2="${w - pad.r}" y1="${y(docs.length)}" y2="${y(docs.length)}" class="ref"/><text x="${w - pad.r + 4}" y="${y(docs.length) + 3.5}" class="xs">All ${docs.length}</text>`;
  const line = pts.map((p, i) => `${i ? "L" : "M"}${x(i).toFixed(1)},${y(p.v).toFixed(1)}`).join("");
  g += `<path d="${line}L${x(pts.length - 1)},${y(0)}L${x(0)},${y(0)}Z" fill="#257de0" opacity=".1"/>`;
  g += `<path d="${line}" fill="none" stroke="#257de0" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>`;
  [0, 4, 8, 12].forEach((i) => { g += `<text x="${x(i)}" y="${h - 6}" text-anchor="middle" class="tick">${i === 12 ? "Now" : dateLbl(pts[i].t)}</text>`; });
  const last = pts[pts.length - 1];
  g += `<circle cx="${x(pts.length - 1)}" cy="${y(last.v)}" r="4.5" fill="#257de0" stroke="#fff" stroke-width="2"/>
    <text x="${x(pts.length - 1) + 8}" y="${y(last.v) - 8}" class="cap">${last.v}</text>`;
  g += `<line class="xhair" x1="0" x2="0" y1="${pad.t}" y2="${y(0)}" visibility="hidden"/><circle class="xdot" r="4.5" fill="#257de0" stroke="#fff" stroke-width="2" visibility="hidden"/>`;
  g += `<rect class="hit" x="${pad.l}" y="${pad.t}" width="${w - pad.l - pad.r}" height="${y(0) - pad.t}" fill="transparent"/>`;
  el.innerHTML = `<svg width="${w}" height="${h}" role="img" aria-label="Signed off over time">${g}</svg>`;
  const svg = el.querySelector("svg"), hit = svg.querySelector(".hit"), xh = svg.querySelector(".xhair"), xd = svg.querySelector(".xdot");
  const tipEl = $("#vizTip");
  hit.addEventListener("mousemove", (e) => {
    const r = svg.getBoundingClientRect();
    const i = Math.max(0, Math.min(pts.length - 1, Math.round(((e.clientX - r.left - pad.l) / (w - pad.l - pad.r)) * (pts.length - 1))));
    xh.setAttribute("x1", x(i)); xh.setAttribute("x2", x(i)); xh.setAttribute("visibility", "visible");
    xd.setAttribute("cx", x(i)); xd.setAttribute("cy", y(pts[i].v)); xd.setAttribute("visibility", "visible");
    showTip(`<b>${i === 12 ? "Now" : "Week ending " + dateLbl(pts[i].t)}</b><br>${pts[i].v} of ${docs.length} signed off (${pct(pts[i].v, docs.length)}%)`, e);
  });
  hit.addEventListener("mouseleave", () => { xh.setAttribute("visibility", "hidden"); xd.setAttribute("visibility", "hidden"); tipEl.hidden = true; });
}

// 5b · Documents by owner (register mode): stacked horizontal bars, busiest owner first
function paintOwners() {
  $("#trendTitle").textContent = "Documents by owner";
  $("#trendSub").textContent = "by sign-off status";
  const { el, w, h, table } = box("#vTrend");
  const docs = filtered(["owner", "status"]);
  const sts = statuses().slice().reverse();
  const owners = [...new Set(docs.map((d) => d.owner || "(no owner)"))]
    .map((o) => ({ o, list: docs.filter((d) => (d.owner || "(no owner)") === o) }))
    .sort((a, b) => b.list.length - a.list.length || a.o.localeCompare(b.o));
  if (table) {
    el.innerHTML = htmlTable(["Owner", ...statuses().map((s) => s.name), "Total"], owners.map((r) => [r.o, ...statuses().map((s) => r.list.filter((d) => d.status === s.name).length), r.list.length]));
    return;
  }
  if (!owners.length) { el.innerHTML = `<div class="empty">No documents in this selection</div>`; return; }
  const shown = owners.slice(0, Math.max(1, Math.floor(h / 30)));
  const pad = { l: Math.min(150, 12 + Math.max(...shown.map((r) => r.o.length)) * 6.6), r: 34, t: 6, b: 6 };
  const band = Math.min(40, (h - pad.t - pad.b) / shown.length), bh = Math.min(20, band * 0.55);
  const max = Math.max(...shown.map((r) => r.list.length));
  const sx = (v) => (v / max) * (w - pad.l - pad.r);
  let g = "";
  shown.forEach((r, i) => {
    const key = r.o === "(no owner)" ? "" : r.o;
    const cy = pad.t + band * i + band / 2, y0 = cy - bh / 2;
    let x = pad.l;
    const parts = sts.filter((s) => r.list.some((d) => d.status === s.name));
    parts.forEach((s, j) => {
      const v = r.list.filter((d) => d.status === s.name).length;
      const wd = Math.max(1, sx(v) - (j < parts.length - 1 ? 2 : 0));
      g += `<g class="mark ${dimmed("owner", key) || dimmed("status", s.name) ? "dim" : ""}" ${fAttr({ owner: key, status: s.name })} ${tip(`<b>${esc(r.o)}</b> · ${s.name}<br>${v} of ${r.list.length} documents`)}>
        ${j === parts.length - 1 ? roundedRightRect(x, y0, wd, bh, 4, s.color) : `<rect x="${x}" y="${y0}" width="${wd}" height="${bh}" fill="${s.color}"/>`}
        <rect x="${x}" y="${cy - band / 2}" width="${wd + 2}" height="${band}" fill="transparent"/></g>`;
      x += sx(v);
    });
    g += `<text x="${x + 6}" y="${cy + 4}" class="cap">${r.list.length}</text>`;
    g += `<g class="axis-label ${D.filters.owner === key ? "sel" : ""}" ${fAttr({ owner: key })}><text x="${pad.l - 8}" y="${cy + 4}" text-anchor="end" class="xl">${esc(clip(r.o, (pad.l - 12) / 6.4))}</text></g>`;
  });
  g += `<line x1="${pad.l}" x2="${pad.l}" y1="${pad.t}" y2="${pad.t + band * shown.length}" class="base"/>`;
  el.innerHTML = `<svg width="${w}" height="${h}" role="img" aria-label="Documents by owner">${g}</svg>`;
  bindClicks(el);
}

// 6 · Details: the documents behind the current selection
function paintDetails() {
  const docs = filtered().slice().sort((a, b) => statusOf(a.status).order - statusOf(b.status).order || a.name.localeCompare(b.name));
  const active = Object.entries(D.filters).filter(([, v]) => v != null);
  $("#detSub").innerHTML = `${fmt(docs.length)} document${docs.length === 1 ? "" : "s"}${active.length ? " · " + active.map(([k, v]) => `<b>${esc(labelOf(k, v))}</b>`).join(" · ") : " · click any chart to drill in"}`;
  $("#vDetail").innerHTML = docs.length ? `<table class="det"><thead><tr><th>Document</th><th>Model</th><th>Milestone</th><th>Status</th><th>Owner</th></tr></thead><tbody>
    ${docs.map((d) => `<tr data-path="${esc(d.path)}" data-link="${esc(d.link || "")}" title="${d.path ? "Open " + esc(d.file) : "Open in OneDrive"} · ${esc(d.variantLabel)}">
      <td class="nm">${esc(d.name)}</td><td>${esc(d.modelLabel)}</td><td>${esc(d.milestoneLabel)}</td>
      <td><span class="pill ${statusClass(d.status)}">${esc(d.status)}</span></td>
      <td>${esc(d.owner || "—")}</td></tr>`).join("")}</tbody></table>` : `<div class="empty">No documents match the current filters</div>`;
  $$("#vDetail tr[data-path]").forEach((tr) => tr.addEventListener("click", () => openEntry({ path: tr.dataset.path, link: tr.dataset.link })));
}
function downloadCsv() {
  const docs = filtered();
  const q = (s) => `"${String(s ?? "").replace(/"/g, '""')}"`;
  const lines = [["Document", "Model", "Milestone", "Variant", "Type", "Status", "Owner", "Notes", "Link / path"].map(q).join(",")]
    .concat(docs.map((d) => [d.name, d.modelLabel, d.milestoneLabel, d.variantLabel, d.type, d.status, d.owner, d.notes, d.link || d.path].map(q).join(",")));
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob(["\ufeff" + lines.join("\r\n")], { type: "text/csv" }));
  a.download = "DocHub documents.csv";
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

// ---------------------------------------------------------------- svg helpers
function niceStep(max, ticks) {
  const raw = Math.max(1, max) / ticks;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const n = raw / mag;
  return Math.max(1, (n <= 1 ? 1 : n <= 2 ? 2 : n <= 5 ? 5 : 10) * mag);
}
function roundedTopRect(x, y, w, h, r, fill) {
  r = Math.min(r, w / 2, h);
  return `<path d="M${x},${y + h}V${y + r}Q${x},${y} ${x + r},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h}Z" fill="${fill}"/>`;
}
function roundedRightRect(x, y, w, h, r, fill) {
  r = Math.min(r, h / 2, w);
  return `<path d="M${x},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h - r}Q${x + w},${y + h} ${x + w - r},${y + h}H${x}Z" fill="${fill}"/>`;
}
const clip = (s, n) => (s.length > n ? s.slice(0, Math.max(3, Math.floor(n) - 1)) + "…" : s);

// ---------------------------------------------------------------- tooltip
function showTip(html, e) {
  const t = $("#vizTip");
  if (!t) return;
  t.innerHTML = html;
  t.hidden = false;
  const r = t.getBoundingClientRect();
  let x = e.clientX + 14, y = e.clientY + 14;
  if (x + r.width > innerWidth - 8) x = e.clientX - r.width - 14;
  if (y + r.height > innerHeight - 8) y = e.clientY - r.height - 14;
  t.style.left = x + "px";
  t.style.top = y + "px";
}
function bindTooltip(root) {
  root.addEventListener("mousemove", (e) => {
    const m = e.target.closest("[data-tip]");
    if (m) showTip(m.dataset.tip, e);
    else if (!e.target.closest(".hit")) $("#vizTip").hidden = true;
  });
  root.addEventListener("mouseleave", () => { $("#vizTip").hidden = true; });
}

// ================================================================ Activity tab
async function renderActivity() {
  const main = $("#main");
  main.innerHTML = `<div class="loading"><div class="spinner"></div>Loading activity…</div>`;
  const items = await getJSON("/api/activity?limit=300");
  const people = [...new Set(items.map((a) => a.user).filter(Boolean))].sort();
  main.innerHTML = `<div class="page"><div class="page-head"><div><h1>Activity</h1><p>Every save, restore, status change and upload — newest first.</p></div>
      <label class="slicer"><span>Person</span><select id="actWho"><option value="">Everyone</option>${people.map((p) => `<option>${esc(p)}</option>`).join("")}</select></label></div>
    <div class="card"><div class="card-body" id="actFeed"></div></div></div>`;
  const paint = () => {
    const who = $("#actWho").value;
    $("#actFeed").innerHTML = feed(items.filter((a) => !who || a.user === who).slice(0, 200));
  };
  $("#actWho").addEventListener("change", paint);
  paint();
}

// ================================================================ Settings tab
async function renderSettings() {
  const main = $("#main");
  main.innerHTML = `<div class="loading"><div class="spinner"></div>Loading settings…</div>`;
  const s = await getJSON("/api/settings");
  const unm = s.unmapped || {};
  const missing = ["models", "milestones", "variants"].flatMap((k) => (unm[k] || []).map((n) => [k, n]));
  const table = (head, rows) => rows.length ? `<table class="viz-table set"><thead><tr>${head.map((h) => `<th>${h}</th>`).join("")}</tr></thead><tbody>${rows.join("")}</tbody></table>` : `<p class="muted">Not set — folder names are used as they are.</p>`;
  main.innerHTML = `<div class="page settings-page">
    <div class="page-head"><div><h1>Settings</h1><p>Names, order, colours and the documents folder come from <b>DocHub Settings.xlsx</b>. Edit it in Excel, save, then refresh this page.</p></div>
      <div style="display:flex;gap:8px">${s.exists ? "" : `<button class="btn" id="setCreate">${I.plus}Create settings file</button>`}
      <button class="btn primary" id="setOpen">${I.file}Open in Excel</button></div></div>
    ${s.errors?.length ? `<div class="banner warn" style="border-radius:10px;margin-bottom:14px">${I.alert}<span>${s.errors.map(esc).join("<br>")}</span></div>` : ""}
    <div class="card set-card"><div class="card-body">
      <div class="kv"><span>Settings file</span><code>${esc(s.path)}</code><em>${s.exists ? `last saved ${esc(fullTime(s.loaded))}` : "not created yet — defaults in use"}</em></div>
      <div class="kv"><span>Data source</span><b>${s.mode === "register" ? `DocHub.xlsx register — ${s.register.count} documents` : "Excel files in the folders (no DocHub.xlsx found)"}</b><em>${s.mode === "register" ? `<code>${esc(s.register.path)}</code> · saved ${esc(fullTime(s.register.modified))}` : `put DocHub.xlsx at <code>${esc(s.register.path)}</code> or set “Register workbook” in the settings file`}</em></div>
      ${s.register?.errors?.length ? `<div class="banner warn" style="border-radius:10px;margin:6px 0">${I.alert}<span>${s.register.errors.map(esc).join("<br>")}</span></div>` : ""}
      <div class="kv"><span>Documents folder</span><code>${esc(s.documentsRoot)}</code><em>setting: “${esc(s.documentsFolder)}”</em></div>
      <div class="kv"><span>Dashboard title</span><b>${esc(s.title)}</b><em>${esc(s.organisation || "")}</em></div>
    </div></div>
    ${missing.length ? `<div class="banner warn" style="border-radius:10px;margin:14px 0">${I.alert}<span><b>${missing.length} folder name(s) are not in the settings file</b> and are shown as they are: ${missing.slice(0, 12).map(([k, n]) => `${esc(n)} <em>(${k.slice(0, -1)})</em>`).join(", ")}${missing.length > 12 ? " …" : ""}</span></div>` : ""}
    <div class="set-grid">
      <div class="card"><div class="card-head"><h3>Sign-off statuses</h3></div><div class="card-body">${table(["", "Status", "Signed off", "Description"], s.statuses.map((x) => `<tr><td><i class="sw" style="background:${esc(x.color)}"></i></td><td><b>${esc(x.name)}</b></td><td>${x.signedOff ? "Yes" : "—"}</td><td>${esc(x.description)}</td></tr>`))}</div></div>
      <div class="card"><div class="card-head"><h3>Milestones</h3></div><div class="card-body">${table(["Folder", "Shown as", "Target", "Show"], s.milestones.map((x) => `<tr><td><code>${esc(x.folder)}</code></td><td><b>${esc(x.label)}</b></td><td>${x.target ? esc(x.target) : "—"}</td><td>${x.show ? "Yes" : "No"}</td></tr>`))}</div></div>
      <div class="card"><div class="card-head"><h3>Models</h3></div><div class="card-body">${table(["Folder", "Shown as", "Show"], s.models.map((x) => `<tr><td><code>${esc(x.folder)}</code></td><td><b>${esc(x.label)}</b></td><td>${x.show ? "Yes" : "No"}</td></tr>`))}</div></div>
      <div class="card"><div class="card-head"><h3>Document types</h3></div><div class="card-body">${table(["Type", "File name contains"], s.types.map((x) => `<tr><td><b>${esc(x.name)}</b></td><td>${x.contains.map(esc).join("; ")}</td></tr>`))}</div></div>
      <div class="card wide"><div class="card-head"><h3>Variants</h3></div><div class="card-body">${table(["Folder", "Shown as", "Model", "Show"], s.variants.map((x) => `<tr><td><code>${esc(x.folder)}</code></td><td><b>${esc(x.label)}</b></td><td>${esc(x.model || "—")}</td><td>${x.show ? "Yes" : "No"}</td></tr>`))}</div></div>
    </div></div>`;
  $("#setOpen").addEventListener("click", async () => {
    try { await postJSON("/api/settings/open", {}); toast("Opening DocHub Settings.xlsx in Excel…"); }
    catch (e) { toast(e.message, "error"); }
  });
  $("#setCreate")?.addEventListener("click", async () => {
    try { await postJSON("/api/settings/create", {}); toast("Settings file created from your folders"); renderSettings(); }
    catch (e) { toast(e.message, "error"); }
  });
}
