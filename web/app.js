"use strict";

const TOKEN = document.querySelector('meta[name="api-token"]').content;
const state = {
  status: null, tab: "overview", filter: "all", search: "", command: "conviction",
  form: { only: "", limit: "", out: "", read_missing: false }, job: null, jobSince: 0, lastJobState: null,
  migration: null, migrationLoading: false,
  read: { fields: [], pages: [], out: "" }, lastPick: null, otherOpen: false,
  cards: { picked: [], out: "", lastPick: null, filter: "all" },
};

const STATE_LABEL = {
  done: "Done", review: "Done · needs review", error: "Error", in_progress: "Reading…",
  pending: "Not read yet", not_on_page: "Not on this half", no_image: "No image", missing: "Not read yet",
  skipped: "Skipped: not a card front",
};

// ---------- tiny DOM helper (all text goes through textContent) ----------
function h(tag, props, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (v === null || v === undefined || v === false) continue;
    if (k === "class") el.className = v;
    else if (k.startsWith("on")) el.addEventListener(k.slice(2), v);
    else if (k === "html") el.innerHTML = v; // only ever used with constant SVG markup below
    else el.setAttribute(k, v === true ? "" : v);
  }
  for (const kid of kids.flat()) {
    if (kid === null || kid === undefined || kid === false) continue;
    el.append(kid instanceof Node ? kid : document.createTextNode(String(kid)));
  }
  return el;
}
const icon = (paths) => h("span", { class: "flow-icon", html:
  `<svg viewBox="0 0 24 24" aria-hidden="true">${paths}</svg>` });
const ICONS = {
  scans: '<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 8h8M8 12h8M8 16h5"/>',
  read: '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/>',
  cache: '<ellipse cx="12" cy="5" rx="8" ry="3"/><path d="M4 5v6c0 1.7 3.6 3 8 3s8-1.3 8-3V5M4 11v6c0 1.7 3.6 3 8 3s8-1.3 8-3v-6"/>',
  out: '<path d="M4 4h10l6 6v10a0 0 0 0 1 0 0H4z"/><path d="M14 4v6h6M8 14h8M8 17h5"/>',
};

async function api(path, opts = {}) {
  const res = await fetch(path, {
    ...opts, headers: { "X-Token": TOKEN, "Content-Type": "application/json", ...(opts.headers || {}) },
  });
  let body = {};
  try { body = await res.json(); } catch (_) { /* empty */ }
  if (!res.ok && !(res.status === 409 && body.error === "needs_confirmation")) {
    throw new Error(body.error || `Request failed (${res.status})`);
  }
  return { status: res.status, body };
}

function toast(msg) {
  const t = document.getElementById("toast");
  t.textContent = msg;
  t.classList.add("show");
  clearTimeout(toast._t);
  toast._t = setTimeout(() => t.classList.remove("show"), 3200);
}

function confirmDialog(title, bodyNodes, okLabel = "Continue") {
  const modal = document.getElementById("modal");
  document.getElementById("modal-title").textContent = title;
  const body = document.getElementById("modal-body");
  body.replaceChildren(...bodyNodes);
  const ok = document.getElementById("modal-ok");
  ok.textContent = okLabel;
  const gate = body.querySelector("input[type=checkbox][data-required]");
  ok.disabled = !!gate;
  if (gate) gate.addEventListener("change", () => { ok.disabled = !gate.checked; });
  return new Promise((resolve) => {
    modal.addEventListener("close", () => resolve(modal.returnValue === "ok"), { once: true });
    modal.showModal();
  });
}

// ---------- data loading ----------
async function loadStatus() {
  try {
    const { body } = await api("/api/status");
    state.status = body;
    if (body.job && !state.job) { state.job = body.job; state.jobSince = 0; }
    render();
  } catch (e) {
    toast(e.message);
  }
}

async function pollJob() {
  if (!state.job) return;
  try {
    const { body } = await api(`/api/job?since=${state.jobSince}`);
    const job = body.job;
    if (!job) return;
    if (job.id !== state.job.id) { state.jobSince = 0; state.job = { ...job, lines: [] }; }
    state.job = { ...job, lines: (state.job.lines || []).concat(job.lines) };
    state.jobSince = job.total;
    renderPill();
    if (state.tab === "run" || state.tab === "cards") renderLog();
    if (state.lastJobState === "running" && job.state !== "running") {
      toast(`${job.title}: ${job.state}`);
      loadStatus();
    }
    state.lastJobState = job.state;
  } catch (e) { /* server may be restarting */ }
}

// ---------- render ----------
function render() {
  renderPill();
  const s = state.status;
  if (!s) return;
  renderOverview(s);
  renderPages(s);
  // Don't rebuild the Run tab while someone is typing in it.
  const run = document.getElementById("tab-run");
  if (!(run.contains(document.activeElement) && /^(INPUT|SELECT|TEXTAREA)$/.test(document.activeElement.tagName))) renderRun(s);
  const cardsTab = document.getElementById("tab-cards");
  if (!(cardsTab.contains(document.activeElement) && /^(INPUT|SELECT|TEXTAREA)$/.test(document.activeElement.tagName))) renderCards(s);
  renderMigrate(s);
}

function renderPill() {
  const pill = document.getElementById("job-pill");
  const job = state.job;
  const st = job ? job.state : "idle";
  pill.className = `pill pill-${st === "idle" ? "idle" : st}`;
  pill.textContent = !job ? "Idle" : st === "running" ? `Running · ${job.title}` :
    `${job.title} · ${st}`;
}

function pct(n, total) { return total ? (100 * n / total) : 0; }
function bar(parts, total) {
  return h("div", { class: "bar", role: "img", "aria-label": parts.map(([c, n]) => `${n} ${c}`).join(", ") },
    parts.filter(([, n]) => n > 0).map(([cls, n]) => h("span", { class: `seg-${cls}`, style: `width:${pct(n, total)}%` })));
}

function renderOverview(s) {
  const root = document.getElementById("tab-overview");
  const t = s.totals;
  const cleanDone = t.fields_done - t.fields_review;
  const pagesComplete = s.pages.filter((p) => !p.problem && Object.values(p.cells).every((c) => c.s === "done" || c.s === "review")).length;

  const banner = !s.cache_exists ? h("div", { class: "banner" },
    h("div", {}, h("b", {}, "No field cache yet. "),
      h("span", { class: "muted" }, "Preview the migration to carry over readings you already have, so nothing is paid for twice.")),
    h("button", { class: "btn btn-primary", onclick: () => switchTab("migrate") }, "Open migration")) : null;
  const cacheErr = s.cache_error ? h("div", { class: "banner" }, h("b", {}, "Field cache problem: "), s.cache_error) : null;

  const flow = h("div", { class: "card flow" },
    h("div", { class: "flow-step" }, icon(ICONS.scans), h("h3", {}, "Scans"),
      h("p", { class: "lede" }, "Each ledger page is two photos: left half and right half."),
      h("div", { class: "big" }, s.images.left + s.images.right, h("small", {}, "images")),
      h("div", { class: "kv" }, "Left halves", h("b", {}, s.images.left)),
      h("div", { class: "kv" }, "Right halves", h("b", {}, s.images.right))),
    h("div", { class: "flow-step" }, icon(ICONS.read), h("h3", {}, "Read with Claude"),
      h("p", { class: "lede" }, "Only fields that aren’t saved yet are read. Nothing is read twice."),
      h("div", { class: "big" }, `${Math.round(pct(t.fields_done, t.fields_total))}%`, h("small", {}, "of fields read")),
      bar([["done", t.fields_done]], t.fields_total),
      h("div", { class: "kv" }, "Still to read", h("b", {}, t.fields_total - t.fields_done))),
    h("div", { class: "flow-step" }, icon(ICONS.cache), h("h3", {}, "Field cache"),
      h("p", { class: "lede" }, "Every reading is checked and saved here before anything is written."),
      h("div", { class: "big" }, t.fields_done, h("small", {}, "fields saved")),
      bar([["done", cleanDone], ["review", t.fields_review], ["error", t.fields_error]], t.fields_total),
      h("div", { class: "kv" }, "Have a cell to review", h("b", {}, t.fields_review)),
      h("div", { class: "kv" }, "Errors", h("b", {}, t.fields_error))),
    h("div", { class: "flow-step" }, icon(ICONS.out), h("h3", {}, "Outputs"),
      h("p", { class: "lede" }, "Built from the cache. The old workbook is never rewritten."),
      h("div", { class: "big" }, pagesComplete, h("small", {}, `of ${s.pages.length} pages complete`)),
      s.outputs.map((o) => h("div", { class: "output-row" }, h("span", { class: `dot ${o.exists ? "on" : ""}` }),
        o.label, h("span", { class: "when" }, o.exists ? o.modified : "not created")))));

  const fieldBars = h("div", { class: "card card-pad" },
    h("div", { class: "section-head" }, h("h3", {}, "Progress by field")),
    h("div", { class: "field-bars" }, s.fields.map((f) => {
      let done = 0, review = 0, error = 0, total = 0;
      for (const p of s.pages) {
        const c = p.cells[f.id];
        if (!c || c.s === "no_image") continue;
        total++;
        if (c.s === "done") done++;
        if (c.s === "review") review++;
        if (c.s === "error") error++;
      }
      return h("div", { class: "field-bar" },
        h("span", {}, f.label, " ", h("span", { class: "badge badge-half" }, f.half === "left" ? "L" : "R")),
        bar([["done", done], ["review", review], ["error", error]], total),
        h("span", { class: "num" }, `${done + review}/${total}`));
    })));

  root.replaceChildren(...[banner, cacheErr, flow,
    h("div", { class: "section-head" }, h("h2", {}, "At a glance"),
      h("p", {}, "Green is saved, amber is saved with a cell to double-check, red needs attention.")),
    h("div", { class: "grid-2" }, fieldBars, needsCard(s))].filter(Boolean));
}

const NEED_TEXT = {
  field_error: ["error", "!", (n) => `${n.image}: ${n.field} couldn’t be saved`],
  page_mismatch: ["warn", "≠", (n) => `${n.image}: halves don’t line up`],
  crime_error: ["error", "!", (n) => `${n.image}: old-workbook write failed`],
  crime_in_progress: ["warn", "…", (n) => `${n.image}: interrupted old-workbook write`],
  complexion_error: ["error", "!", (n) => `${n.image}: Race write stopped`],
  complexion_conflict: ["warn", "≠", (n) => `${n.image}: Race cells disagree`],
  complexion_misaligned: ["warn", "↕", (n) => `${n.image}: rows moved in the old workbook`],
  complexion_in_progress: ["info", "…", (n) => `${n.image}: will resume next run`],
  card_error: ["error", "!", (n) => `Card ${n.image}: ${n.field} couldn’t be saved`],
};
function needsCard(s) {
  const items = s.needs.map((n) => {
    const [cls, sym, title] = NEED_TEXT[n.kind] || ["info", "i", () => n.image];
    return h("div", { class: `need ${cls}` }, h("span", { class: "need-icon" }, sym),
      h("div", {}, h("h4", {}, title(n)), h("p", {}, n.text)));
  });
  return h("div", { class: "card card-pad" },
    h("div", { class: "section-head" }, h("h3", {}, "Needs you"), h("span", { class: "muted" }, `${s.needs.length}`)),
    items.length ? h("div", { class: "needs" }, items) : h("p", { class: "empty" }, "Nothing needs attention right now."));
}

function pageMatches(p) {
  if (state.search) {
    const q = state.search.trim().toLowerCase();
    if (!`${p.left || ""} ${p.right || ""}`.toLowerCase().includes(q)) return false;
  }
  const states = Object.values(p.cells).map((c) => c.s);
  const complete = !p.problem && states.every((x) => x === "done" || x === "review" || x === "no_image");
  if (state.filter === "attention") return !!p.problem || states.includes("error") || states.includes("review");
  if (state.filter === "incomplete") return !complete;
  if (state.filter === "complete") return complete;
  return true;
}

function renderPages(s) {
  const root = document.getElementById("tab-pages");
  const seg = h("div", { class: "seg", role: "group" }, [["all", "All"], ["attention", "Needs attention"],
    ["incomplete", "Incomplete"], ["complete", "Complete"]].map(([id, label]) =>
    h("button", { class: state.filter === id ? "active" : "", onclick: () => { state.filter = id; renderPages(s); } }, label)));
  const search = h("input", { class: "search", type: "search", placeholder: "Find image, e.g. 101", value: state.search,
    oninput: (e) => { state.search = e.target.value; renderPagesBody(s); } });
  const legend = h("div", { class: "legend" },
    [["var(--done)", "Saved"], ["var(--review)", "Saved, check a cell"], ["var(--error)", "Error"],
      ["var(--progress)", "Reading"], ["var(--pending)", "Not read yet"]].map(([c, l]) =>
      h("span", {}, h("i", { style: `background:${c}` }), l)),
    h("span", {}, h("i", { style: "background:repeating-linear-gradient(135deg,transparent 0 3px,var(--border) 3px 4px)" }), "No image"));
  const body = h("div", { id: "pages-body" });
  root.replaceChildren(
    h("div", { class: "section-head" }, h("h2", {}, "Every page, every field"),
      h("p", {}, "One row per ledger page (left + right photo). Click a square to see what was read.")),
    h("div", { class: "toolbar" }, seg, search, legend),
    h("div", { class: "card" }, body));
  renderPagesBody(s);
}

function renderPagesBody(s) {
  const body = document.getElementById("pages-body");
  if (!body) return;
  const pages = s.pages.filter(pageMatches);
  if (!pages.length) { body.replaceChildren(h("p", { class: "empty" }, "No pages match.")); return; }
  const head = h("tr", {}, h("th", { class: "page-col" }, "Page (left · right)"), h("th", {}, "Rows"),
    s.fields.map((f, i) => h("th", { class: i === 0 ? "sep" : "" }, h("span", { class: "half" }, f.half === "left" ? "LEFT" : "RIGHT"), f.label)),
    h("th", { class: "sep" }, h("span", { class: "half" }, "OLD WB"), "Crime"), h("th", {}, h("span", { class: "half" }, "OLD WB"), "Race"));
  const rows = pages.map((p) => {
    const cells = s.fields.map((f, i) => {
      const c = p.cells[f.id];
      const key = f.half === "left" ? p.left_key : p.right_key;
      const img = f.half === "left" ? p.left : p.right;
      const label = `${img || "—"} · ${f.label}: ${STATE_LABEL[c.s] || c.s}${c.r ? ` (${c.r} to check)` : ""}${c.m ? ` — ${c.m}` : ""}`;
      const clickable = key && !["no_image", "not_on_page"].includes(c.s);
      return h("td", { class: i === 0 ? "sep" : "" }, h("button", {
        class: `cell ${c.s}`, title: label, "aria-label": label, disabled: !clickable,
        onclick: clickable ? () => openImage(key, f.id) : null,
      }));
    });
    const WB = { done: "✓ written", in_progress: "interrupted", error: "error", conflict: "conflict",
      misaligned: "rows moved", pending: "waiting", skipped: "skipped" };
    const wb = (st) => h("span", { class: `wb ${st === "done" ? "done" : (st && st !== "done" ? "err" : "")}` },
      st ? (WB[st] || st) : "—");
    return h("tr", {},
      h("td", { class: "page-col" }, h("b", {}, (p.left || "—").replace(/\.\w+$/, "")), h("span", {}, "· " + (p.right || "—").replace(/\.\w+$/, "")),
        p.problem ? h("div", { class: "row-problem", title: p.problem }, "⚠ " + p.problem) : null),
      h("td", {}, p.rows ?? "—"), cells,
      h("td", { class: "sep" }, wb(p.old_workbook.crime)), h("td", {}, wb(p.old_workbook.race)));
  });
  body.replaceChildren(h("div", { class: "heat-wrap" }, h("table", { class: "heat" }, h("thead", {}, head), h("tbody", {}, rows))));
}

async function openImage(key, focusField, kind = "") {
  const drawer = document.getElementById("drawer");
  const bodyEl = document.getElementById("drawer-body");
  bodyEl.replaceChildren(h("p", { class: "muted" }, "Loading…"));
  drawer.classList.add("open");
  drawer.setAttribute("aria-hidden", "false");
  document.getElementById("scrim").classList.add("open");
  try {
    const { body } = await api(`/api/image?key=${encodeURIComponent(key)}${kind ? `&kind=${kind}` : ""}`);
    document.getElementById("drawer-title").textContent = body.name;
    const blocks = Object.entries(body.fields).sort(([a], [b]) => (a === focusField ? -1 : b === focusField ? 1 : 0))
      .map(([id, f]) => {
        const review = f.rows.filter((r) => r.status === "review").length;
        const chipCls = f.status === "done" ? (review ? "review" : "done") : f.status;
        return h("div", { class: `field-block ${id === focusField ? "focus" : ""}` },
          h("h3", {}, f.label, h("span", { class: `chip ${chipCls}` },
            f.status === "done" ? (review ? `${review} to check` : "saved") : (STATE_LABEL[f.status] || f.status))),
          f.message ? h("p", { class: "muted" }, f.message) : null,
          f.rows.length ? h("table", { class: "readings" },
            h("thead", {}, h("tr", {}, h("th", {}, "#"), h("th", {}, "As written"), h("th", {}, "Note"))),
            h("tbody", {}, f.rows.map((r) => h("tr", { class: r.status === "review" ? "rev" : "" },
              h("td", { class: "num" }, r.row),
              h("td", {}, r.value ? r.value : h("span", { class: "blank" }, r.status === "review" ? "illegible" : "blank in register")),
              h("td", { class: "muted" }, r.note || ""))))) : null,
          f.source ? h("p", { class: "muted", style: "font-size:.76rem;margin-top:6px" }, `Saved by ${f.source}`) : null);
      });
    bodyEl.replaceChildren(...[
      body.half === "card" ? h("div", { class: "kv" }, "Kind", h("b", {}, "single-page card (one person)"))
        : h("div", { class: "kv" }, "Half of the ledger", h("b", {}, body.half)),
      body.half === "card" ? null : h("div", { class: "kv" }, "People on this page", h("b", {}, body.row_count ?? "not known yet")),
      body.superseded ? h("div", { class: "kv" }, "Older readings set aside (scan replaced)", h("b", {}, body.superseded)) : null,
      ...blocks].filter(Boolean));
  } catch (e) {
    bodyEl.replaceChildren(h("p", { class: "muted" }, e.message));
  }
}
function closeDrawer() {
  document.getElementById("drawer").classList.remove("open");
  document.getElementById("drawer").setAttribute("aria-hidden", "true");
  document.getElementById("scrim").classList.remove("open");
}

// ---------- run ----------
function commandLine(cmd) {
  const f = state.form, parts = [];
  if (cmd.options.includes("read_missing") && f.read_missing) parts.push("--read-missing");
  if (cmd.options.includes("only") && f.only.trim()) parts.push(`--only ${f.only.trim()}`);
  if (cmd.options.includes("limit") && String(f.limit).trim()) parts.push(`--limit ${f.limit}`);
  if (cmd.options.includes("out") && f.out.trim()) parts.push(`--out ${f.out.trim()}`);
  return parts.join(" ");
}

// The main flow: tick columns, pick scans, press Run.
const DONE_STATES = new Set(["done", "review"]);
const pageId = (p) => `${p.left || ""}|${p.right || ""}`;
const fileNum = (n) => { const m = /\d+/.exec(n || ""); return m ? Number(m[0]) : null; };
function pageLabel(p) {
  if (p.left && p.right) return `${p.left.replace(/\.[^.]+$/, "")} + ${p.right.replace(/\.[^.]+$/, "")}`;
  return (p.left || p.right).replace(/\.[^.]+$/, "") + (p.left ? " (left only)" : " (right only)");
}

function readPlan(s) {
  const r = state.read, fields = s.fields.filter((f) => r.fields.includes(f.id));
  const picked = new Set(r.pages);
  const pages = s.pages.filter((p) => picked.has(pageId(p)));
  let toRead = 0, saved = 0;
  const images = new Set(), readImages = new Set();
  for (const p of pages) {
    for (const f of fields) {
      const img = f.half === "left" ? p.left : p.right;
      if (!img) continue;
      images.add(img);
      if (DONE_STATES.has(p.cells[f.id].s)) saved++; else { toRead++; readImages.add(img); }
    }
  }
  const order = [...images].sort((a, b) => (fileNum(a) - fileNum(b)) || a.localeCompare(b));
  return { fields, pages, toRead, saved, images: order, readImages };
}

function renderRun(s) {
  const root = document.getElementById("tab-run");
  const r = state.read;
  const read = s.commands.find((c) => c.primary);
  const known = new Set(s.pages.map(pageId));
  r.pages = r.pages.filter((id) => known.has(id));

  // 1. columns
  const colStat = (f) => {
    let done = 0, total = 0;
    for (const p of s.pages) { const c = p.cells[f.id]; if (c.s === "no_image") continue; total++; done += DONE_STATES.has(c.s); }
    return { done, total };
  };
  const setFields = (ids) => { r.fields = ids; renderRun(s); };
  const colBox = (f) => {
    const st = colStat(f);
    return h("label", { class: "col-check" },
      h("input", { type: "checkbox", checked: r.fields.includes(f.id) ? true : null, onchange: (e) => {
        setFields(e.target.checked ? [...r.fields, f.id] : r.fields.filter((x) => x !== f.id));
      } }),
      h("span", { class: "col-name" }, f.label),
      h("span", { class: "col-prog" }, h("span", { class: "col-bar" }, h("span", { style: `width:${pct(st.done, st.total)}%` })),
        `${st.done}/${st.total}`));
  };
  const group = (half, title) => h("div", { class: "col-group" },
    h("div", { class: "col-group-head" }, h("b", {}, title),
      h("button", { class: "btn btn-small btn-ghost", onclick: () => setFields([...new Set([...r.fields, ...s.fields.filter((f) => f.half === half).map((f) => f.id)])]) }, "All")),
    s.fields.filter((f) => f.half === half).map(colBox));
  const colsCard = h("div", { class: "card card-pad form" },
    h("div", { class: "step-head" }, h("span", { class: "step-num" }, "1"), h("h2", {}, "Columns to read"),
      h("span", { class: "step-extra" },
        h("button", { class: "btn btn-small btn-ghost", onclick: () => setFields(s.fields.map((f) => f.id)) }, "All"),
        h("button", { class: "btn btn-small btn-ghost", onclick: () => setFields(s.fields.filter((f) => colStat(f).done < colStat(f).total).map((f) => f.id)) }, "Not finished"),
        h("button", { class: "btn btn-small btn-ghost", onclick: () => setFields([]) }, "Clear"))),
    h("div", { class: "col-groups" },
      group("left", "Left pages (even numbers)"), group("right", "Right pages (odd numbers)")));

  // 2. scans (pages)
  const finder = h("input", { type: "file", multiple: true, class: "visually-hidden", accept: "image/*,.jpg,.jpeg,.png",
    onchange: (e) => { pickFiles([...e.target.files].map((x) => x.name)); e.target.value = ""; } });
  const from = h("input", { type: "number", min: "0", placeholder: "from", "aria-label": "From scan number" });
  const to = h("input", { type: "number", min: "0", placeholder: "to", "aria-label": "To scan number" });
  const setPages = (ids) => { r.pages = [...new Set(ids)]; refreshPages(s); };
  const unfinished = (p) => r.fields.some((fid) => {
    const f = s.fields.find((x) => x.id === fid), img = f.half === "left" ? p.left : p.right;
    return img && !DONE_STATES.has(p.cells[fid].s);
  });
  function pickFiles(names) {
    const ids = [], missing = [];
    for (const n of names) {
      const p = s.pages.find((x) => x.left === n || x.right === n);
      if (p) ids.push(pageId(p)); else missing.push(n);
    }
    setPages([...r.pages, ...ids]);
    if (missing.length) toast(`Not in the scan folder, so skipped: ${missing.slice(0, 4).join(", ")}${missing.length > 4 ? ` and ${missing.length - 4} more` : ""}`);
    else if (ids.length) toast(`Picked ${ids.length} page${ids.length === 1 ? "" : "s"}`);
  }
  const grid = h("div", { class: "pick-grid", id: "pick-grid", role: "group", "aria-label": "Pages" },
    s.pages.map((p, i) => h("button", {
      type: "button", class: "pg", "data-id": pageId(p), "aria-label": `Page ${pageLabel(p)}`,
      title: [p.left && `left: ${p.left}`, p.right && `right: ${p.right}`, p.problem].filter(Boolean).join(" · "),
      onclick: (e) => {
        const id = pageId(p), picked = new Set(r.pages);
        if (e.shiftKey && state.lastPick !== null && state.lastPick !== i) {
          const on = !picked.has(id) || picked.has(pageId(s.pages[state.lastPick]));
          const [a, b] = [Math.min(i, state.lastPick), Math.max(i, state.lastPick)];
          for (let k = a; k <= b; k++) on ? picked.add(pageId(s.pages[k])) : picked.delete(pageId(s.pages[k]));
        } else if (picked.has(id)) picked.delete(id); else picked.add(id);
        state.lastPick = i;
        setPages([...picked]);
      },
    }, h("span", { class: "pg-name" }, pageLabel(p)), h("span", { class: "pg-dot" }))));
  const pagesCard = h("div", { class: "card card-pad form" },
    h("div", { class: "step-head" }, h("span", { class: "step-num" }, "2"), h("h2", {}, "Scans"),
      h("span", { class: "step-extra muted", id: "pg-count" })),
    h("p", { class: "hint", style: "margin:0" }, "Each box is one ledger page: an even-numbered left scan and the odd-numbered right scan after it. ",
      "Click to pick; ", h("b", {}, "shift-click"), " picks every page between that one and the last you clicked. ",
      "Only picked pages are read, in number order."),
    h("div", { class: "pick-tools" },
      h("button", { class: "btn btn-small", onclick: () => finder.click() }, "Choose in Finder…"), finder,
      h("button", { class: "btn btn-small btn-ghost", onclick: () => setPages(s.pages.map(pageId)) }, "All"),
      h("button", { class: "btn btn-small btn-ghost", disabled: r.fields.length ? null : true,
        title: "Pages where a ticked column isn't read yet", onclick: () => setPages(s.pages.filter(unfinished).map(pageId)) }, "Not finished"),
      h("button", { class: "btn btn-small btn-ghost", onclick: () => setPages([]) }, "Clear"),
      h("span", { class: "range-pick" }, "Numbers", from, "–", to,
        h("button", { class: "btn btn-small btn-ghost", onclick: () => {
          if (!from.value) { toast("Type the first scan number"); return; }
          const lo = Math.min(Number(from.value), Number(to.value || from.value)), hi = Math.max(Number(from.value), Number(to.value || from.value));
          const add = s.pages.filter((p) => [p.left, p.right].some((n) => n && fileNum(n) >= lo && fileNum(n) <= hi)).map(pageId);
          if (!add.length) { toast("No scans have numbers in that range"); return; }
          setPages([...r.pages, ...add]);
        } }, "Add"))),
    s.pages.length ? grid : h("p", { class: "empty" }, "No scans found."),
    h("div", { class: "legend hint" },
      h("span", {}, h("span", { class: "pg-dot sw done" }), " ticked columns all read"),
      h("span", {}, h("span", { class: "pg-dot sw part" }), " some read"),
      h("span", {}, h("span", { class: "pg-dot sw none" }), " none read yet")));

  // 3. run
  const running = state.job && state.job.state === "running";
  const out = h("input", { value: r.out, placeholder: "convict_records_new.xlsx", oninput: (e) => { r.out = e.target.value; } });
  const runCard = h("div", { class: "card card-pad form" },
    h("div", { class: "step-head" }, h("span", { class: "step-num" }, "3"), h("h2", {}, "Run")),
    h("div", { id: "read-summary" }),
    h("label", { class: "field", style: "max-width:420px" }, "Then rebuild the new workbook as", out,
      h("span", { class: "hint" }, "Built from everything saved so far. The old convict workbook is never touched.")),
    h("div", { class: "actions", id: "read-actions" }));

  const more = h("details", { class: "more-opts card card-pad", open: state.otherOpen ? true : null,
    ontoggle: (e) => { state.otherOpen = e.target.open; } },
  h("summary", {}, "Other commands (old workbook, separate exports)"),
  h("div", { style: "margin-top:14px" }, otherCommands(s)));

  const logCard = h("div", { class: "card log-card" },
    h("div", { class: "log-head" }, h("div", {}, h("b", {}, "Output"), " ", h("span", { class: "mono", id: "log-argv" })),
      h("span", { id: "log-state" })),
    h("pre", { class: "log", id: "log", "aria-live": "polite" }));

  const oldGrid = document.getElementById("pick-grid"), scroll = oldGrid ? oldGrid.scrollTop : 0;
  root.replaceChildren(h("div", { class: "run-flow" }, colsCard, pagesCard, runCard, logCard, more));
  const newGrid = document.getElementById("pick-grid");
  if (newGrid) newGrid.scrollTop = scroll;
  refreshPages(s);
  renderLog(true);
  void read;
}

function refreshPages(s) {
  const r = state.read, picked = new Set(r.pages);
  const fields = s.fields.filter((f) => r.fields.includes(f.id));
  document.querySelectorAll("#pick-grid .pg").forEach((b) => {
    const id = b.dataset.id, p = s.pages.find((x) => pageId(x) === id);
    b.classList.toggle("picked", picked.has(id));
    b.setAttribute("aria-pressed", picked.has(id) ? "true" : "false");
    let done = 0, total = 0;
    for (const f of fields) { const img = f.half === "left" ? p.left : p.right; if (!img) continue; total++; done += DONE_STATES.has(p.cells[f.id].s); }
    b.dataset.state = !total ? "" : done === total ? "done" : done ? "part" : "none";
  });
  const count = document.getElementById("pg-count");
  if (count) count.textContent = picked.size ? `${picked.size} of ${s.pages.length} pages picked` : `${s.pages.length} pages`;
  updateReadSummary(s);
}

function updateReadSummary(s) {
  const box = document.getElementById("read-summary"), actions = document.getElementById("read-actions");
  if (!box || !actions) return;
  const cmd = s.commands.find((c) => c.primary);
  const plan = readPlan(s);
  const running = state.job && state.job.state === "running";
  const kids = [];
  if (!plan.fields.length || !plan.pages.length) {
    kids.push(h("p", { class: "muted" }, !plan.fields.length ? "Tick at least one column above." : "Pick at least one page above."));
  } else {
    const leftF = plan.fields.filter((f) => f.half === "left").map((f) => f.label);
    const rightF = plan.fields.filter((f) => f.half === "right").map((f) => f.label);
    kids.push(h("p", {}, h("b", {}, plan.fields.map((f) => f.label).join(", ")), ` on ${plan.pages.length} page${plan.pages.length === 1 ? "" : "s"}.`));
    if (leftF.length) kids.push(h("p", { class: "hint" }, `Left scans: ${leftF.join(", ")}.`));
    if (rightF.length) kids.push(h("p", { class: "hint" }, `Right scans: ${rightF.join(", ")}.`));
    kids.push(h("p", { class: "hint" }, plan.toRead
      ? `${plan.readImages.size} scan${plan.readImages.size === 1 ? "" : "s"} to read, one Claude call each.` +
        (plan.saved ? ` ${plan.saved} column${plan.saved === 1 ? " is" : "s are"} already saved on these pages and won’t be read again.` : "")
      : "Everything ticked is already saved for these pages: Run only rebuilds the workbook (no Claude calls)."));
    const lo = plan.images[0], hi = plan.images[plan.images.length - 1];
    if (plan.images.length > 1) kids.push(h("p", { class: "hint" }, `Order: left pages first, then right pages, each by number (${lo} … ${hi}).`));
  }
  box.replaceChildren(...kids);
  const ready = plan.fields.length && plan.pages.length;
  actions.replaceChildren(
    h("button", { class: "btn btn-primary btn-big", disabled: (running || !ready) ? true : null, onclick: () => runRead(s) },
      running ? "A command is running…" : plan.toRead ? `Read ${plan.readImages.size} scan${plan.readImages.size === 1 ? "" : "s"}` : "Rebuild workbook"),
    ...(running ? [h("button", { class: "btn btn-danger", onclick: stopCommand }, "Stop (like Ctrl+C)")] : []),
    h("span", { class: `badge ${plan.toRead ? "badge-claude" : "badge-free"}` },
      plan.toRead ? "Uses your Claude subscription" : "Free: saved readings only"));
  void cmd;
}

async function runRead(s) {
  const cmd = s.commands.find((c) => c.primary), plan = readPlan(s);
  const allPages = plan.pages.length === s.pages.length;
  if (plan.toRead && allPages && plan.readImages.size > 20) {
    const ok = await confirmDialog("Read every page?", [
      h("p", {}, `This reads ${plan.readImages.size} scans with your Claude subscription. It stops cleanly at a usage limit; run it again afterwards to carry on. Finished columns are kept.`),
    ], "Read them");
    if (!ok) return;
  }
  return runCommand(cmd, { fields: plan.fields.map((f) => f.id), images: plan.images, out: state.read.out.trim() });
}

function otherCommands(s) {
  const others = s.commands.filter((c) => !c.primary);
  const cmd = others.find((c) => c.id === state.command) || others[0];
  state.command = cmd.id;
  const running = state.job && state.job.state === "running";
  const usesClaude = cmd.uses_claude || (cmd.id === "new_workbook" && state.form.read_missing);

  const list = h("div", { class: "cmd-list" }, others.map((c) => h("button", {
    class: `cmd ${c.id === cmd.id ? "active" : ""}`,
    onclick: () => { state.command = c.id; renderRun(s); },
  }, h("div", { class: "cmd-top" }, h("b", {}, c.title),
    h("span", { class: `badge ${c.uses_claude ? "badge-claude" : "badge-free"}` }, c.uses_claude ? "Uses Claude" : "No Claude calls")),
  h("p", {}, c.what))));

  const input = (name, label, attrs = {}) => h("label", { class: "field" }, label,
    h("input", { ...attrs, value: state.form[name], oninput: (e) => { state.form[name] = e.target.value; updateCmdline(); } }));
  const fields = [];
  if (cmd.options.includes("only")) fields.push(input("only", "Only this image", { placeholder: "e.g. 101.jpg", list: "image-names" }));
  if (cmd.options.includes("limit")) fields.push(input("limit", "At most N images", { type: "number", min: "1", placeholder: "all" }));
  if (cmd.options.includes("out")) fields.push(input("out", "Save as (new file name)", { placeholder: "default" }));
  const names = h("datalist", { id: "image-names" }, s.pages.flatMap((p) => [p.left, p.right]).filter(Boolean).map((n) => h("option", { value: n })));

  const readMissing = cmd.options.includes("read_missing") ? h("label", { class: "check" },
    h("input", { type: "checkbox", checked: state.form.read_missing, onchange: (e) => { state.form.read_missing = e.target.checked; renderRun(s); } }),
    h("span", {}, h("b", {}, "Read missing fields first. "),
      h("span", { class: "muted" }, "Reads only fields not saved yet (uses Claude), then builds. Leave off to build from saved readings only."))) : null;

  const cmdline = h("div", { class: "cmdline", id: "cmdline" });
  function updateCmdline() {
    cmdline.replaceChildren("$ ", h("b", {}, `./${launcherName(cmd.id)}`), " ", commandLine(cmd));
  }
  updateCmdline();

  const form = h("div", { class: "card card-pad form" },
    h("div", {}, h("h2", {}, cmd.title), h("p", { class: "muted" }, cmd.what)),
    fields.length ? h("div", { class: "form-row" }, fields) : null, names, readMissing, cmdline,
    h("div", { class: "actions" },
      h("button", { class: "btn btn-primary", disabled: running, onclick: () => runCommand(cmd) },
        running ? "A command is running…" : "Run"),
      running ? h("button", { class: "btn btn-danger", onclick: stopCommand }, "Stop (like Ctrl+C)") : null,
      h("span", { class: `badge ${usesClaude ? "badge-claude" : "badge-free"}` },
        usesClaude ? "Uses your Claude usage for images not read yet" : "Free: uses saved readings only")));

  return h("div", { class: "run-layout" }, list, form);
}

const LAUNCHERS = { crime: "run_batch.sh", complexion: "run_complexion_batch.sh", complexion_export: "run_complexion_export.sh",
  age_birthplace: "run_age_birthplace_export.sh", conviction: "run_conviction_export.sh", new_workbook: "run_new_workbook.sh",
  migration_apply: "run_tracking_migration.sh" };
function launcherName(id) { return LAUNCHERS[id] || id; }

function lineClass(line) {
  if (/^(ERROR|STOPPED|MISMATCH|CONFLICT|EXCEL WRITE ERROR|Traceback|NOT SIGNED IN)/.test(line.trim())) return "l-err";
  if (/^(OK \(|Done\.|Built |Saved |Wrote )/.test(line.trim())) return "l-ok";
  if (/(SUBSCRIPTION LIMIT|WARNING|NOTE:|Skipping|Nothing to)/.test(line)) return "l-warn";
  if (/^\s+(reading row|using the)/.test(line)) return "l-dim";
  if (/^(\[\d+\/\d+\]|---)/.test(line.trim())) return "l-head";
  return "";
}

function renderLog(full = false) {
  for (const prefix of ["log", "clog"]) renderLogBox(prefix, full);
}
function renderLogBox(prefix, full) {
  const log = document.getElementById(prefix);
  if (!log) return;
  const job = state.job;
  document.getElementById(`${prefix}-argv`).textContent = job ? job.argv : "";
  const st = document.getElementById(`${prefix}-state`);
  st.className = `pill pill-${job ? job.state : "idle"}`;
  st.textContent = job ? `${job.state} · ${job.elapsed}s` : "nothing run yet";
  if (!job) { log.replaceChildren(h("span", { class: "l-dim" }, "Pick a command and press Run. Its output appears here, live.")); return; }
  const stick = log.scrollTop + log.clientHeight >= log.scrollHeight - 30;
  const have = full ? 0 : log.childElementCount;
  if (full) log.replaceChildren();
  for (const line of job.lines.slice(have)) log.append(h("div", { class: lineClass(line) }, line || " "));
  if (stick || full) log.scrollTop = log.scrollHeight;
}

async function runCommand(cmd, extra = {}) {
  const params = {};
  for (const k of cmd.options) params[k] = state.form[k];
  Object.assign(params, extra);
  try {
    const { status, body } = await api("/api/run", { method: "POST", body: JSON.stringify({ command: cmd.id, params }) });
    if (status === 409 && body.stuck) {
      const ok = await confirmDialog("A previous run didn’t finish", [
        h("p", {}, "These images were left in progress in the old workbook. Rows may be half written. Check the last rows of the old workbook before continuing — continuing can add a page twice."),
        h("ul", {}, body.stuck.map((n) => h("li", {}, n))),
        h("label", { class: "check" }, h("input", { type: "checkbox", "data-required": true }),
          h("span", {}, "I checked the end of the old workbook and want to continue.")),
      ], "Continue anyway");
      if (ok) return runCommand(cmd, { confirm: true });
      return;
    }
    state.job = { ...body.job, lines: [] };
    state.jobSince = 0;
    state.lastJobState = "running";
    renderRun(state.status);
    renderCards(state.status);
    renderPill();
  } catch (e) {
    toast(e.message);
  }
}

async function stopCommand() {
  try { await api("/api/stop", { method: "POST", body: "{}" }); toast("Stopping…"); } catch (e) { toast(e.message); }
}

// ---------- cards (single-page convict cards) ----------
const CARD_CMD = { read: { id: "cards_read", options: ["images", "out"] }, build: { id: "cards_build", options: ["out"] } };
const cardDone = (c) => DONE_STATES.has(c.s);
function cardState(card) {
  if (card.skipped) return "skipped";
  const cells = Object.values(card.cells), done = cells.filter(cardDone).length;
  return done === cells.length ? "done" : done ? "part" : "none";
}
function cardMatches(card) {
  const f = state.cards.filter, cells = Object.values(card.cells);
  if (f === "attention") return cells.some((c) => c.s === "error" || c.s === "review");
  if (f === "incomplete") return !["done", "skipped"].includes(cardState(card));
  if (f === "skipped") return cardState(card) === "skipped";
  if (f === "complete") return cardState(card) === "done";
  return true;
}

function renderCards(s) {
  const root = document.getElementById("tab-cards");
  if (!root || !s) return;
  const cs = s.cards, c = state.cards;
  const head = h("div", { class: "section-head" }, h("h2", {}, "Single-page cards"),
    h("p", {}, "One scan per prisoner: the printed “Louisiana State Penitentiary” record card. Kept apart from the ledger: its own scan folder, its own cache (card_cache.json) and its own workbook."));
  if (!cs || !cs.configured) {
    root.replaceChildren(head, h("div", { class: "banner" }, h("b", {}, "No card config. "),
      "Start this page with ./run_web.sh (it reads scripts/config_cards.json)."));
    return;
  }
  const known = new Set(cs.cards.map((x) => x.name));
  c.picked = c.picked.filter((n) => known.has(n));
  const parts = [head];
  if (!cs.folder_exists) parts.push(h("div", { class: "banner" }, h("div", {}, h("b", {}, "Card folder not found. "),
    h("span", { class: "muted" }, "Create this folder and put the card scans in it (jpg, png or webp), then press Refresh: "),
    h("span", { class: "mono" }, cs.folder))));
  else if (!cs.cards.length) parts.push(h("div", { class: "banner" }, h("div", {}, h("b", {}, "No card scans yet. "),
    h("span", { class: "muted" }, "Put them in "), h("span", { class: "mono" }, cs.folder), h("span", { class: "muted" }, ", then press Refresh."))));
  if (cs.cache_error) parts.push(h("div", { class: "banner" }, h("b", {}, "Card cache problem: "), cs.cache_error));

  const t = cs.totals;
  parts.push(h("div", { class: "tiles" },
    h("div", { class: "tile" }, h("p", {}, "Card scans"), h("div", { class: "big" }, cs.cards.length)),
    h("div", { class: "tile" }, h("p", {}, "Cards fully read"), h("div", { class: "big" }, t.complete, h("small", {}, ` of ${cs.cards.length}`))),
    h("div", { class: "tile" }, h("p", {}, "Fields saved"), h("div", { class: "big" }, `${Math.round(pct(t.done, t.total))}%`),
      bar([["done", t.done - t.review], ["review", t.review], ["error", t.error]], t.total)),
    h("div", { class: "tile" }, h("p", {}, "Cells to check"), h("div", { class: "big" }, t.review)),
    h("div", { class: "tile", title: "Scans that aren’t a card front, e.g. a card’s blank back. Looked at once, never read again." },
      h("p", {}, "Skipped (not a card front)"), h("div", { class: "big" }, t.skipped)),
    h("div", { class: "tile" }, h("p", {}, "Errors"), h("div", { class: "big" }, t.error)),
    h("div", { class: "tile" }, h("p", {}, cs.output.file), h("div", { class: "big", style: "font-size:1rem" },
      cs.output.exists ? cs.output.modified : "not created"))));

  // pick + run
  const setPicked = (names) => { c.picked = [...new Set(names)]; refreshCardPicks(s); };
  const grid = h("div", { class: "pick-grid", id: "card-grid", role: "group", "aria-label": "Cards" },
    cs.cards.map((card, i) => h("button", {
      type: "button", class: "pg", "data-name": card.name, "aria-label": `Card ${card.name}`,
      title: card.skipped ? `${card.name}: skipped, ${card.skipped}` : card.name,
      onclick: (e) => {
        const picked = new Set(c.picked);
        if (e.shiftKey && c.lastPick !== null && c.lastPick !== i) {
          const on = !picked.has(card.name) || picked.has(cs.cards[c.lastPick].name);
          const [a, b] = [Math.min(i, c.lastPick), Math.max(i, c.lastPick)];
          for (let k = a; k <= b; k++) on ? picked.add(cs.cards[k].name) : picked.delete(cs.cards[k].name);
        } else if (picked.has(card.name)) picked.delete(card.name); else picked.add(card.name);
        c.lastPick = i;
        setPicked([...picked]);
      },
    }, h("span", { class: "pg-name" }, card.name.replace(/\.[^.]+$/, "")), h("span", { class: "pg-dot" }))));
  const out = h("input", { value: c.out, placeholder: cs.output.file, oninput: (e) => { c.out = e.target.value; } });
  parts.push(h("div", { class: "run-flow", style: "margin-top:16px" },
    h("div", { class: "card card-pad form" },
      h("div", { class: "step-head" }, h("span", { class: "step-num" }, "1"), h("h2", {}, "Pick cards"),
        h("span", { class: "step-extra muted", id: "card-count" })),
      h("p", { class: "hint", style: "margin:0" }, "Each box is one card scan. Click to pick; ", h("b", {}, "shift-click"),
        " picks a whole stretch. All of a card’s missing fields are read in one Claude call; saved fields are never read again."),
      h("div", { class: "pick-tools" },
        h("button", { class: "btn btn-small btn-ghost", onclick: () => setPicked(cs.cards.map((x) => x.name)) }, "All"),
        h("button", { class: "btn btn-small btn-ghost", onclick: () => setPicked(cs.cards.filter((x) => !["done", "skipped"].includes(cardState(x))).map((x) => x.name)) }, "Not finished"),
        h("button", { class: "btn btn-small btn-ghost", onclick: () => setPicked([]) }, "Clear")),
      cs.cards.length ? grid : h("p", { class: "empty" }, "No card scans found."),
      h("div", { class: "legend hint" },
        h("span", {}, h("span", { class: "pg-dot sw done" }), " every field saved"),
        h("span", {}, h("span", { class: "pg-dot sw part" }), " some saved"),
        h("span", {}, h("span", { class: "pg-dot sw none" }), " not read yet"),
        h("span", {}, h("span", { class: "pg-dot sw skipped" }), " skipped: not a card front"))),
    h("div", { class: "card card-pad form" },
      h("div", { class: "step-head" }, h("span", { class: "step-num" }, "2"), h("h2", {}, "Run")),
      h("div", { id: "card-summary" }),
      h("label", { class: "field", style: "max-width:420px" }, "Then rebuild the card workbook as", out,
        h("span", { class: "hint" }, "One row per card, your 15 columns. Birth Year (Estimated) = Imprisonment Year − Age. Uncertain cells are yellow.")),
      h("div", { class: "actions", id: "card-actions" })),
    h("div", { class: "card log-card", style: "margin-top:0" },
      h("div", { class: "log-head" }, h("div", {}, h("b", {}, "Output"), " ", h("span", { class: "mono", id: "clog-argv" })),
        h("span", { id: "clog-state" })),
      h("pre", { class: "log", id: "clog", "aria-live": "polite" }))));

  // table of every card and field
  const seg = h("div", { class: "seg", role: "group" }, [["all", "All"], ["attention", "Needs attention"],
    ["incomplete", "Incomplete"], ["complete", "Complete"], ["skipped", "Skipped"]].map(([id, label]) =>
    h("button", { class: c.filter === id ? "active" : "", onclick: () => { c.filter = id; renderCards(s); } }, label)));
  const rows = cs.cards.filter(cardMatches).map((card) => h("tr", {},
    h("td", { class: "page-col" }, h("b", {}, card.name.replace(/\.[^.]+$/, "")),
      card.skipped ? h("div", { class: "row-problem row-skip", title: card.skipped }, "skipped: " + card.skipped) : null),
    cs.fields.map((f, i) => {
      const cell = card.cells[f.id];
      const label = `${card.name} · ${f.label}: ${STATE_LABEL[cell.s] || cell.s}${cell.r ? " (to check)" : ""}${cell.m ? ` — ${cell.m}` : ""}`;
      const clickable = !!card.key;
      return h("td", { class: i === 0 ? "sep" : "" }, h("button", { class: `cell ${cell.s}`, title: label, "aria-label": label,
        disabled: !clickable, onclick: clickable ? () => openImage(card.key, f.id, "card") : null }));
    })));
  parts.push(h("div", { class: "section-head" }, h("h2", {}, "Every card, every field"),
    h("p", {}, "Click a square to see what was read. Birth Year isn’t read, so it has no square.")),
  h("div", { class: "toolbar" }, seg),
  h("div", { class: "card" }, rows.length ? h("div", { class: "heat-wrap" }, h("table", { class: "heat" },
    h("thead", {}, h("tr", {}, h("th", { class: "page-col" }, "Card"), cs.fields.map((f, i) => h("th", { class: i === 0 ? "sep" : "" }, f.label)))),
    h("tbody", {}, rows))) : h("p", { class: "empty" }, "No cards match.")));

  const oldGrid = document.getElementById("card-grid"), scroll = oldGrid ? oldGrid.scrollTop : 0;
  root.replaceChildren(...parts);
  const newGrid = document.getElementById("card-grid");
  if (newGrid) newGrid.scrollTop = scroll;
  refreshCardPicks(s);
  renderLog(true);
}

function refreshCardPicks(s) {
  const cs = s.cards, c = state.cards, picked = new Set(c.picked);
  document.querySelectorAll("#card-grid .pg").forEach((b) => {
    const card = cs.cards.find((x) => x.name === b.dataset.name);
    b.classList.toggle("picked", picked.has(b.dataset.name));
    b.setAttribute("aria-pressed", picked.has(b.dataset.name) ? "true" : "false");
    b.dataset.state = card ? cardState(card) : "";
  });
  const count = document.getElementById("card-count");
  if (count) count.textContent = picked.size ? `${picked.size} of ${cs.cards.length} picked` : `${cs.cards.length} cards`;
  const box = document.getElementById("card-summary"), actions = document.getElementById("card-actions");
  if (!box || !actions) return;
  const chosen = cs.cards.filter((x) => picked.has(x.name));
  const toRead = chosen.filter((x) => !["done", "skipped"].includes(cardState(x)));
  const skippedPicked = chosen.filter((x) => cardState(x) === "skipped").length;
  const running = state.job && state.job.state === "running";
  box.replaceChildren(h("p", { class: chosen.length ? "" : "muted" }, !chosen.length ? "Pick at least one card above, or just rebuild the workbook from what’s saved."
    : toRead.length ? `${toRead.length} card${toRead.length === 1 ? "" : "s"} to read, one Claude call each.` +
      (chosen.length - toRead.length - skippedPicked > 0 ? ` ${chosen.length - toRead.length - skippedPicked} picked card${chosen.length - toRead.length - skippedPicked === 1 ? " is" : "s are"} already fully saved and won’t be read again.` : "") +
      (skippedPicked ? ` ${skippedPicked} picked scan${skippedPicked === 1 ? " was" : "s were"} skipped as not a card front and won’t be read again.` : "")
      : "Every picked card is already saved or skipped: nothing to read."));
  actions.replaceChildren(
    h("button", { class: "btn btn-primary btn-big", disabled: (running || !toRead.length) ? true : null, onclick: () => runCards(s, toRead) },
      running ? "A command is running…" : `Read ${toRead.length || ""} card${toRead.length === 1 ? "" : "s"}`.replace("  ", " ")),
    h("button", { class: "btn", disabled: running ? true : null, onclick: () => runCommand(CARD_CMD.build, { out: c.out.trim() }) }, "Rebuild workbook only"),
    ...(running ? [h("button", { class: "btn btn-danger", onclick: stopCommand }, "Stop (like Ctrl+C)")] : []),
    h("span", { class: `badge ${toRead.length ? "badge-claude" : "badge-free"}` }, toRead.length ? "Reading uses your Claude subscription" : "Rebuilding is free"));
}

async function runCards(s, toRead) {
  if (toRead.length > 20) {
    const ok = await confirmDialog(`Read ${toRead.length} cards?`, [
      h("p", {}, `This reads ${toRead.length} cards with your Claude subscription. It stops cleanly at a usage limit; run it again afterwards to carry on. Saved fields are kept.`),
    ], "Read them");
    if (!ok) return;
  }
  return runCommand(CARD_CMD.read, { images: toRead.map((x) => x.name), out: state.cards.out.trim() });
}

// ---------- migrate ----------
function renderMigrate(s) {
  const root = document.getElementById("tab-migrate");
  const m = state.migration;
  const intro = h("div", { class: "card card-pad" },
    h("h2", {}, "Carry existing results into the field cache"),
    h("p", { class: "muted", style: "margin:6px 0 14px" },
      "Your old progress files only say which pages were written, mostly without the values. The migration carries over what can be tied to a specific scan — offence, parish and residence from the old workbook’s File Name rows, and race from complexion_export.xlsx — and lists everything else. It only reads the old files; it never changes them."),
    h("div", { class: "actions" },
      h("button", { class: "btn btn-primary", disabled: state.migrationLoading, onclick: loadMigration },
        state.migrationLoading ? "Reading files…" : (m ? "Preview again" : "Preview migration")),
      m && !m.error ? h("button", { class: "btn", onclick: applyMigration }, "Apply…") : null,
      h("span", { class: "muted", style: "font-size:.85rem" }, "Save the old workbook in Excel first — the file on disk is what’s read.")));
  const parts = [intro];
  if (m && m.error) parts.push(h("div", { class: "card card-pad", style: "margin-top:16px" }, h("p", {}, m.error)));
  if (m && !m.error) {
    const labels = Object.fromEntries(s.fields.map((f) => [f.id, f.label]));
    parts.push(
      h("div", { class: "section-head" }, h("h2", {}, "Will carry over"), h("p", {}, "Fields already in the cache are never overwritten.")),
      h("div", { class: "tiles" }, Object.entries(m.carry_over).map(([f, n]) =>
        h("div", { class: "tile" }, h("p", {}, labels[f] || f), h("div", { class: "big" }, n, h("small", {}, "images"))))),
      h("div", { class: "section-head" }, h("h2", {}, `Needs reconciliation · ${m.reconcile.length}`),
        h("p", {}, "Not carried over. Nothing is re-read automatically for pages already written.")),
      h("div", { class: "card card-pad" }, m.reconcile.length ? h("div", { class: "needs" }, m.reconcile.map((r) =>
        h("div", { class: "need warn" }, h("span", { class: "need-icon" }, "?"),
          h("div", {}, h("h4", {}, `${r.image} · ${r.fields}`), h("p", {}, r.reason))))) : h("p", { class: "empty" }, "Nothing to reconcile.")),
      m.info.length ? h("details", { class: "notes" }, h("summary", {}, `Notes (${m.info.length})`), h("ul", {}, m.info.map((i) => h("li", {}, i)))) : null,
      m.skipped.length ? h("details", { class: "notes" }, h("summary", {}, `Skipped because already in the cache (${m.skipped.length})`),
        h("ul", {}, m.skipped.map((i) => h("li", {}, i)))) : null);
  }
  root.replaceChildren(...parts.filter(Boolean));
}

async function loadMigration() {
  state.migrationLoading = true;
  renderMigrate(state.status);
  try { state.migration = (await api("/api/migration-preview")).body; } catch (e) { state.migration = { error: e.message }; }
  state.migrationLoading = false;
  renderMigrate(state.status);
}

async function applyMigration() {
  const ok = await confirmDialog("Apply the migration?", [
    h("p", {}, "This writes field_cache.json (an existing one is backed up first). The old progress files, workbook and exports are not changed."),
    h("label", { class: "check" }, h("input", { type: "checkbox", "data-required": true }),
      h("span", {}, "I saved the old workbook in Excel and reviewed the preview.")),
  ], "Apply");
  if (!ok) return;
  try {
    const { body } = await api("/api/run", { method: "POST", body: JSON.stringify({ command: "migration_apply", params: { confirm: true } }) });
    state.job = { ...body.job, lines: [] };
    state.jobSince = 0;
    state.lastJobState = "running";
    switchTab("run");
  } catch (e) { toast(e.message); }
}

// ---------- guide (static) ----------
function renderGuide() {
  const left = ["Registered No.", "Name", "Age", "Height", "Weight", "Complexion", "Eyes", "Hair", "Marks on person", "…", "Birthplace", "Birthplace of father"];
  const right = ["Birthplace of mother", "Occupation", "Time of conviction", "Offence", "Term of imprisonment", "Parish", "Residence", "Terms served", "When received", "Expiration of sentence", "Remarks"];
  const tracked = new Set(["Name", "Age", "Complexion", "Birthplace", "Occupation", "Time of conviction", "Offence", "Parish", "Residence", "When received"]);
  const cols = (list) => h("div", { class: "cols" }, list.map((c) => h("span", { class: tracked.has(c) ? "tracked" : "" }, c)));
  const step = (n, title, text) => h("div", { class: "card guide-step" }, h("div", { class: "n" }, n), h("h3", {}, title), h("p", {}, text));
  const row = (chip, text) => h("tr", {}, h("td", {}, h("span", { class: `chip ${chip[0]}` }, chip[1])), h("td", { class: "muted" }, text));
  document.getElementById("tab-guide").replaceChildren(h("div", { class: "guide" },
    h("div", { class: "section-head" }, h("h2", {}, "How it works"), h("p", {}, "Same scripts as the terminal commands — this page just shows and runs them.")),
    h("div", { class: "guide-steps" },
      step(1, "Photograph", "Each open ledger page is two photos. Left halves go in images_complexion/, right halves in images/. Page 100’s partner is 101."),
      step(2, "Read only what’s missing", "A command asks Claude for just the fields it needs that aren’t saved yet. If everything’s saved, nothing is sent."),
      step(3, "Check, then save", "Each reading must have numbered rows and match the row count of fields already saved for that photo. Then it’s saved to the field cache."),
      step(4, "Write outputs", "Exports and the new workbook are rebuilt from the cache, in page order, with uncertain cells in yellow. The old workbook is only touched by its two commands, with their alignment checks.")),
    h("div", { class: "card card-pad" }, h("h3", { style: "margin-bottom:12px" }, "Where each field is on the page"),
      h("div", { class: "ledger" }, h("div", {}, h("h4", {}, "Left half (even photo)"), cols(left)),
        h("div", {}, h("h4", {}, "Right half (odd photo)"), cols(right))),
      h("p", { class: "muted", style: "margin-top:12px;font-size:.88rem" },
        "“Time of conviction” is the column with that printed heading — a date as the clerk wrote it. It’s never the term of imprisonment, and no date is calculated.")),
    h("div", { class: "card card-pad" }, h("h3", { style: "margin-bottom:12px" }, "Single-page cards (Cards tab)"),
      h("p", { class: "muted", style: "margin-bottom:10px;font-size:.9rem" }, "A different record: one printed card per prisoner, one scan per card, in its own folder and cache. Each field comes from one box:"),
      h("div", { class: "cols" }, [["Name", "Name line, top right"], ["Age", "Age"], ["Birthplace", "Nativity"], ["Race", "Race"],
        ["Imprisonment day / month / year", "Date Received"], ["Sex", "not printed: judged from the card, flagged if unclear"],
        ["Parish", "Parish"], ["Home Address", "Home Address"], ["Crime", "Crime"], ["Sentence", "Term"],
        ["Discharge Year", "the discharge note (never an Expiration date)"], ["Occupation", "unlabeled, foot of Description and Marks"],
        ["Birth Year (Estimated)", "not read: Imprisonment Year − Age"]].map(([f, box]) => h("span", { class: "tracked", title: box }, `${f} ← ${box}`)))),
    h("div", { class: "card card-pad" }, h("h3", { style: "margin-bottom:8px" }, "What the colors mean"),
      h("table", { class: "status-table" }, h("tbody", {},
        row(["done", "Saved"], "Read, checked and saved. Not the same as verified by a person."),
        row(["review", "Saved · check"], "Saved, but at least one cell was hard to read. It stays blank or uncertain and is highlighted yellow in every export."),
        row(["error", "Error"], "The last attempt failed (for example the reading was malformed or its row count didn’t match). Other fields are unaffected; it’s retried next run."),
        row(["pending", "Not read yet"], "Nothing saved for this field yet."))),
      h("p", { class: "muted", style: "margin-top:12px;font-size:.88rem" },
        "Matching row counts catch split or merged rows, but they can’t prove every person lines up perfectly — spot-check pages against the photos."))));
}

// ---------- tabs, theme, boot ----------
function switchTab(tab) {
  state.tab = tab;
  try { history.replaceState(null, "", `#${tab}`); } catch (_) { /* ignore */ }
  document.querySelectorAll(".tabs button").forEach((b) => b.classList.toggle("active", b.dataset.tab === tab));
  document.querySelectorAll(".tab").forEach((t) => t.classList.toggle("active", t.id === `tab-${tab}`));
  if (tab === "run" && state.status) renderRun(state.status);
  if (tab === "cards" && state.status) renderCards(state.status);
}

function applyTheme(theme) {
  if (theme) document.documentElement.setAttribute("data-theme", theme);
  else document.documentElement.removeAttribute("data-theme");
}
function toggleTheme() {
  const current = document.documentElement.getAttribute("data-theme") ||
    (matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light");
  const next = current === "dark" ? "light" : "dark";
  applyTheme(next);
  try { localStorage.setItem("theme", next); } catch (_) { /* private mode */ }
}

document.querySelectorAll(".tabs button").forEach((b) => b.addEventListener("click", () => switchTab(b.dataset.tab)));
document.getElementById("refresh").addEventListener("click", () => { loadStatus(); toast("Refreshed"); });
document.getElementById("theme").addEventListener("click", toggleTheme);
document.getElementById("drawer-close").addEventListener("click", closeDrawer);
document.getElementById("scrim").addEventListener("click", closeDrawer);
document.addEventListener("keydown", (e) => { if (e.key === "Escape") closeDrawer(); });
try { applyTheme(localStorage.getItem("theme")); } catch (_) { /* ignore */ }

try {
  const q = new URLSearchParams(location.search).get("theme");
  if (q === "light" || q === "dark") applyTheme(q);
} catch (_) { /* ignore */ }
renderGuide();
const startTab = location.hash.slice(1);
if (["overview", "pages", "run", "cards", "migrate", "guide"].includes(startTab)) switchTab(startTab);
loadStatus();
setInterval(pollJob, 1000);
setInterval(() => { if (!state.job || state.job.state !== "running") loadStatus(); }, 20000);
setInterval(() => { if (state.job && state.job.state === "running") loadStatus(); }, 6000);
