"use strict";

const TOKEN = document.querySelector('meta[name="api-token"]').content;
const state = {
  status: null, tab: "overview", runId: null, detail: null, detailId: null, detailLoading: false,
  filter: { color: "red", column: "", q: "", limit: 300 },
  command: "check",
  form: null, job: null, jobSince: 0, lastJobState: null,
  login: null, loginLoading: false, loginTest: null, loginTesting: false,
  inspect: {}, inspecting: null, uploading: null, moreOpen: false, lastPick: null,
};

const REASON_TEXT = {
  match: "Matches two independent readings",
  match_blank: "Blank in the sheet and in the register",
  match_abbreviation: "Abbreviation difference accepted as a convention",
  alignment_uncertain: "Row alignment uncertain",
  no_reading: "No reading for this cell",
  ditto_unresolved: "Ditto mark couldn’t be resolved",
  illegible: "Register entry illegible",
  not_verified_fullres: "Not yet confirmed at full resolution",
  abbreviation_difference: "Abbreviation differs from the register",
  readings_disagree: "The two readings disagree",
  uncertain_handwriting: "Handwriting can be read more than one way",
  mismatch_unadjudicated: "Probable error, not adjudicated yet",
  mismatch_disputed: "Difference disputed by the adjudication",
  mismatch_undecided: "Difference undecided",
  mismatch_confirmed: "Value contradicts the register",
  missing_confirmed: "Value missing from the sheet",
  unexpected_value_confirmed: "Sheet has a value where the register is blank",
  pairing_unconfirmed: "Page pairing not confirmed",
  rows_swapped: "Right value, but two rows are swapped",
};
const COLOR_LABEL = { blue: "BLUE", yellow: "YELLOW", red: "RED", orange: "ORANGE" };
const colorBar = (c) => [["blue", c.blue || 0], ["yellow", c.yellow || 0], ["orange", c.orange || 0], ["red", c.red || 0]];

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
const icon = (paths) => h("span", { class: "flow-icon", html: `<svg viewBox="0 0 24 24" aria-hidden="true">${paths}</svg>` });
const ICONS = {
  scans: '<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 8h8M8 12h8M8 16h5"/>',
  read: '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/>',
  check: '<path d="M4 12l5 5L20 6"/>',
  out: '<path d="M4 4h10l6 6v10H4z"/><path d="M14 4v6h6M8 14h8M8 17h5"/>',
  ok: '<path d="M5 12l5 5L19 7"/>',
  bad: '<path d="M12 8v5M12 17h.01"/><circle cx="12" cy="12" r="9"/>',
  unknown: '<path d="M9.5 9a2.5 2.5 0 1 1 3.5 2.3c-.6.3-1 .9-1 1.6V14M12 17h.01"/><circle cx="12" cy="12" r="9"/>',
};

async function api(path, opts = {}) {
  const res = await fetch(path, {
    ...opts, headers: { "X-Token": TOKEN, "Content-Type": "application/json", ...(opts.headers || {}) },
  });
  let body = {};
  try { body = await res.json(); } catch (_) { /* empty */ }
  if (!res.ok) throw new Error(body.error || `Request failed (${res.status})`);
  return body;
}

function toast(msg) {
  const t = document.getElementById("toast");
  t.textContent = msg;
  t.classList.add("show");
  clearTimeout(toast._t);
  toast._t = setTimeout(() => t.classList.remove("show"), 3400);
}

function confirmDialog(title, bodyNodes, okLabel = "Continue") {
  const modal = document.getElementById("modal");
  document.getElementById("modal-title").textContent = title;
  document.getElementById("modal-body").replaceChildren(...bodyNodes);
  document.getElementById("modal-ok").textContent = okLabel;
  return new Promise((resolve) => {
    modal.addEventListener("close", () => resolve(modal.returnValue === "ok"), { once: true });
    modal.showModal();
  });
}

function pct(n, total) { return total ? (100 * n / total) : 0; }
function bar(parts, total, cls = "bar") {
  return h("div", { class: cls, role: "img", "aria-label": parts.map(([c, n]) => `${n} ${c}`).join(", ") },
    parts.filter(([, n]) => n > 0).map(([c, n]) => h("span", { class: `seg-${c}`, style: `width:${pct(n, total)}%` })));
}
function fmtTime(iso) {
  if (!iso) return "—";
  const d = new Date(iso);
  return isNaN(d) ? iso : d.toLocaleString(undefined, { month: "short", day: "numeric", hour: "2-digit", minute: "2-digit" });
}
function latestRun() { return (state.status && state.status.runs[0]) || null; }

// ---------- data ----------
async function loadStatus() {
  try {
    const s = await api("/api/status");
    state.status = s;
    if (s.job && !state.job) { state.job = s.job; state.jobSince = 0; }
    if (!state.form) initForm(s);
    if (!state.runId && s.runs.length) state.runId = s.runs[0].id;
    if (s.login && !state.login) state.login = s.login;
    render();
  } catch (e) { toast(e.message); }
}

async function loadLogin() {
  state.loginLoading = true;
  renderLogin(); renderPills();
  try { state.login = await api("/api/login-status"); } catch (e) { state.login = { logged_in: false, error: e.message }; }
  state.loginLoading = false;
  render();
}

async function loadDetail(id) {
  if (!id || (state.detailId === id && state.detail) || state.detailLoading) return;
  state.detailLoading = true;
  try {
    state.detail = await api(`/api/run-detail?id=${encodeURIComponent(id)}`);
    state.detailId = id;
  } catch (e) { state.detail = null; toast(e.message); }
  state.detailLoading = false;
  renderResults(); renderPages();
}

async function pollJob() {
  if (!state.job) return;
  try {
    const { job } = await api(`/api/job?since=${state.jobSince}`);
    if (!job) return;
    if (job.id !== state.job.id) { state.jobSince = 0; state.job = { ...job, lines: [] }; }
    state.job = { ...job, lines: (state.job.lines || []).concat(job.lines) };
    state.jobSince = job.total;
    renderPills(); renderLog();
    if (state.job.interactive) renderLoginJob();
    if (state.lastJobState === "running" && job.state !== "running") {
      toast(`${job.title}: ${job.state}`);
      state.runId = null; state.detail = null; state.detailId = null;
      await loadStatus();
      if (job.command === "login") loadLogin();
    }
    state.lastJobState = job.state;
  } catch (e) { /* server may be restarting */ }
}

// ---------- render ----------
function render() {
  renderPills();
  if (!state.status) return;
  renderOverview(); renderResults(); renderPages();
  // Don't rebuild a form while someone is typing in it.
  const typing = (id) => document.getElementById(id).contains(document.activeElement) &&
    /^(INPUT|SELECT|TEXTAREA)$/.test(document.activeElement.tagName);
  if (!typing("tab-run")) renderRun();
  if (!typing("tab-login")) renderLogin();
}

function renderPills() {
  const pill = document.getElementById("job-pill");
  const job = state.job;
  const st = job ? job.state : "idle";
  pill.className = `pill pill-${st === "idle" ? "idle" : st.replace(" ", "-")}`;
  pill.textContent = !job ? "Idle" : st === "running" ? `Running · ${job.title}` : `${job.title} · ${st}`;
  const lp = document.getElementById("login-pill");
  const l = state.login;
  lp.className = `pill ${!l ? "" : l.logged_in ? "pill-ok" : "pill-bad"}`;
  lp.textContent = state.loginLoading ? "Sign-in: checking…" : !l ? "Sign-in: not checked" : l.logged_in ? "Signed in" : "Not signed in";
  lp.style.cursor = "pointer";
  lp.onclick = () => switchTab("login");
}

function renderOverview() {
  const s = state.status, root = document.getElementById("tab-overview");
  const run = latestRun();
  const l = state.login;
  const banners = [];
  if (l && !l.logged_in) banners.push(h("div", { class: "banner" },
    h("div", {}, h("b", {}, "The claude CLI isn’t signed in. "), h("span", { class: "muted" }, "Checks can’t read scans until it is.")),
    h("button", { class: "btn btn-primary", onclick: () => switchTab("login") }, "Fix sign-in")));
  if (run && run.auth_problem) banners.push(h("div", { class: "banner" },
    h("div", {}, h("b", {}, "The last run stopped on a sign-in problem: "), h("span", { class: "muted" }, run.auth_problem)),
    h("button", { class: "btn", onclick: () => switchTab("login") }, "Open Login")));

  const c = (run && run.counts) || {}, sk = (run && run.skipped) || {};
  const checked = run ? run.checked : 0;
  const latestCopy = s.spreadsheets.find((x) => x.kind === "copy");
  const flow = h("div", { class: "card flow" },
    h("div", { class: "flow-step" }, icon(ICONS.scans), h("h3", {}, "Scans"),
      h("p", { class: "lede" }, "Each ledger page is two photos. The Checker reads them itself."),
      h("div", { class: "big" }, s.scans.left + s.scans.right, h("small", {}, "images")),
      h("div", { class: "kv" }, "Left halves", h("b", {}, s.scans.left)),
      h("div", { class: "kv" }, "Right halves", h("b", {}, s.scans.right))),
    h("div", { class: "flow-step" }, icon(ICONS.read), h("h3", {}, "Blind readings"),
      h("p", { class: "lede" }, "Read without seeing the spreadsheet; saved, never paid for twice."),
      h("div", { class: "big" }, s.cache.page, h("small", {}, "pages read")),
      h("div", { class: "kv" }, "Full-resolution readings", h("b", {}, s.cache.strips)),
      h("div", { class: "kv" }, "Adjudications", h("b", {}, s.cache.adj)),
      h("div", { class: "kv" }, "Claude calls so far", h("b", {}, s.calls.total))),
    h("div", { class: "flow-step" }, icon(ICONS.check), h("h3", {}, "Checked"),
      h("p", { class: "lede" }, run ? `Latest run · ${fmtTime(run.time)}` : "No run yet."),
      h("div", { class: "big" }, checked, h("small", {}, "cells checked")),
      bar(colorBar(c), checked),
      h("div", { class: "kv" }, "Skipped (already blue / blank)", h("b", {}, `${sk.blue || 0} / ${sk.blank || 0}`))),
    h("div", { class: "flow-step" }, icon(ICONS.out), h("h3", {}, "Colored copy"),
      h("p", { class: "lede" }, "Only background colors change. The original is never edited."),
      latestCopy ? h("div", {},
        h("div", { class: "kv" }, "Latest", h("b", {}, latestCopy.modified || "")),
        h("p", { class: "mono", style: "word-break:break-all;font-size:.76rem;margin:6px 0 10px" }, latestCopy.id),
        h("div", { class: "actions" },
          h("button", { class: "btn", onclick: () => reveal(latestCopy.path, "open") }, "Open"),
          h("button", { class: "btn btn-ghost", onclick: () => reveal(latestCopy.path, "reveal") }, "Show in Finder")))
        : h("div", { class: "big" }, "—", h("small", {}, "none yet"))));

  const tiles = run ? h("div", { class: "three four" },
    ["red", "orange", "yellow", "blue"].map((col) => h("div", {
      class: `tile ${col}`, style: "cursor:pointer",
      onclick: () => { state.filter.color = col; state.runId = run.id; switchTab("results"); },
    }, h("p", {}, { red: "Wrong or missing", orange: "Rows swapped", yellow: "Needs a look", blue: "Confirmed" }[col]),
      h("div", { class: "big" }, c[col] || 0, h("small", {}, COLOR_LABEL[col]))))) : h("p", { class: "empty" }, "Run a check to see results here.");

  root.replaceChildren(...banners,
    h("div", { class: "card card-pad upload-card" }, h("h2", {}, "Check a spreadsheet"), uploadZone()),
    flow,
    h("div", { class: "section-head" }, h("h2", {}, "Latest run"), h("p", {}, "Click a number to list those cells.")),
    h("div", { class: "grid-2" }, h("div", { class: "card card-pad" }, tiles), needsCard()),
    h("div", { class: "section-head" }, h("h2", {}, "Runs"), h("p", {}, "Every check writes its own copy and report.")),
    runsCard());
}

function needsCard() {
  const s = state.status, run = latestRun(), l = state.login, items = [];
  const need = (cls, sym, title, text, onclick) => h("div", { class: `need ${cls}`, style: onclick ? "cursor:pointer" : null, onclick },
    h("span", { class: "need-icon" }, sym), h("div", {}, h("h4", {}, title), text ? h("p", {}, text) : null));
  if (l && !l.logged_in) items.push(need("error", "!", "Claude CLI not signed in", l.error || "Open the Login tab to sign in.", () => switchTab("login")));
  if (s.api_key_in_env.length) items.push(need("warn", "$", "An API key is set in this environment",
    `${s.api_key_in_env.join(", ")} is removed from Checker runs so your subscription is used, not API billing.`));
  if (run && run.stopped) items.push(need("warn", "…", "Last run stopped early", run.stopped, () => switchTab("run")));
  if (run && (run.counts.red || 0)) items.push(need("error", "≠", `${run.counts.red} cells look wrong or missing`,
    "Suggested corrections are in Results. Values are never changed for you.", () => { state.filter.color = "red"; switchTab("results"); }));
  if (run && run.findings) items.push(need("warn", "↕", `${run.findings} alignment finding(s)`,
    "Shifted, missing, duplicated, reordered or swapped records.", () => switchTab("pages")));
  if (s.calls.last_error) items.push(need("info", "i", `Last failed call: ${s.calls.last_error.image || ""} (${s.calls.last_error.pass})`,
    s.calls.last_error.message));
  return h("div", { class: "card card-pad" },
    h("div", { class: "section-head" }, h("h3", {}, "Needs you"), h("span", { class: "muted" }, `${items.length}`)),
    items.length ? h("div", { class: "needs" }, items) : h("p", { class: "empty" }, "Nothing needs attention right now."));
}

function runsCard() {
  const runs = state.status.runs;
  if (!runs.length) return h("div", { class: "card" }, h("p", { class: "empty" }, "No runs yet. Open Run to start one."));
  return h("div", { class: "card card-pad" }, h("table", { class: "runs" },
    h("thead", {}, h("tr", {}, ["When", "Checked", "Colors", "Red", "Skipped blue / blank", "Source", "Status"].map((t) => h("th", {}, t)))),
    h("tbody", {}, runs.map((r) => h("tr", {
      class: "clickable", onclick: () => { state.runId = r.id; state.detail = null; state.detailId = null; switchTab("results"); },
    },
      h("td", {}, fmtTime(r.time)), h("td", {}, r.checked),
      h("td", {}, bar(colorBar(r.counts), r.checked, "minibar")),
      h("td", {}, r.counts.red || 0), h("td", {}, `${(r.skipped || {}).blue || 0} / ${(r.skipped || {}).blank || 0}`),
      h("td", { class: "muted" }, r.source_name || ""),
      h("td", {}, r.auth_problem ? h("span", { class: "chip error" }, "sign-in problem") :
        r.stopped ? h("span", { class: "chip review" }, "stopped early") : h("span", { class: "chip done" }, "complete")))))));
}

// ---------- results ----------
function cellMatches(c) {
  const f = state.filter;
  if (f.color && c.color !== f.color) return false;
  if (f.column && c.header !== f.column) return false;
  if (f.q) {
    const q = f.q.toLowerCase();
    if (!`${c.cell} ${c.sheet_value} ${c.register_reading} ${c.suggested_correction} ${c.image}`.toLowerCase().includes(q)) return false;
  }
  return true;
}

function renderResults() {
  const root = document.getElementById("tab-results");
  const s = state.status;
  if (!s) return;
  if (!s.runs.length) { root.replaceChildren(h("div", { class: "card" }, h("p", { class: "empty" }, "No runs yet."))); return; }
  if (state.detailId !== state.runId) { root.replaceChildren(h("p", { class: "muted" }, "Loading results…")); loadDetail(state.runId); return; }
  const d = state.detail;
  const cells = d ? d.cells : [];
  const counts = { all: cells.length, red: 0, orange: 0, yellow: 0, blue: 0 };
  for (const c of cells) counts[c.color]++;
  const runSel = h("select", { class: "search", onchange: (e) => { state.runId = e.target.value; state.detail = null; state.detailId = null; renderResults(); } },
    s.runs.map((r) => h("option", { value: r.id, selected: r.id === state.runId ? true : null },
      `${fmtTime(r.time)} · ${r.checked} cells · ${r.counts.red || 0} red`)));
  const seg = h("div", { class: "seg", role: "group" }, [["red", "Red"], ["orange", "Orange"], ["yellow", "Yellow"], ["blue", "Blue"], ["", "All"]].map(([id, label]) =>
    h("button", { class: state.filter.color === id ? "active" : "", onclick: () => { state.filter.color = id; state.filter.limit = 300; renderResults(); } },
      `${label} · ${counts[id || "all"]}`)));
  const columns = [...new Set(cells.map((c) => c.header))];
  const colSel = h("select", { class: "search", onchange: (e) => { state.filter.column = e.target.value; renderResultsBody(); } },
    h("option", { value: "" }, "All columns"), columns.map((c) => h("option", { value: c, selected: c === state.filter.column ? true : null }, c)));
  const search = h("input", { class: "search", type: "search", placeholder: "Find cell, value or scan", value: state.filter.q,
    oninput: (e) => { state.filter.q = e.target.value; state.filter.limit = 300; renderResultsBody(); } });
  const summary = d ? d.summary : {};
  const out = summary.output;
  root.replaceChildren(
    h("div", { class: "section-head" }, h("h2", {}, "Checked cells"),
      h("p", {}, "Click a row to see both readings, the adjudication and the scan crop.")),
    h("div", { class: "toolbar" }, runSel, seg, colSel, search,
      out ? h("div", { class: "actions", style: "margin-left:auto" },
        h("button", { class: "btn", onclick: () => reveal(out, "open") }, "Open colored copy"),
        summary.markdown ? h("button", { class: "btn btn-ghost", onclick: () => reveal(summary.markdown, "open") }, "Open report") : null) : null),
    h("div", { class: "card", id: "results-body" }));
  renderResultsBody();
}

function renderResultsBody() {
  const body = document.getElementById("results-body");
  if (!body || !state.detail) return;
  const rows = state.detail.cells.filter(cellMatches);
  if (!rows.length) { body.replaceChildren(h("p", { class: "empty" }, "No cells match.")); return; }
  const shown = rows.slice(0, state.filter.limit);
  const val = (v) => v ? v : h("span", { class: "blank" }, "blank");
  body.replaceChildren(h("div", { class: "table-wrap" }, h("table", { class: "results" },
    h("thead", {}, h("tr", {}, ["Cell", "Column", "Color", "Sheet value", "Register reading", "Suggested", "Why", "Scan"].map((t) => h("th", {}, t)))),
    h("tbody", {}, shown.map((c) => h("tr", { onclick: () => openCell(c) },
      h("td", { class: "mono" }, c.cell), h("td", {}, c.header + (c.part ? ` (${c.part})` : "")),
      h("td", {}, h("span", { class: `cc ${c.color}` }, COLOR_LABEL[c.color])),
      h("td", { class: "sv" }, val(c.sheet_value)), h("td", { class: "sv" }, val(c.register_reading)),
      h("td", { class: "sv" }, c.suggested_correction || ""),
      h("td", { class: "why" }, REASON_TEXT[c.reason] || c.reason),
      h("td", { class: "mono" }, `${c.image} · ${c.page_row}`)))))),
  ...(rows.length > shown.length ? [h("div", { class: "more" },
    h("button", { class: "btn", onclick: () => { state.filter.limit += 500; renderResultsBody(); } }, `Show more (${rows.length - shown.length} left)`))] : []));
}

function openCell(c) {
  const drawer = document.getElementById("drawer");
  document.getElementById("drawer-title").textContent = `${c.cell} · ${c.header}`;
  const dl = (pairs) => h("dl", { class: "detail-grid" }, pairs.filter(([, v]) => v !== "" && v !== undefined && v !== null)
    .flatMap(([k, v]) => [h("dt", {}, k), h("dd", {}, v)]));
  const crop = c.crop ? h("div", { class: "crop" },
    h("img", { src: `/api/crop?token=${encodeURIComponent(TOKEN)}&path=${encodeURIComponent(c.crop)}`, alt: `Scan crop for ${c.cell}`, loading: "lazy" }),
    h("p", {}, c.crop.includes("_adj_") ? "Adjudication crop: the red bar marks the person’s row." :
      `Full-resolution strip from ${c.image}; this person is page row ${c.page_row}.`)) : null;
  document.getElementById("drawer-body").replaceChildren(...[
    h("div", { class: "actions" }, h("span", { class: `cc ${c.color}` }, COLOR_LABEL[c.color]), h("b", {}, REASON_TEXT[c.reason] || c.reason)),
    c.explanation ? h("div", { class: "explain" }, c.explanation) : null,
    dl([["Sheet value", c.sheet_value || "(blank)"], ["Register reading", c.register_reading],
      ["Suggested correction", c.suggested_correction], ["Legibility", c.legibility],
      ["Page reading (pass 1)", c.pass1_page_reading], ["Full-resolution (pass 2)", c.pass2_fullres_reading],
      ["Adjudication", c.adjudication], ["Scan", `${c.image}, person-row ${c.page_row}${c.printed_page ? `, printed page ${c.printed_page}` : ""}`],
      ["Original fill", c.original_fill], ["Conditional format", c.conditional_formatting], ["Notes", c.notes]]),
    crop,
    h("p", { class: "muted", style: "font-size:.8rem;margin-top:14px" },
      "The Checker never edits values. To fix a cell, change it in the spreadsheet yourself, then run “Re-color from saved readings”.")]
    .filter(Boolean));
  drawer.classList.add("open");
  drawer.setAttribute("aria-hidden", "false");
  document.getElementById("scrim").classList.add("open");
}
function closeDrawer() {
  document.getElementById("drawer").classList.remove("open");
  document.getElementById("drawer").setAttribute("aria-hidden", "true");
  document.getElementById("scrim").classList.remove("open");
}

// ---------- pages ----------
function renderPages() {
  const root = document.getElementById("tab-pages");
  const s = state.status;
  if (!s) return;
  if (!s.runs.length) { root.replaceChildren(h("div", { class: "card" }, h("p", { class: "empty" }, "No runs yet."))); return; }
  if (state.detailId !== state.runId || !state.detail) { root.replaceChildren(h("p", { class: "muted" }, "Loading…")); loadDetail(state.runId); return; }
  const sum = state.detail.summary;
  const pages = sum.pages || [], findings = sum.findings || [], notChecked = sum.not_checked || [];
  root.replaceChildren(
    h("div", { class: "section-head" }, h("h2", {}, "Pages and pairing"),
      h("p", {}, `Run of ${fmtTime(sum.time)}. Pairing by file name is only a guess until page numbers or rows confirm it.`)),
    h("div", { class: "card" }, pages.length ? h("div", { class: "heat-wrap" }, h("table", { class: "results" },
      h("thead", {}, h("tr", {}, ["Left", "Right", "Printed page", "Pairing", "People", "Sheet rows", "Findings"].map((t) => h("th", {}, t)))),
      h("tbody", {}, pages.map((p) => h("tr", { style: "cursor:default" },
        h("td", { class: "mono" }, p.left || "—"), h("td", { class: "mono" }, p.right || "—"), h("td", {}, p.page_numbers),
        h("td", {}, h("span", { class: `chip ${/^confirmed/.test(p.pairing) ? "done" : /^contradicted/.test(p.pairing) ? "error" : "pending"}` }, p.pairing)),
        h("td", {}, p.rows), h("td", {}, p.block), h("td", {}, p.n_findings)))))) : h("p", { class: "empty" }, "No pages in this run.")),
    h("div", { class: "section-head" }, h("h2", {}, `Alignment findings · ${findings.length}`),
      h("p", {}, "Cells on these rows are never BLUE or RED unless the row is confirmed.")),
    h("div", { class: "card card-pad" }, findings.length ? h("div", { class: "needs" }, findings.map((f) =>
      h("div", { class: "need warn" }, h("span", { class: "need-icon" }, "↕"),
        h("div", {}, h("h4", {}, `${f.image} · ${f.type.replace(/_/g, " ")}`), h("p", {}, f.detail))))) :
      h("p", { class: "empty" }, "None: every page matched a run of sheet rows in order.")),
    h("div", { class: "section-head" }, h("h2", {}, "Not checked"), h("p", {}, "")),
    h("div", { class: "card card-pad" }, notChecked.length ? h("ul", { class: "steps" }, notChecked.map((n) => h("li", {}, n))) :
      h("p", { class: "empty" }, "Nothing in the selection was left out.")));
}

// ---------- run ----------
function initForm(s) {
  const copy = s.spreadsheets.find((x) => x.kind === "copy");
  state.form = {
    spreadsheet: copy ? copy.id : "original", sheet: "", header_row: "", images: [],
    fields: s.fields.map((f) => f.id), model: s.defaults.model, effort: s.defaults.effort,
    adjudication_model: s.defaults.adjudication_model, skip_blue: true, skip_blank: true, adjudicate: true,
    check_names: loadCheckNames(),
  };
}

function runParams() {
  const f = state.form, s = state.status;
  return {
    spreadsheet: f.spreadsheet,
    sheet: f.spreadsheet === "original" ? "" : String(f.sheet), header_row: f.spreadsheet === "original" ? "" : String(f.header_row),
    images: pickedInOrder(),
    fields: f.fields.length === s.fields.length ? [] : f.fields,
    model: f.model !== s.defaults.model ? f.model : "", effort: f.effort !== s.defaults.effort ? f.effort : "",
    adjudication_model: f.adjudication_model || "",
    no_adjudicate: !f.adjudicate, include_blue: !f.skip_blue, include_blank: !f.skip_blank,
    skip_names: !f.check_names,
  };
}

// Remembered per browser: whether names are checked (on by default).
function loadCheckNames() {
  try { return localStorage.getItem("checker.checkNames") !== "off"; } catch (e) { return true; }
}
function saveCheckNames(on) {
  try { localStorage.setItem("checker.checkNames", on ? "on" : "off"); } catch (e) { /* not saved */ }
}

function commandLine(cmdId) {
  const p = runParams(), parts = [];
  if (cmdId === "recolor") parts.push("--no-read");
  if (cmdId === "dry_run") parts.push("--dry-run");
  const sheet = state.status.spreadsheets.find((x) => x.id === p.spreadsheet);
  if (sheet && sheet.kind === "copy") parts.push(`--spreadsheet "checker_output/${sheet.id}"`);
  if (sheet && sheet.kind === "upload") parts.push(`--spreadsheet "checker_uploads/${sheet.id.slice(7)}"`);
  if (p.sheet !== "") parts.push(`--sheet ${p.sheet}`);
  if (p.header_row !== "") parts.push(`--header-row ${p.header_row}`);
  if (p.images.length) parts.push(`--images ${p.images.join(",")}`);
  if (p.fields.length) parts.push(`--fields ${p.fields.join(",")}`);
  if (p.model) parts.push(`--model ${p.model}`);
  if (p.effort) parts.push(`--effort ${p.effort}`);
  if (p.adjudication_model) parts.push(`--adjudication-model ${p.adjudication_model}`);
  if (p.no_adjudicate) parts.push("--no-adjudicate");
  if (p.include_blue) parts.push("--include-blue");
  if (p.include_blank) parts.push("--include-blank");
  if (p.skip_names) parts.push("--skip-names");
  return parts.join(" ");
}

function pickedInOrder() {
  const files = (state.status && state.status.scans.files) || [];
  const sel = new Set(state.form.images);
  return files.filter((x) => sel.has(x.name)).map((x) => x.name);   // page order, never pick order
}

function stepHead(n, title, extra) {
  return h("div", { class: "step-head" }, h("span", { class: "step-num" }, n), h("h2", {}, title), extra || null);
}

function renderRun() {
  const root = document.getElementById("tab-run");
  const s = state.status;
  if (!s || !state.form) return;
  const cmd = s.commands.find((c) => c.id === state.command) || s.commands[0];
  const f = state.form;

  const cmdline = h("div", { class: "cmdline" });
  const update = () => {
    cmdline.replaceChildren("$ ", h("b", {}, "./run_checker.sh"), " ", commandLine(cmd.id));
    updateRunSummary();
  };
  const select = (name, label, options, hint) => h("label", { class: "field" }, label,
    h("select", { onchange: (e) => { f[name] = e.target.value; update(); } },
      options.map(([v, t]) => h("option", { value: v, selected: f[name] === v ? true : null }, t))),
    hint ? h("span", { class: "hint" }, hint) : null);
  const check = (name, title, text) => h("label", { class: "check" },
    h("input", { type: "checkbox", checked: f[name] ? true : null, onchange: (e) => { f[name] = e.target.checked; update(); } }),
    h("span", {}, h("b", {}, title), " ", h("span", { class: "muted" }, text)));
  // Name has its own switch on the Run card (it changes what is colored, not what is read).
  const fieldBoxes = h("div", { class: "fields-pick" }, s.fields.filter((fd) => fd.id !== "name").map((fd) => h("label", { class: "check" },
    h("input", { type: "checkbox", checked: f.fields.includes(fd.id) ? true : null, onchange: (e) => {
      f.fields = e.target.checked ? [...f.fields, fd.id] : f.fields.filter((x) => x !== fd.id); update();
    } }), h("span", {}, fd.label, " ", h("span", { class: "badge badge-half" }, fd.half === "left" ? "L" : "R")))));

  // 1. spreadsheet
  const sheetCard = h("div", { class: "card card-pad form" },
    stepHead("1", "Spreadsheet"),
    uploadZone(),
    h("label", { class: "field" }, "Spreadsheet to check",
      h("select", { onchange: (e) => { f.spreadsheet = e.target.value; selectSpreadsheet(f.spreadsheet); } },
        sheetGroups(s.spreadsheets, f.spreadsheet)),
      h("span", { class: "hint" }, "Add your own above, or pick the latest checked copy to continue where you left off: its blue cells are skipped.")),
    sheetPreview(update));

  // 3. run
  const modes = h("div", { class: "seg mode-seg", role: "radiogroup", "aria-label": "What Run does" },
    s.commands.map((c) => h("button", {
      class: c.id === cmd.id ? "active" : "", role: "radio", "aria-checked": c.id === cmd.id ? "true" : "false",
      onclick: () => { state.command = c.id; renderRun(); },
    }, c.title)));
  const more = h("details", { class: "more-opts", open: state.moreOpen ? true : null,
    ontoggle: (e) => { state.moreOpen = e.target.open; } },
  h("summary", {}, "More options"),
  h("div", { class: "form" },
    h("div", { class: "field" }, h("span", { class: "hint", style: "font-weight:600;color:var(--muted)" }, "What Run does"), modes,
      h("span", { class: "hint" }, cmd.what)),
    h("div", { class: "form-row" },
      select("model", "Model", s.models.map((m) => [m, m]), "Opus 5.5 recommended."),
      select("effort", "Effort", s.efforts.map((e) => [e, e])),
      select("adjudication_model", "Adjudication model", [["", "same as model"], ...s.models.map((m) => [m, m])])),
    h("div", { class: "field" }, h("span", { class: "hint", style: "font-weight:600;color:var(--muted)" }, "Fields"), fieldBoxes),
    check("skip_blue", "Skip cells that are already blue.", "Confirmed earlier (by the Checker or by you); they keep their color."),
    check("skip_blank", "Skip blank cells.", "Untick to also flag values missing from the sheet."),
    cmd.id === "check" ? check("adjudicate", "Adjudicate probable errors.", "A marked full-resolution crop decides RED; without it they stay YELLOW.") : null,
    h("div", {}, h("span", { class: "hint" }, "The same run from the terminal:"), cmdline)));
  const nameText = () => f.check_names
    ? "On: the Name column is checked and colored."
    : "Off: names are still read to find the rows, but the Name column isn’t checked or colored (it keeps its colors).";
  const nameNote = h("span", { class: "muted" }, nameText());
  const nameSwitch = h("label", { class: "check name-switch" },
    h("input", { type: "checkbox", role: "switch", checked: f.check_names ? true : null, onchange: (e) => {
      f.check_names = e.target.checked; saveCheckNames(f.check_names); nameNote.textContent = nameText(); update();
    } }),
    h("span", {}, h("b", {}, "Check names"), " ", nameNote));
  const runCard = h("div", { class: "card card-pad form" },
    stepHead("3", "Run"),
    nameSwitch,
    h("div", { id: "run-summary" }),
    h("div", { class: "actions", id: "run-actions" }),
    more);

  const logCard = h("div", { class: "card log-card" },
    h("div", { class: "log-head" }, h("div", {}, h("b", {}, "Output"), " ", h("span", { class: "mono", id: "log-argv" })),
      h("span", { id: "log-state" })),
    h("pre", { class: "log", id: "log", "aria-live": "polite" }));
  const oldGrid = document.getElementById("scan-grid");
  const gridScroll = oldGrid ? oldGrid.scrollTop : 0;
  root.replaceChildren(h("div", { class: "run-flow" }, sheetCard, scanPicker(), runCard, logCard));
  const newGrid = document.getElementById("scan-grid");
  if (newGrid) newGrid.scrollTop = gridScroll;     // a background refresh mustn't lose your place in the list
  update();
  if (!state.inspect[f.spreadsheet] && state.inspecting !== f.spreadsheet) selectSpreadsheet(f.spreadsheet, false);
  renderLog(true);
}

// ---------- picking scans ----------
function scanPicker() {
  const s = state.status, f = state.form, files = s.scans.files;
  const sel = () => new Set(f.images);
  const finder = h("input", { type: "file", multiple: true, class: "visually-hidden",
    accept: "image/*,.jpg,.jpeg,.png,.tif,.tiff", onchange: (e) => { pickFromFinder([...e.target.files]); e.target.value = ""; } });
  const from = h("input", { type: "number", min: "0", placeholder: "from", "aria-label": "From scan number" });
  const to = h("input", { type: "number", min: "0", placeholder: "to", "aria-label": "To scan number" });
  const setPicked = (names) => { f.images = [...new Set(names)]; refreshPicker(); };
  const grid = h("div", { class: "scan-grid", id: "scan-grid", role: "group", "aria-label": "Scans" },
    files.map((x, i) => h("button", {
      type: "button", class: "scan", "data-name": x.name, "data-i": String(i),
      "aria-label": `${x.name}, ${x.side} half${x.read ? ", read before" : ""}`,
      title: `${x.side === "left" ? "Left" : "Right"} half${x.partner ? ` · same page as ${x.partner}` : " · no other half found"}${x.read ? " · read before" : ""}`,
      onclick: (e) => pickClick(i, e.shiftKey),
    }, h("span", { class: "scan-name" }, x.name),
      h("span", { class: `badge badge-half` }, x.side === "left" ? "L" : "R"),
      x.read ? h("span", { class: "scan-read", title: "Read before: no new Claude call needed" }) : null)));
  const card = h("div", { class: "card card-pad form" },
    stepHead("2", "Scans", h("span", { class: "muted step-extra", id: "pick-count" })),
    s.scans.warning ? h("div", { class: "err-box" }, h("b", {}, "Scan folders need attention: "), s.scans.warning) : null,
    s.scans.note ? h("div", { class: "warn-box" }, s.scans.note) : null,
    h("p", { class: "hint", style: "margin:0" },
      "Click scans to pick them; ", h("b", {}, "shift-click"), " picks every scan between that one and the last you clicked. ",
      "They are always checked in page order (by file number), and only the ones you pick: nothing in between is read unless you pick it.",
      s.scans.by_number ? " Even numbers are left pages, odd numbers right pages (90.jpg + 91.jpg is one page)." : ""),
    h("div", { class: "pick-tools" },
      h("button", { class: "btn btn-small", onclick: () => finder.click() }, "Choose in Finder…"), finder,
      h("button", { class: "btn btn-small btn-ghost", onclick: () => setPicked(files.map((x) => x.name)) }, "All"),
      h("button", { class: "btn btn-small btn-ghost", onclick: () => setPicked(files.filter((x) => !x.read).map((x) => x.name)) }, "Not read yet"),
      h("button", { class: "btn btn-small btn-ghost", onclick: () => setPicked([]) }, "Clear"),
      h("span", { class: "range-pick" }, "Numbers", from, "–", to,
        h("button", { class: "btn btn-small btn-ghost", onclick: () => {
          const lo = Number(from.value), hi = Number(to.value || from.value);
          if (!from.value) { toast("Type the first scan number"); return; }
          const add = files.filter((x) => x.number !== null && x.number >= Math.min(lo, hi) && x.number <= Math.max(lo, hi)).map((x) => x.name);
          if (!add.length) { toast("No scans have numbers in that range"); return; }
          setPicked([...f.images, ...add]);
        } }, "Add"))),
    files.length ? grid : h("p", { class: "empty" }, "No scans found in the scan folders."),
    h("div", { class: "legend hint" },
      h("span", {}, h("span", { class: "badge badge-half" }, "L"), " left half (Name, Age, Race, Birthplace…)"),
      h("span", {}, h("span", { class: "badge badge-half" }, "R"), " right half (Conviction, Offence, Parish…)"),
      h("span", {}, h("span", { class: "scan-read" }), " read before"),
      h("span", {}, h("span", { class: "scan-swatch partner" }), " other half of a picked page, read too")));
  requestAnimationFrame(refreshPicker);
  return card;
}

function pickClick(i, shift) {
  const f = state.form, files = state.status.scans.files, name = files[i].name;
  const picked = new Set(f.images);
  if (shift && state.lastPick !== null && state.lastPick !== i) {
    const on = !picked.has(name) || picked.has(files[state.lastPick].name);
    const [a, b] = [Math.min(i, state.lastPick), Math.max(i, state.lastPick)];
    for (let k = a; k <= b; k++) on ? picked.add(files[k].name) : picked.delete(files[k].name);
  } else if (picked.has(name)) picked.delete(name);
  else picked.add(name);
  state.lastPick = i;
  f.images = [...picked];
  refreshPicker();
}

function pickFromFinder(chosen) {
  const files = state.status.scans.files, known = new Set(files.map((x) => x.name));
  const names = chosen.map((x) => x.name);
  const ok = names.filter((n) => known.has(n)), missing = names.filter((n) => !known.has(n));
  state.form.images = [...new Set([...state.form.images, ...ok])];
  refreshPicker();
  if (missing.length) {
    const fol = state.status.scans.folders;
    toast(`Not in the scan folders, so skipped: ${missing.slice(0, 4).join(", ")}${missing.length > 4 ? ` and ${missing.length - 4} more` : ""}. Scans are read from ${fol.right}${fol.left !== fol.right ? ` and ${fol.left}` : ""}.`);
  } else if (ok.length) toast(`Picked ${ok.length} scan${ok.length === 1 ? "" : "s"}`);
}

function refreshPicker() {
  const grid = document.getElementById("scan-grid");
  const picked = new Set(state.form.images);
  const files = state.status.scans.files;
  const partners = new Set(files.filter((x) => picked.has(x.name) && x.partner && !picked.has(x.partner)).map((x) => x.partner));
  if (grid) grid.querySelectorAll(".scan").forEach((b) => {
    const n = b.dataset.name;
    b.classList.toggle("picked", picked.has(n));
    b.classList.toggle("partner", partners.has(n));
    b.setAttribute("aria-pressed", picked.has(n) ? "true" : "false");
  });
  const count = document.getElementById("pick-count");
  if (count) count.textContent = picked.size ? `${picked.size} of ${files.length} picked` : `${files.length} scans`;
  updateRunSummary();
  const cmdline = document.querySelector("#tab-run .cmdline");
  if (cmdline) cmdline.replaceChildren("$ ", h("b", {}, "./run_checker.sh"), " ", commandLine(state.command));
}

function updateRunSummary() {
  const box = document.getElementById("run-summary"), actions = document.getElementById("run-actions");
  if (!box || !actions) return;
  const s = state.status, files = s.scans.files;
  const cmd = s.commands.find((c) => c.id === state.command) || s.commands[0];
  const order = pickedInOrder();
  const running = state.job && state.job.state === "running";
  const blocked = s.scans.warning && cmd.id !== "dry_run";
  const sheet = s.spreadsheets.find((x) => x.id === state.form.spreadsheet);
  const kids = [];
  if (!order.length) {
    kids.push(h("p", { class: "muted" }, "Pick at least one scan above, then press Run."));
  } else {
    const idx = order.map((n) => files.findIndex((x) => x.name === n));
    const gap = idx[idx.length - 1] - idx[0] + 1 - idx.length;
    const show = order.length > 8 ? [...order.slice(0, 4), "…", ...order.slice(-3)] : order;
    kids.push(h("p", {}, h("b", {}, `${order.length} scan${order.length === 1 ? "" : "s"}`), " will be checked in this order against ",
      h("b", {}, sheet ? sheet.label.replace(/^(Original|Added|Checked copy): /, "") : "the spreadsheet"), ":"),
    h("div", { class: "order-line mono" }, show.map((n, i) => h("span", { class: n === "…" ? "muted" : "chip" }, n))));
    if (gap > 0) kids.push(h("p", { class: "hint" },
      `The ${gap} scan${gap === 1 ? "" : "s"} between ${order[0]} and ${order[order.length - 1]} that you didn’t pick won’t be checked. Shift-click to pick a whole stretch.`));
    const unread = order.filter((n) => !(files.find((x) => x.name === n) || {}).read).length;
    if (cmd.uses_claude) kids.push(h("p", { class: "hint" }, unread
      ? `${unread} of them haven’t been read yet and will use your Claude subscription (each scan takes a few calls).`
      : "All of them have been read before, so few or no new Claude calls are needed."));
  }
  if (blocked) kids.push(h("div", { class: "err-box" }, "Run is blocked until the scan folders are fixed (see step 2). A dry run still works."));
  box.replaceChildren(...kids);
  actions.replaceChildren(
    h("button", { class: "btn btn-primary btn-big", disabled: (running || !order.length || blocked) ? true : null,
      onclick: () => runCommand(cmd) },
    running ? "A command is running…" : cmd.id === "check" ? "Run check" : cmd.id === "recolor" ? "Re-color" : "Dry run"),
    ...(running ? [h("button", { class: "btn btn-danger", onclick: stopCommand }, "Stop (like Ctrl+C)")] : []),
    h("span", { class: `badge ${cmd.uses_claude ? "badge-claude" : "badge-free"}` },
      cmd.uses_claude ? "Uses your Claude subscription for scans not read yet" : "Free: saved readings only"));
}

// ---------- adding a spreadsheet ----------
function sheetGroups(list, selected) {
  const opt = (x) => h("option", { value: x.id, selected: x.id === selected ? true : null },
    `${x.label.replace(/^(Original|Added|Checked copy): /, "")}${x.modified ? ` · ${x.modified}` : ""}`);
  const group = (label, kind) => {
    const items = list.filter((x) => x.kind === kind);
    return items.length ? h("optgroup", { label }, items.map(opt)) : null;
  };
  return [group("Original (from the config)", "original"), group("Added on this page", "upload"),
    group("Checked copies (colors carried forward)", "copy")].filter(Boolean);
}

function uploadZone() {
  const picker = h("input", { type: "file", accept: ".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    class: "visually-hidden", onchange: (e) => { if (e.target.files[0]) uploadFile(e.target.files[0]); e.target.value = ""; } });
  const zone = h("div", {
    class: `drop ${state.uploading ? "busy" : ""}`, tabindex: "0", role: "button",
    "aria-label": "Add an Excel spreadsheet to check",
    onclick: () => { if (!state.uploading) picker.click(); },
    onkeydown: (e) => { if ((e.key === "Enter" || e.key === " ") && !state.uploading) { e.preventDefault(); picker.click(); } },
    ondragover: (e) => { e.preventDefault(); zone.classList.add("over"); },
    ondragleave: () => zone.classList.remove("over"),
    ondrop: (e) => {
      e.preventDefault(); zone.classList.remove("over");
      const file = e.dataTransfer.files && e.dataTransfer.files[0];
      if (file && !state.uploading) uploadFile(file);
    },
  }, picker,
  h("span", { class: "drop-icon", html: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 16v3a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-3"/></svg>' }),
  h("div", {},
    h("b", {}, state.uploading ? `Adding ${state.uploading}…` : "Drop an Excel file here, or click to choose one"),
    h("p", { class: "hint" }, "An .xlsx with a header row (Name, Age, Race, Crime, Parish, …). It’s stored unchanged; the Checker colors a copy.")));
  return zone;
}

async function uploadFile(file) {
  if (!/\.xlsx$/i.test(file.name)) {
    toast("Only .xlsx files can be checked. In Excel: File > Save As > Excel Workbook (.xlsx).");
    return;
  }
  state.uploading = file.name;
  render();
  try {
    const res = await fetch("/api/upload", {
      method: "POST", body: file,
      headers: { "X-Token": TOKEN, "X-Filename": encodeURIComponent(file.name), "Content-Type": "application/octet-stream" },
    });
    let body = {};
    try { body = await res.json(); } catch (_) { /* empty */ }
    if (!res.ok) throw new Error(body.error || `Upload failed (${res.status})`);
    state.inspect[body.id] = body.inspect;
    state.form.spreadsheet = body.id;
    applyInspection(body.inspect);
    state.uploading = null;
    toast(`Added ${body.inspect.name}`);
    await loadStatus();
    switchTab("run");
  } catch (e) {
    state.uploading = null;
    toast(e.message);
    render();
  }
}

function applyInspection(info) {
  const f = state.form;
  if (!info || info.best === null || info.best === undefined) { f.sheet = ""; f.header_row = ""; return; }
  const sh = info.sheets[info.best];
  f.sheet = sh.index; f.header_row = sh.header_row;
}

async function selectSpreadsheet(id, rerender = true) {
  const f = state.form;
  if (state.inspect[id]) { applyInspection(state.inspect[id]); if (rerender) renderRun(); return; }
  state.inspecting = id;
  if (rerender) renderRun();
  try { state.inspect[id] = await api(`/api/inspect?id=${encodeURIComponent(id)}`); }
  catch (e) { state.inspect[id] = { error: e.message, sheets: [] }; }
  if (state.inspecting === id) state.inspecting = null;
  if (f.spreadsheet === id) applyInspection(state.inspect[id]);
  renderRun();
}

function sheetPreview(update) {
  const f = state.form, id = f.spreadsheet, info = state.inspect[id];
  if (!info) return h("div", { class: "sheet-preview muted" }, state.inspecting === id ? "Looking at the spreadsheet…" : "");
  if (info.error) return h("div", { class: "err-box" }, info.error);
  if (!info.sheets.length) return info.note ? h("div", { class: "sheet-preview muted" }, info.note) : null;
  const sh = info.sheets.find((x) => x.index === Number(f.sheet)) || info.sheets[info.best];
  const choose = info.sheets.length > 1 ? h("label", { class: "field" }, "Worksheet",
    h("select", { onchange: (e) => {
      const pick = info.sheets[Number(e.target.value)];
      f.sheet = pick.index; f.header_row = pick.header_row; renderRun();
    } }, info.sheets.map((x) => h("option", { value: x.index, selected: x.index === sh.index ? true : null },
      `${x.name} · ${x.found.length} of 10 columns`)))) : null;
  const headerRow = h("label", { class: "field" }, "Header row",
    h("input", { type: "number", min: "1", max: "50", value: f.header_row, disabled: id === "original" ? true : null,
      oninput: (e) => { f.header_row = e.target.value; update(); } }));
  const noName = !sh.found.some((x) => x.field === "name");
  return h("div", { class: "sheet-preview" },
    h("div", { class: "form-row two" }, choose || h("div", { class: "field" },
      h("span", { class: "hint", style: "font-weight:600;color:var(--muted)" }, "Worksheet"),
      h("b", {}, sh.name)), headerRow),
    h("p", { class: "hint" }, `About ${sh.rows.toLocaleString()} rows below the header. `,
      id === "original" ? "Set in the Checker config." : `Header row found automatically (row ${sh.header_row}).`),
    h("div", { class: "col-chips" },
      sh.found.map((x) => h("span", { class: "chip ok", title: `Column “${x.header}”` }, h("b", {}, x.label), ` ← ${x.header}`)),
      sh.missing.map((x) => h("span", { class: "chip miss", title: "No matching column: not checked" }, x.label))),
    sh.missing.length ? h("p", { class: "hint" }, "Grey fields have no matching column and won’t be checked. ",
      "Rename a header (e.g. “Race”, “Crime”, “Birthplace”) if a column wasn’t recognised.") : null,
    !sh.found.length ? h("div", { class: "err-box" }, `No register columns were recognised in “${sh.name}”. Headers seen: `,
      sh.headers.slice(0, 20).join(", ") || "none", ".") :
      noName ? h("div", { class: "warn-box" }, "No Name column was found, so rows can only be matched by the other fields. Results will mostly be yellow.") : null,
    h("p", { class: "hint" }, "The spreadsheet is compared with the register scans already set up for the Checker (",
      `${state.status.scans.left + state.status.scans.right} images). It should be a transcription of those pages.`));
}

function lineClass(line) {
  const t = line.trim();
  if (/^(STOPPED|LOGIN PROBLEM|Verification|Traceback|ERROR)/.test(t) || /^ *! /.test(line)) return "l-err";
  if (/^(Result:|Colored |Annotated copy|Report:)/.test(t)) return "l-ok";
  if (/(usage limit|Note:|Interrupted|Run stopped|DRY RUN|Skipped)/.test(line)) return "l-warn";
  if (/^\[\d+\/\d+\]/.test(t)) return "l-head";
  if (/^  /.test(line)) return "l-dim";
  return "";
}

function renderLog(full = false, id = "log") {
  const log = document.getElementById(id);
  if (!log) return;
  const job = state.job;
  const argv = document.getElementById(`${id}-argv`), st = document.getElementById(`${id}-state`);
  if (argv) argv.textContent = job ? job.argv : "";
  if (st) { st.className = `pill pill-${job ? job.state.replace(" ", "-") : "idle"}`; st.textContent = job ? `${job.state} · ${job.elapsed}s` : "nothing run yet"; }
  if (!job) { log.replaceChildren(h("span", { class: "l-dim" }, "Pick a command and press Run. Its output appears here, live.")); return; }
  const stick = log.scrollTop + log.clientHeight >= log.scrollHeight - 30;
  log.querySelectorAll(".l-partial").forEach((n) => n.remove());
  const have = full ? 0 : log.childElementCount;
  if (full) log.replaceChildren();
  for (const line of job.lines.slice(have)) log.append(h("div", { class: lineClass(line) }, line || " "));
  if (job.partial) log.append(h("div", { class: "l-partial" }, job.partial));
  if (stick || full) log.scrollTop = log.scrollHeight;
}

async function runCommand(cmd) {
  const p = runParams();
  if (cmd.id === "check" && state.login && !state.login.logged_in) {
    const ok = await confirmDialog("The claude CLI isn’t signed in", [
      h("p", {}, "The check would stop at the first scan. Sign in on the Login tab first, or run anyway to see the error."),
    ], "Run anyway");
    if (!ok) { switchTab("login"); return; }
  }
  if (cmd.id === "check" && p.images.length === state.status.scans.files.length) {
    const ok = await confirmDialog("Check every scan?", [
      h("p", {}, "No scans are selected, so this checks the whole register. Scans read before are reused; the rest use your Claude subscription (several usage-limit resets for the full register). It stops cleanly at a limit and resumes next time."),
      h("p", { class: "muted" }, "Tip: try a few pages first: click a few scans instead of All."),
    ], "Check everything");
    if (!ok) return;
  }
  try {
    const { job } = await api("/api/run", { method: "POST", body: JSON.stringify({ command: cmd.id, params: p }) });
    state.job = { ...job, lines: [] };
    state.jobSince = 0;
    state.lastJobState = "running";
    renderRun(); renderPills();
  } catch (e) { toast(e.message); }
}

async function stopCommand() {
  try { await api("/api/stop", { method: "POST", body: "{}" }); toast("Stopping…"); } catch (e) { toast(e.message); }
}

async function reveal(path, how) {
  try { await api("/api/reveal", { method: "POST", body: JSON.stringify({ path, how }) }); } catch (e) { toast(e.message); }
}

// ---------- login ----------
function renderLogin() {
  const root = document.getElementById("tab-login");
  const s = state.status;
  if (!s) return;
  const l = state.login;
  const cls = state.loginLoading || !l ? "unknown" : l.logged_in ? "ok" : "bad";
  const headline = state.loginLoading ? "Checking…" : !l ? "Not checked yet" : l.logged_in ? "Signed in" : "Not signed in";
  const sub = !l ? "Press “Check sign-in”." : l.logged_in
    ? [l.email, l.auth_method, l.subscription].filter(Boolean).join(" · ") || "The claude CLI has a sign-in."
    : (l.error || "The claude CLI has no valid sign-in, so checks can’t read scans.");
  const running = state.job && state.job.state === "running";
  const loginRunning = running && state.job.command === "login";
  const t = state.loginTest;

  const statusCard = h("div", { class: "card card-pad" },
    h("div", { class: "login-head" },
      h("span", { class: `login-badge ${cls}`, html: `<svg viewBox="0 0 24 24">${ICONS[cls === "unknown" ? "unknown" : cls]}</svg>` }),
      h("div", {}, h("h2", {}, headline), h("p", { class: "muted" }, sub))),
    l ? h("dl", { class: "detail-grid" },
      h("dt", {}, "claude command"), h("dd", { class: "mono" }, l.cli_path || "not found"),
      h("dt", {}, "Version"), h("dd", {}, l.version || "—"),
      h("dt", {}, "Sign-in method"), h("dd", {}, l.auth_method || "—"),
      h("dt", {}, "Checked at"), h("dd", {}, l.checked || "—")) : null,
    s.api_key_in_env.length ? h("div", { class: "warn-box" }, h("b", {}, `${s.api_key_in_env.join(", ")} is set. `),
      "Checks started from this page remove it, so the CLI uses your subscription sign-in instead of API billing. The test below does the same.") : null,
    h("div", { class: "actions", style: "margin-top:16px" },
      h("button", { class: "btn btn-primary", disabled: state.loginLoading ? true : null, onclick: loadLogin }, "Check sign-in"),
      h("button", { class: "btn", disabled: state.loginTesting || running ? true : null, onclick: testLogin },
        state.loginTesting ? "Testing…" : "Test with a tiny call"),
      h("span", { class: "badge badge-claude" }, "The test uses a tiny bit of usage")),
    t ? h("div", { class: t.ok ? "ok-box" : "err-box" }, h("b", {}, t.ok ? `Working (${t.model}, ${t.seconds}s). ` : `Test failed (${t.model || ""}). `), t.message) : null);

  const fixCard = h("div", { class: "card card-pad" },
    h("h3", {}, "Sign in or fix the sign-in"),
    h("ol", { class: "steps" },
      h("li", {}, "Press “Sign in here”. The CLI prints a link and usually opens your browser."),
      h("li", {}, "Sign in with your Claude account (the subscription, not the Console)."),
      h("li", {}, "If the CLI asks for a code, paste it in the box below and press Send."),
      h("li", {}, "Press “Check sign-in”, then “Test with a tiny call”.")),
    h("div", { class: "actions", style: "margin-top:14px" },
      h("button", { class: "btn btn-primary", disabled: running ? true : null, onclick: startLogin },
        loginRunning ? "Waiting for sign-in…" : "Sign in here"),
      loginRunning ? h("button", { class: "btn btn-danger", onclick: stopCommand }, "Cancel") : null,
      h("button", { class: "btn", onclick: openTerminalLogin }, "Open Terminal to sign in")),
    h("p", { class: "muted", style: "font-size:.84rem;margin-top:10px" },
      "If signing in here doesn’t work (some sign-in screens need a real terminal), use “Open Terminal to sign in”, or run this yourself:"),
    h("div", { class: "copyable", style: "margin-top:6px" }, h("div", { class: "cmdline" }, "claude auth login"),
      h("button", { class: "btn btn-ghost", onclick: () => copyText("claude auth login") }, "Copy")),
    h("div", { class: "card log-card", style: loginRunning || (state.job && state.job.command === "login") ? "" : "display:none" },
      h("div", { class: "log-head" }, h("b", {}, "Sign-in output"), h("span", { id: "loginlog-state" })),
      h("pre", { class: "log", id: "loginlog", style: "height:220px" })),
    loginRunning ? h("div", { class: "input-row" },
      h("input", { id: "login-input", type: "text", placeholder: "Paste a code here if the sign-in asks for one", autocomplete: "off" }),
      h("button", { class: "btn", onclick: sendLoginInput }, "Send")) : null);

  const helpCard = h("div", { class: "card card-pad" },
    h("h3", {}, "Common problems"),
    h("table", { class: "status-table" }, h("tbody", {},
      [["“OAuth session expired”", "The saved sign-in ran out. Sign in again."],
        ["“Not logged in”", "No sign-in yet on this Mac user account. Sign in."],
        ["“session limit · resets …”", "Your subscription’s usage limit. Wait until the reset time; the Checker resumes where it stopped."],
        ["Test fails only for one model", "Your plan may not include that model. Pick another model on the Run tab."],
        ["Signed in, but runs bill the API", "An ANTHROPIC_API_KEY in the environment takes priority. Runs from this page remove it automatically."]]
        .map(([a, b]) => h("tr", {}, h("td", {}, h("b", {}, a)), h("td", { class: "muted" }, b))))));

  root.replaceChildren(h("div", { class: "section-head" }, h("h2", {}, "Claude CLI sign-in"),
    h("p", {}, "The Checker reads scans through the claude command with your subscription sign-in.")),
  h("div", { class: "grid-2" }, h("div", { style: "display:grid;gap:18px;align-content:start" }, statusCard, helpCard), fixCard));
  renderLoginJob();
}

function renderLoginJob() {
  if (state.job && state.job.command === "login") renderLog(false, "loginlog");
}

async function testLogin() {
  const ok = await confirmDialog("Send one tiny test message?", [
    h("p", {}, `This asks ${(state.form && state.form.model) || "the model"} to reply “OK”. It uses a very small amount of your subscription usage and confirms that sign-in, plan and model all work.`)], "Send test");
  if (!ok) return;
  state.loginTesting = true; renderLogin();
  try { state.loginTest = await api("/api/login-test", { method: "POST", body: JSON.stringify({ model: state.form ? state.form.model : "" }) }); }
  catch (e) { state.loginTest = { ok: false, message: e.message }; }
  state.loginTesting = false;
  renderLogin();
}

async function startLogin() {
  try {
    const { job } = await api("/api/run", { method: "POST", body: JSON.stringify({ command: "login", params: {} }) });
    state.job = { ...job, lines: [] };
    state.jobSince = 0; state.lastJobState = "running";
    renderLogin(); renderPills();
  } catch (e) { toast(e.message); }
}

async function sendLoginInput() {
  const el = document.getElementById("login-input");
  if (!el || !el.value.trim()) return;
  try { await api("/api/input", { method: "POST", body: JSON.stringify({ text: el.value.trim() }) }); el.value = ""; toast("Sent"); }
  catch (e) { toast(e.message); }
}

async function openTerminalLogin() {
  try { await api("/api/open-terminal-login", { method: "POST", body: "{}" }); toast("Terminal opened. Sign in there, then press Check sign-in."); }
  catch (e) { toast(e.message); }
}

function copyText(text) {
  navigator.clipboard.writeText(text).then(() => toast("Copied"), () => toast(text));
}

// ---------- guide ----------
function renderGuide() {
  const step = (n, title, text) => h("div", { class: "card guide-step" }, h("div", { class: "n" }, n), h("h3", {}, title), h("p", {}, text));
  const row = (cc, text) => h("tr", {}, h("td", {}, h("span", { class: `cc ${cc}` }, COLOR_LABEL[cc])), h("td", { class: "muted" }, text));
  document.getElementById("tab-guide").replaceChildren(h("div", { class: "guide" },
    h("div", { class: "section-head" }, h("h2", {}, "How the Checker works"),
      h("p", {}, "Same commands as ./run_checker.sh. This page shows and runs them. Details: CHECKER.md.")),
    h("div", { class: "guide-steps" },
      step(1, "Read blind", "Each scan is read twice without the spreadsheet: the whole page, then full-resolution strips. Readings are saved."),
      step(2, "Find each page", "Each page’s people are located in the sheet by content, never by the File Name column. Shifted, missing, duplicated and reordered rows are reported; two rows swapped with each other turn orange."),
      step(3, "Decide each cell", "Blue and blank cells are skipped. A probable error is shown to Claude again as a marked crop, without saying which reading is the sheet’s."),
      step(4, "Color a copy", "Only background colors change, in a new copy. Every value and formula is compared before the copy is kept.")),
    h("div", { class: "card card-pad" }, h("h3", { style: "margin-bottom:8px" }, "What the colors mean"),
      h("table", { class: "status-table" }, h("tbody", {},
        row("blue", "Strong evidence the value is right: two independent readings agree with it, clearly, on a confirmed row. Skipped on later runs."),
        row("yellow", "Needs a person: hard handwriting, readings that disagree, an uncertain row, or a difference that wasn’t confirmed."),
        row("red", "Clear evidence the value is wrong or missing. The suggested correction is in Results; the sheet is never changed for you."),
        row("orange", "Two rows are swapped: each holds the person who belongs on the other. The value is confirmed like blue, just on the wrong row; exchanging the rows makes it right."))),
      h("p", { class: "muted", style: "margin-top:12px;font-size:.88rem" },
        "Conventions that are not errors: written-out ditto marks, left-out repeat-offence counters like (2nd), “&” for “and”, “Surname, Given” order, number and date formats.")),
    h("div", { class: "card card-pad" }, h("h3", { style: "margin-bottom:8px" }, "A good routine"),
      h("ol", { class: "steps" },
        h("li", {}, "Check a few pages first (“Only these scans”), and look at the reds and yellows."),
        h("li", {}, "Fix values in your spreadsheet where you agree. Color a cell blue yourself once you’ve verified it."),
        h("li", {}, "Run again on the latest checked copy: blue cells and blank cells are skipped, saved readings are reused."),
        h("li", {}, "Model: Claude Opus 5.5 balances accuracy and usage. Compare Sonnet 5.5 on a sample before switching.")))));
}

// ---------- tabs, theme, boot ----------
const TABS = ["overview", "results", "pages", "run", "login", "guide"];
function switchTab(tab) {
  state.tab = tab;
  try { history.replaceState(null, "", `#${tab}`); } catch (_) { /* ignore */ }
  document.querySelectorAll(".tabs button").forEach((b) => b.classList.toggle("active", b.dataset.tab === tab));
  document.querySelectorAll(".tab").forEach((t) => t.classList.toggle("active", t.id === `tab-${tab}`));
  if (!state.status) return;
  if (tab === "run") renderRun();
  if (tab === "results") renderResults();
  if (tab === "pages") renderPages();
  if (tab === "login") renderLogin();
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
  try { localStorage.setItem("checker-theme", next); } catch (_) { /* private mode */ }
}

document.querySelectorAll(".tabs button").forEach((b) => b.addEventListener("click", () => switchTab(b.dataset.tab)));
document.getElementById("refresh").addEventListener("click", () => { loadStatus(); toast("Refreshed"); });
document.getElementById("theme").addEventListener("click", toggleTheme);
document.getElementById("drawer-close").addEventListener("click", closeDrawer);
document.getElementById("scrim").addEventListener("click", closeDrawer);
document.addEventListener("keydown", (e) => { if (e.key === "Escape") closeDrawer(); });
try { applyTheme(localStorage.getItem("checker-theme")); } catch (_) { /* ignore */ }
renderGuide();
const startTab = location.hash.slice(1);
if (TABS.includes(startTab)) switchTab(startTab);
loadStatus().then(loadLogin);
setInterval(pollJob, 1000);
setInterval(() => { if (!state.job || state.job.state !== "running") loadStatus(); }, 20000);
