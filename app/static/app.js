"use strict";
/* Textile Mill Production Manager: offline single-page UI (no external resources). */
const $ = (s, r = document) => r.querySelector(s);
function el(tag, attrs, ...kids) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v == null || v === false) continue;
    if (k === "class") e.className = v;
    else if (k.startsWith("on")) e.addEventListener(k.slice(2), v);
    else if (k === "value") e.value = v;
    else e.setAttribute(k, v === true ? "" : v);
  }
  for (const c of kids.flat(Infinity)) {
    if (c == null || c === false) continue;
    e.append(c.nodeType ? c : document.createTextNode(String(c)));
  }
  return e;
}
const NS = "http://www.w3.org/2000/svg";
function svg(tag, attrs, ...kids) {
  const e = document.createElementNS(NS, tag);
  for (const [k, v] of Object.entries(attrs || {})) e.setAttribute(k, v);
  for (const c of kids.flat()) if (c != null) e.append(c.nodeType ? c : document.createTextNode(String(c)));
  return e;
}
async function api(method, url, body) {
  const r = await fetch(url, { method, headers: body ? { "Content-Type": "application/json" } : {}, body: body ? JSON.stringify(body) : undefined });
  let data = null;
  try { data = await r.json(); } catch (_) { /* empty body */ }
  if (!r.ok) {
    const det = data && data.detail;
    const msg = typeof det === "string" ? det : Array.isArray(det) ? det.map(e => e.msg || JSON.stringify(e)).join("; ") : det && (det.message || JSON.stringify(det));
    const err = new Error(msg || r.statusText);
    err.data = data; err.status = r.status;
    throw err;
  }
  return data;
}
const fmt = (n, d = 2) => (n == null || Number.isNaN(n)) ? "—" : Number(n).toLocaleString(undefined, { maximumFractionDigits: d });
const disp = v => (v == null ? "" : String(+Number(v).toFixed(2)));   // grid display: up to 2 decimals, no grouping
let toastTimer;
function toast(msg, bad) {
  const t = $("#toast");
  t.textContent = msg;
  t.className = "show" + (bad ? " bad" : "");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (t.className = ""), bad ? 8000 : 3800);
}
const errorText = e => (e && e.message) || "Something went wrong.";
const guard = fn => async (...a) => { try { return await fn(...a); } catch (e) { toast(e.message, true); } };

const ICON = {
  weeks: "M5 4h14v16H5zM5 9h14M9 4v16",
  workbooks: "M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z",
  settings: "M12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6M19 12a7 7 0 0 0-.1-1.2l2-1.5-2-3.4-2.3.9a7 7 0 0 0-2-1.2L14.3 3h-4l-.4 2.6a7 7 0 0 0-2 1.2l-2.3-.9-2 3.4 2 1.5A7 7 0 0 0 5 12c0 .4 0 .8.1 1.2l-2 1.5 2 3.4 2.3-.9a7 7 0 0 0 2 1.2l.4 2.6h4l.4-2.6a7 7 0 0 0 2-1.2l2.3.9 2-3.4-2-1.5c.1-.4.1-.8.1-1.2",
};
const NAV = [["weeks", "Weeks"], ["workbooks", "Workbooks"], ["settings", "Settings & Backups"]];

const S = {
  view: "weeks", mode: "sheet", wid: null, status: null, week: null, sheet: null, emp: null, weekSearch: "", rateDirty: false,
  stage: new Map(),                         // "row|col" -> {row, col, value}
  f: { sheet: null, dateFrom: "", dateTo: "", weeks: "", emps: [] },
  sort: { key: null, dir: 1 }, lastExport: null, report: null, highlight: null, focusKey: null,
};
const workbooks = () => (S.status ? S.status.workbooks : []);
const curWid = () => S.wid || (workbooks()[0] && workbooks()[0].id) || null;
const baseF = () => (S.wid ? { workbook_ids: [S.wid] } : {});
const dirty = () => S.stage.size > 0 || S.rateDirty;
function confirmLeave() {
  if (!dirty()) return true;
  if (!confirm(`You have ${S.stage.size + (S.rateDirty ? 1 : 0)} unsaved change(s). Discard them?`)) return false;
  S.stage.clear(); S.rateDirty = false;
  return true;
}

/* ------------------------------------------------------------ charts */
function niceMax(v) { if (v <= 0) return 1; const p = Math.pow(10, Math.floor(Math.log10(v))); return Math.ceil(v / p) * p; }
function lineChart(pts) {
  if (!pts.length) return el("div", { class: "empty" }, "No data.");
  const W = 640, H = 230, L = 52, R = 12, T = 12, B = 28, max = niceMax(Math.max(...pts.map(p => p.value || 0)));
  const x = i => L + (pts.length === 1 ? (W - L - R) / 2 : i * (W - L - R) / (pts.length - 1));
  const y = v => T + (H - T - B) * (1 - (v || 0) / max);
  const g = svg("svg", { viewBox: `0 0 ${W} ${H}`, class: "chart", role: "img", "aria-label": "Production by week" });
  for (let i = 0; i <= 4; i++) {
    const v = max * i / 4;
    g.append(svg("line", { x1: L, x2: W - R, y1: y(v), y2: y(v), class: "axis" }), svg("text", { x: L - 6, y: y(v) + 4, "text-anchor": "end" }, fmt(v, 0)));
  }
  const step = Math.max(1, Math.ceil(pts.length / 12));
  pts.forEach((p, i) => { if (i % step === 0) g.append(svg("text", { x: x(i), y: H - 8, "text-anchor": "middle" }, p.tick)); });
  g.append(svg("polyline", { class: "line", points: pts.map((p, i) => `${x(i)},${y(p.value)}`).join(" ") }));
  pts.forEach((p, i) => g.append(svg("circle", { class: "dot", cx: x(i), cy: y(p.value), r: 3 }, svg("title", {}, `${p.label}: ${fmt(p.value)}`))));
  return g;
}
const card = (k, v, n) => el("div", { class: "card" }, el("div", { class: "k" }, k), el("div", { class: "v" }, v), n && el("div", { class: "n" }, n));
const panel = (title, body) => el("div", { class: "card" }, el("h2", {}, title), body);

/* ------------------------------------------------------------- shell */
function buildNav() {
  $("#nav").replaceChildren(...NAV.map(([id, label]) => el("button", { class: S.view === id ? "on" : "", onclick: () => go(id) },
    svg("svg", { viewBox: "0 0 24 24" }, svg("path", { d: ICON[id] })), label)));
}
function go(v) { if (!confirmLeave()) return; S.view = v; buildNav(); render(); }
function renderTop() {
  const sel = $("#wbSel");
  const sig = workbooks().map(w => w.id + w.display_name).join("|") + "#" + S.wid;
  if (sel.dataset.sig !== sig) {
    sel.replaceChildren(el("option", { value: "" }, "All workbooks"), ...workbooks().map(w => el("option", { value: w.id, selected: S.wid === w.id }, w.display_name)));
    sel.dataset.sig = sig;
  }
  const w = S.wid ? workbooks().find(x => x.id === S.wid) : null;
  const rank = { error: 5, pending: 4, warning: 3, syncing: 2, updated: 1, connected: 0 };
  const worst = w || workbooks().slice().sort((a, b) => (rank[b.status] || 0) - (rank[a.status] || 0))[0];
  const pill = $("#pill");
  if (!worst) { pill.className = "pill"; pill.textContent = "No workbook"; $("#last").textContent = ""; return; }
  const label = { connected: "Connected", syncing: "Syncing", updated: "Updated", pending: "Pending", warning: "Warning", error: "Error" }[worst.status] || worst.status;
  pill.className = "pill " + worst.status;
  pill.textContent = label + (worst.excel_open ? " · open in Excel" : "");
  pill.title = worst.status_detail || "";
  $("#last").textContent = worst.last_synced_at ? "Last synchronised " + worst.last_synced_at.replace("T", " ") : "";
}
async function poll() {
  try {
    const s = await api("GET", "/api/status");
    const sig = x => x.workbooks.map(w => [w.id, w.last_synced_at, w.sha256].join("|")).join(",");
    const changed = !S.status || sig(S.status) !== sig(s);
    S.status = s;
    $("#ver").textContent = "Version " + s.version;
    renderTop();
    if (changed && dirty()) toast("This workbook was just changed in Excel. Your unsaved changes can no longer be saved safely; discard them to see the new values.", true);
    else if (changed && ["weeks", "workbooks"].includes(S.view)) render();
  } catch (_) { /* server restarting */ }
}
async function render() {
  const main = $("#main");
  const view = { weeks: vWeeks, workbooks: vWorkbooks, settings: vSettings }[S.view];
  try {
    const y = main.scrollTop, node = await view();
    main.replaceChildren(node);
    main.scrollTop = y;
    if (S.focusKey) {  // put the cursor back in the filter field being typed in
      const t = main.querySelector(`[data-key="${S.focusKey}"]`);
      S.focusKey = null;
      if (t) { t.focus(); try { t.setSelectionRange(t.value.length, t.value.length); } catch (_) { /* not a text field */ } }
    }
    if (S.view === "weeks" && S.mode === "sheet") updateBar();
    if (S.highlight) {
      const { row, col } = S.highlight; S.highlight = null;
      const target = (S.inputs && S.inputs.get(`${row}|${col}`)) || (S.calc && S.calc.get(col + row));
      const td = target && (target.closest ? target.closest("td") : target);
      if (td) { td.classList.add("flash"); td.scrollIntoView({ block: "center", behavior: "smooth" }); }
    }
  } catch (e) { main.replaceChildren(el("div", { class: "banner" }, e.message)); }
}
const needsWorkbook = () => workbooks().length ? null : el("div", { class: "empty" }, el("h1", {}, "Add your first workbook"),
  el("p", {}, "Register an Excel production workbook and the app reads it, keeps in sync with it and never replaces it."),
  el("button", { class: "btn pri", onclick: () => go("workbooks") }, "Add workbook"));

/* ------------------------------------------------------------- weeks */
async function vWeeks() {
  const nw = needsWorkbook(); if (nw) return nw;
  const modes = [["sheet", "Week sheet"], ["find", "Find & Export"], ["employees", "Employees"]];
  const seg = el("div", { class: "seg", role: "tablist" }, modes.map(([id, label]) => el("button", {
    class: S.mode === id ? "on" : "", role: "tab", "aria-selected": S.mode === id ? "true" : "false",
    onclick: () => { if (!confirmLeave()) return; S.mode = id; render(); } }, label)));
  const body = await ({ sheet: sheetMode, find: findMode, employees: employeesMode }[S.mode])();
  return el("div", {}, el("h1", {}, "Weeks"), seg, body);
}

/* ---- dialogs */
function openModal({ title, body, actions, wide }) {
  let back;
  const close = () => { back.remove(); document.removeEventListener("keydown", onKey); };
  const onKey = e => { if (e.key === "Escape") close(); };
  back = el("div", { class: "modal-back", role: "dialog", "aria-modal": "true", "aria-label": title, onclick: e => { if (e.target === back) close(); } },
    el("div", { class: "modal" + (wide ? " wide" : "") }, el("h2", {}, title), body, el("div", { class: "row end", style: "margin-top:16px" }, actions(close))));
  document.body.append(back);
  document.addEventListener("keydown", onKey);
  const f = back.querySelector("input:not([disabled])"); if (f) f.focus();
  return { close, back };
}
function dateInputs(startIso, endIso) {
  const start = el("input", { type: "date", value: startIso, "aria-label": "Starts" }), end = el("input", { type: "date", value: endIso, "aria-label": "Ends" });
  start.addEventListener("change", () => {
    if (!start.value) return;
    const d = new Date(start.value + "T00:00:00Z"); d.setUTCDate(d.getUTCDate() + 6);
    end.value = d.toISOString().slice(0, 10);
  });
  return { start, end, row: el("div", { class: "row", style: "margin:12px 0" }, el("label", {}, "Starts", start), el("label", {}, "Ends", end)) };
}

/* ---- sheet mode: the workbook, week by week, editable like Excel */
const NUM = /^-?(\d+\.?\d*|\.\d+)$/;
let previewTimer, previewSeq = 0;

async function sheetMode() {
  const wid = curWid();
  const [sheets, allWeeks] = await Promise.all([api("GET", "/api/sheets?workbook_id=" + wid), api("GET", "/api/weeks?workbook_id=" + wid)]);
  if (!sheets.length) return el("div", { class: "empty" }, "No weekly sections were found in this workbook.");
  if (!S.sheet || !sheets.some(s => s.name === S.sheet)) S.sheet = sheets[sheets.length - 1].name;
  const list = allWeeks.filter(w => w.sheet === S.sheet);
  if (!S.week || !list.some(w => w.id === S.week)) S.week = list[list.length - 1].id;
  S.countRates = new Map();                                    // yarn counts used so far -> the rate last used with them
  allWeeks.slice().sort((a, b) => (a.week_start || "").localeCompare(b.week_start || "")).forEach(w => {
    const r = w.rate_linked ? w.rate_value : w.rate_embedded;
    if (w.count_text && r != null) S.countRates.set(String(w.count_text).trim(), r);
  });
  const grid = await api("GET", "/api/weeks/" + S.week);
  S.grid = grid; S.rateDirty = false;
  const idx = list.findIndex(w => w.id === S.week), s = grid.section;
  const goWeek = id => { if (!confirmLeave()) return; S.week = id; render(); };
  const q = S.weekSearch.trim().toLowerCase();
  const shown = list.filter(w => !q || `week ${w.seq} ${w.label_raw}`.toLowerCase().includes(q));
  const weekList = el("div", { class: "weeklist" },
    el("input", { class: "search", type: "search", placeholder: "Find a week…", value: S.weekSearch, "aria-label": "Find a week", "data-key": "weekSearch",
      oninput: e => { S.weekSearch = e.target.value; S.focusKey = "weekSearch"; render(); } }),
    shown.map(w => el("button", { class: w.id === S.week ? "on" : "", onclick: () => goWeek(w.id) },
      `Week ${w.seq}`, el("small", {}, w.label_raw.trim() + (w.date_status === "warn" || w.date_status === "invalid" ? "  ⚠" : "")),
      w.production != null ? el("small", {}, "Production ", el("b", {}, fmt(w.production))) : null)));
  const side = el("div", { class: "sidecol" }, weekList,
    el("button", { class: "btn pri addweek", onclick: openNewWeek, title: "Adds an empty week below the last one of this sheet, in the same format" },
      "Add Entry", el("small", {}, "new empty week")));
  const toolbar = el("div", { class: "toolbar" },
    el("button", { class: "btn sm", disabled: idx <= 0, onclick: () => goWeek(list[idx - 1].id), "aria-label": "Previous week" }, "‹ Prev"),
    el("h2", {}, `Week ${s.seq}`, el("span", { class: "dates" }, s.label_raw.trim())),
    el("button", { class: "btn sm", disabled: idx >= list.length - 1, onclick: () => goWeek(list[idx + 1].id), "aria-label": "Next week" }, "Next ›"),
    el("button", { class: "btn sm", disabled: idx >= list.length - 1, onclick: () => goWeek(list[list.length - 1].id) }, "Latest"),
    el("button", { class: "btn pri", id: "saveBtn", disabled: true, onclick: saveStaged, title: "Writes your changes into the Excel file" }, "Save to Excel"));
  const savebar = el("div", { class: "savebar", id: "savebar", hidden: true },
    el("span", { id: "savetext" }),
    el("span", { class: "row" }, el("button", { class: "btn", onclick: () => { S.stage.clear(); S.rateDirty = false; render(); } }, "Discard"),
      el("button", { class: "btn pri", onclick: saveStaged }, "Save to Excel")));
  const out = el("div", {}, yearTabs(sheets), el("div", { class: "split" }, side, el("div", { class: "wk" },
    toolbar, dateFix(s),
    el("div", { class: "info-row" }, rateCard(grid), statsCard()),
    renderGrid(grid),
    el("p", { class: "hint" }, "Click a white cell and type. Tab moves right, Enter moves down, totals recalculate as you type, and nothing is written until you press Save to Excel."),
    savebar)));
  refreshSummary();
  return out;
}
function yearTabs(sheets) {
  return el("div", { class: "tabs", role: "tablist", "aria-label": "Year sheets" }, el("span", { class: "tabs-l" }, "Year sheet"),
    sheets.map(sh => el("button", { class: "tab" + (sh.name === S.sheet ? " on" : ""), role: "tab", "aria-selected": sh.name === S.sheet ? "true" : "false",
      onclick: () => { if (!confirmLeave()) return; S.sheet = sh.name; S.week = null; S.weekSearch = ""; render(); } },
      sh.name, el("small", {}, `${sh.weeks} wk`))),
    el("button", { class: "tab add", onclick: openNewSheet, title: "Create a new sheet for a new year in this workbook" }, "+ New year"));
}
function dateFix(s) {
  if (!["warn", "invalid"].includes(s.date_status)) return null;
  const a = el("input", { type: "date", value: s.week_start || "" }), b = el("input", { type: "date", value: s.week_end || "" });
  return el("div", { class: "banner" }, `The date label looks wrong (${s.date_note}). It is read as ${s.week_start || "unknown"} to ${s.week_end || "unknown"}. You can correct how the app reads it; the Excel file is not changed.`,
    el("div", { class: "row" }, el("label", {}, "From", a), el("label", {}, "To", b),
      el("button", { class: "btn sm", onclick: guard(async () => {
        if (!a.value || !b.value) throw new Error("Choose both dates.");
        await api("POST", "/api/week-override", { section_id: s.id, week_start: a.value, week_end: b.value, reason: "corrected in app" });
        toast("Dates corrected."); render();
      }) }, "Use these dates")));
}

/* ---- yarn count & rate (linked boxes) and the week summary */
function rateCard(grid) {
  const r = grid.rate, val = r.value == null ? "" : String(r.value);
  S.rate = { count: r.count || "", value: val, orig: { count: r.count || "", value: val } };
  const countIn = el("input", { type: "text", list: "known-counts", maxlength: 20, placeholder: "e.g. 30 S", value: S.rate.count, disabled: !r.editable, autocomplete: "off",
    "aria-label": "Yarn count", oninput: e => { S.rate.count = e.target.value; fillKnownRate(); rateChanged(); } });
  const rateIn = el("input", { type: "text", inputmode: "decimal", placeholder: "0", value: val, disabled: !r.editable, autocomplete: "off",
    "aria-label": "Rate per unit", oninput: e => { S.rate.value = e.target.value; rateChanged(); } });
  S.rateEls = { count: countIn, rate: rateIn };
  const note = r.linked ? "Wages = PRODN × rate. Changing it recalculates this week's wages."
    : r.editable ? `The rate (${r.value}) is written inside this week's wages formulas. Saving a new one links the formulas to this box.`
    : "This week's wages formulas are not in the standard form, so the rate can't be edited here.";
  return el("div", { class: "card rate" }, el("h3", {}, "Yarn count & rate"),
    el("div", { class: "row" }, el("label", {}, "Count", countIn), el("span", { class: "link", "aria-hidden": "true" }, "⇄"), el("label", {}, "Rate / unit", rateIn)),
    el("datalist", { id: "known-counts" }, [...S.countRates].map(([c, rt]) => el("option", { value: c }, `rate ${rt}`))),
    el("p", { class: "muted small" }, note));
}
function fillKnownRate() {                                      // choosing a count used before fills in the rate it had
  const c = S.rate.count.trim();
  if (S.countRates.has(c)) { const v = String(S.countRates.get(c)); if (S.rate.value !== v) { S.rate.value = v; S.rateEls.rate.value = v; } }
}
function rateChanged() {
  const r = S.rate, txt = r.value.trim(), okNum = txt !== "" && NUM.test(txt);
  S.rateEls.rate.classList.toggle("bad", txt !== "" && !okNum);
  S.rateDirty = (r.count.trim() !== r.orig.count.trim() || txt !== r.orig.value.trim()) && okNum;
  updateBar(); schedulePreview();
}
function statsCard() {
  S.statEls = {};
  const stat = (key, label, tip) => { const v = el("div", { class: "v" }, "—"); S.statEls[key] = v; return el("div", { class: "stat", title: tip || "" }, el("div", { class: "k" }, label), v); };
  return el("div", { class: "card stats", "aria-live": "polite" }, el("h3", {}, "This week"),
    el("div", { class: "statgrid" }, stat("prod", "Production"), stat("waste", "Waste"), stat("wpct", "Waste %", "Waste ÷ Production × 100"), stat("wages", "Wages"), stat("days", "Days")));
}
function refreshSummary() {
  if (!S.statEls || !S.grid) return;
  const g = S.grid, ex0 = g.extra_columns[0], cols = g.columns.map(c => c.col);
  const rowOf = k => g.rows.find(r => r.kind === k);
  const calc = (row, col) => { const td = row && S.calcRC.get(row.row + "|" + col); return td && td.dataset.num !== "" ? Number(td.dataset.num) : null; };
  const prod = ex0 ? calc(rowOf("prodn"), ex0) : null, waste = ex0 ? calc(rowOf("waste"), ex0) : null;
  const wagesRow = rowOf("wages"), daysRow = rowOf("days");
  const wages = wagesRow ? cols.reduce((a, c) => a + (calc(wagesRow, c) || 0), 0) : null;
  let days = null;
  if (daysRow) { days = 0; for (const c of cols) { const inp = S.inputs.get(daysRow.row + "|" + c), v = inp ? Number(inp.value) : NaN; if (Number.isFinite(v)) days += v; } }
  const set = (k, t) => { S.statEls[k].textContent = t; };
  set("prod", prod == null ? "—" : fmt(prod)); set("waste", waste == null ? "—" : fmt(waste));
  set("wpct", prod && waste != null ? fmt(waste / prod * 100) + " %" : "—");
  set("wages", wages == null ? "—" : fmt(wages)); set("days", days == null ? "—" : fmt(days, 1));
}

/* ---- the grid */
function renderGrid(grid) {
  S.inputs = new Map(); S.calc = new Map(); S.calcRC = new Map(); S.rowObj = new Map();
  const cols = grid.columns.map(c => c.col), extra = grid.extra_columns, latest = grid.is_latest;
  const filled = col => grid.rows.filter(r => r.cells[col] && r.cells[col].editable && r.cells[col].v != null).length;
  const head = el("tr", {}, el("th", {}, "Row"),
    grid.columns.map(c => el("th", { class: "num emp" }, el("div", { class: "empcell" },
      el("button", { class: "empname", title: `Rename ${c.employee}`, onclick: () => openRename(c) }, c.employee),
      latest ? el("button", { class: "x", title: `Remove ${c.employee} from this week`, "aria-label": `Remove ${c.employee}`, onclick: () => openRemove(c, filled(c.col)) }, "×") : null))),
    latest ? el("th", { class: "addcol" }, el("button", { class: "plus", title: "Add an employee to this week", "aria-label": "Add an employee", onclick: openAddEmployee }, "+")) : null,
    extra.map((_c, i) => el("th", { class: "num tot" }, i === 0 ? "Total" : i === 1 ? "Waste %" : "")));
  const body = grid.rows.map(r => {
    S.rowObj.set(r.row, r);
    const label = r.label || r.entry_date || (r.kind === "entry" ? "Entry " + r.entry_index : r.kind === "avg_wage_per_day" ? "Wages / day" : "");
    const cell = col => {
      const c = r.cells[col];
      if (!c) return el("td", {});
      const coord = col + r.row;
      if (c.editable) {
        const inp = el("input", { type: "text", inputmode: "decimal", autocomplete: "off", value: disp(c.v), "aria-label": `${label || r.kind} ${coord}` });
        inp.dataset.row = r.row; inp.dataset.col = col; inp.dataset.orig = c.v == null ? "" : String(c.v);
        inp.addEventListener("input", () => onCellInput(inp));
        inp.addEventListener("focus", () => inp.select());
        inp.addEventListener("keydown", e => cellKey(e, inp));
        S.inputs.set(`${r.row}|${col}`, inp);
        return el("td", { class: "edit" }, inp);
      }
      const suffix = c.kind === "waste_pct" ? " %" : "";
      const text = c.err ? "—" : c.v != null ? fmt(c.v) + suffix : (c.t || "");
      const td = el("td", { class: "num" + (c.f ? " calc" : "") + (c.err ? " err" : ""), title: c.f || c.err || "", "data-coord": coord }, text);
      td.dataset.orig = text; td.dataset.suffix = suffix; td.dataset.num = td.dataset.base = c.v == null ? "" : String(c.v);
      if (c.f) S.calc.set(coord, td);
      S.calcRC.set(r.row + "|" + col, td);
      return td;
    };
    return el("tr", { class: "k-" + r.kind }, el("td", { class: "lab" }, label),
      cols.map(cell), latest ? el("td", { class: "gap" }) : null, extra.map(cell));
  });
  return el("div", { class: "tbl" }, el("table", { class: "ledger" }, el("thead", {}, head), el("tbody", {}, body)));
}
function onCellInput(inp) {
  const row = +inp.dataset.row, col = inp.dataset.col, key = `${row}|${col}`, td = inp.closest("td");
  const raw = inp.value.trim().replace(/,/g, "");
  const orig = inp.dataset.orig === "" ? null : Number(inp.dataset.orig);
  if (raw !== "" && !NUM.test(raw)) { td.classList.add("bad"); return; }
  td.classList.remove("bad");
  const val = raw === "" ? null : Number(raw);
  if ((val === null && orig === null) || (val !== null && orig !== null && Math.abs(val - orig) < 1e-9)) { S.stage.delete(key); td.classList.remove("staged"); }
  else { S.stage.set(key, { row, col, value: val }); td.classList.add("staged"); }
  updateBar(); refreshSummary(); schedulePreview();
}
function cellKey(e, inp) {
  const col = inp.dataset.col, row = +inp.dataset.row;
  if (e.key === "Escape") { const o = inp.dataset.orig; inp.value = o === "" ? "" : disp(Number(o)); onCellInput(inp); inp.select(); return; }
  const dir = e.key === "ArrowDown" || (e.key === "Enter" && !e.shiftKey) ? 1 : (e.key === "ArrowUp" || (e.key === "Enter" && e.shiftKey)) ? -1 : 0;
  if (!dir) return;
  e.preventDefault();
  const colInputs = [...S.inputs.values()].filter(i => i.dataset.col === col).sort((a, b) => a.dataset.row - b.dataset.row);
  const next = colInputs[colInputs.findIndex(i => +i.dataset.row === row) + dir];
  if (next) next.focus();
}
function updateBar() {
  const bar = $("#savebar"); if (!bar) return;
  const n = S.stage.size + (S.rateDirty ? 1 : 0);
  bar.hidden = n === 0;
  const btn = $("#saveBtn"); if (btn) btn.disabled = n === 0;
  const parts = [];
  if (S.stage.size) parts.push(`${S.stage.size} cell${S.stage.size === 1 ? "" : "s"}`);
  if (S.rateDirty) parts.push("count / rate");
  $("#savetext").textContent = `${parts.join(" and ")} changed. Not saved to Excel yet.`;
}
function schedulePreview() { clearTimeout(previewTimer); previewTimer = setTimeout(runPreview, 220); }
async function runPreview() {
  const edits = [...S.stage.values()].map(e => ({ row: e.row, col: e.col, value: e.value }));
  const rate = S.rateDirty ? { section_id: S.grid.section.id, value: Number(S.rate.value) } : null;
  const my = ++previewSeq;
  let changes = [];
  if (edits.length || rate) {
    try { changes = (await api("POST", "/api/preview", { workbook_id: curWid(), sheet: S.sheet, edits, rate })).changes; } catch (_) { return; }
  }
  if (my !== previewSeq || !S.calc) return;
  const by = Object.fromEntries(changes.map(c => [c.coord, c]));
  for (const [coord, td] of S.calc) {
    const c = by[coord];
    if (c) {
      td.textContent = c.err ? "—" : fmt(c.v) + (td.dataset.suffix || "");
      td.dataset.num = c.err ? "" : String(c.v);
      td.classList.add("prev"); td.title = "Recalculated preview (not saved yet)";
    } else if (td.classList.contains("prev")) {
      td.textContent = td.dataset.orig; td.dataset.num = td.dataset.base; td.classList.remove("prev");
    }
  }
  refreshSummary();
}
const saveStaged = guard(async () => {
  if (!dirty()) { toast("Nothing to save."); return; }
  const wid = curWid(), parts = [];
  if (S.rateDirty) {
    const r = await api("PUT", "/api/week-rate", { workbook_id: wid, section_id: S.grid.section.id, rate: Number(S.rate.value.trim()),
      count: S.rate.count.trim() !== S.rate.orig.count.trim() ? S.rate.count.trim() : null });
    S.rateDirty = false;
    parts.push(r.linked_now ? "rate linked to the wages formulas" : "count / rate");
  }
  if (S.stage.size) {
    const edits = [...S.stage.values()].map(e => ({ row: e.row, col: e.col, value: e.value }));
    const r = await api("PUT", "/api/cells", { workbook_id: wid, sheet: S.sheet, edits });
    S.stage.clear();
    parts.push(r.queued ? r.message : `${r.cells_written} cell(s)` + (r.cells_created ? ` (${r.cells_created} created in the sheet's format)` : ""));
  }
  toast("Saved to Excel: " + parts.join(", ") + ". Totals updated.");
  await poll(); render();
});

/* ---- employees: add (+), rename, remove (×) in the latest week of a sheet */
function openAddEmployee() {
  if (!confirmLeave()) return;
  const input = el("input", { type: "text", maxlength: 30, placeholder: "Employee name", "aria-label": "New employee name", autocomplete: "off" });
  const msg = el("div", { class: "banner", hidden: true });
  let modal, similar = null;                                   // similar = the name that was typed and the existing names it resembles
  const show = (text, withChoices) => {
    msg.hidden = false; msg.replaceChildren(el("div", {}, text));
    if (similar) {
      msg.append(el("div", { class: "row", style: "margin-top:8px" },
        withChoices ? similar.list.map(n => el("button", { class: "btn sm", onclick: () => submit(n, false) }, `It's ${n}`)) : null,
        el("button", { class: "btn sm", onclick: () => submit(similar.name, true) }, `Add "${similar.name}" as a new person`)));
    }
  };
  const submit = async (name, force) => {
    msg.hidden = true;
    try {
      await api("POST", "/api/week-employee", { workbook_id: curWid(), section_id: S.week, name, force: !!force });
      modal.close(); toast(`${name} added to this week as a new column, with the same formulas and formatting.`); await poll(); render();
    } catch (e) {
      if (e.data && e.data.code === "similar") { similar = { name, list: e.data.similar }; show(errorText(e), true); }
      else show(errorText(e), false);
    }
  };
  modal = openModal({ title: "Add an employee",
    body: el("div", {}, el("p", { class: "muted" }, "Adds a new column to this week with the same formulas and formatting as the other employees. Earlier weeks are not changed."),
      el("label", {}, "Name", input), msg),
    actions: close => [el("button", { class: "btn", onclick: close }, "Cancel"),
      el("button", { class: "btn pri", onclick: () => {
        const n = input.value.trim().replace(/\s+/g, " ");
        similar = null;
        if (!n) { show("Enter a name.", false); return; }
        submit(n, false);
      } }, "Add employee")] });
  input.addEventListener("keydown", e => { if (e.key === "Enter") modal.back.querySelector("button.pri").click(); });
}
function openRemove(c, n) {
  if (!confirmLeave()) return;
  openModal({ title: `Remove ${c.employee}?`,
    body: el("p", {}, `This removes ${c.employee}'s column from Week ${S.grid.section.seq}` + (n ? `, including ${n} value${n === 1 ? "" : "s"} entered in it` : "") + `. Earlier weeks are not changed. The workbook is backed up first.`),
    actions: close => [el("button", { class: "btn", onclick: close }, "Cancel"),
      el("button", { class: "btn pri danger-solid", onclick: guard(async () => {
        await api("POST", "/api/week-employee/remove", { workbook_id: curWid(), section_id: S.week, col: c.col });
        close(); toast(`${c.employee} removed from this week.`); await poll(); render();
      }) }, "Remove")] });
}
function openRename(c) {
  if (!confirmLeave()) return;
  const input = el("input", { type: "text", maxlength: 30, value: c.employee, "aria-label": "New name", autocomplete: "off" });
  let all = true;
  openModal({ title: `Rename ${c.employee}`,
    body: el("div", {}, el("label", {}, "New name", input),
      el("div", { class: "radios" },
        el("label", { class: "radio" }, el("input", { type: "radio", name: "scope", checked: true, onchange: () => { all = true; } }), " Rename in all weeks (keeps their history together)"),
        el("label", { class: "radio" }, el("input", { type: "radio", name: "scope", onchange: () => { all = false; } }), " This week only"))),
    actions: close => [el("button", { class: "btn", onclick: close }, "Cancel"),
      el("button", { class: "btn pri", onclick: guard(async () => {
        const r = await api("POST", "/api/week-employee/rename", { workbook_id: curWid(), section_id: S.week, col: c.col, name: input.value.trim(), all_weeks: all });
        close(); toast(r.changed ? `Renamed in ${r.changed} header cell${r.changed === 1 ? "" : "s"}.` : "Name unchanged."); await poll(); render();
      }) }, "Rename")] });
}

/* ---- Add Entry: append a new empty week below the last one (same format as the latest week) */
const openNewWeek = guard(async () => {
  if (!confirmLeave()) return;
  const wid = curWid();
  const sug = await api("GET", `/api/new-week?workbook_id=${wid}&sheet=${encodeURIComponent(S.sheet)}`);
  const d = dateInputs(sug.start, sug.end);
  openModal({ title: "Add Entry: new week",
    body: el("div", {}, sug.last_is_empty
      ? el("div", { class: "banner" }, `Week ${sug.last_seq} (${sug.last_label.trim()}) is still empty. Fill it in before adding another week.`)
      : el("p", { class: "muted" }, `Adds an empty week below Week ${sug.last_seq} (${sug.last_label.trim()}) in sheet "${sug.sheet}", with the same layout, formatting, formulas and employees, and the dates above it like every other week. Your workbook is backed up first.`), d.row),
    actions: close => [el("button", { class: "btn", onclick: close }, "Cancel"),
      el("button", { class: "btn pri", disabled: sug.last_is_empty, onclick: guard(async () => {
        const r = await api("POST", "/api/new-week", { workbook_id: wid, sheet: S.sheet, week_start: d.start.value, week_end: d.end.value });
        S.week = r.section_id; close();
        toast(`Week ${r.seq} (${r.label}) added below Week ${sug.last_seq}. Type the entries, then Save to Excel.`);
        await poll(); render();
      }) }, "Create week")] });
});

/* ---- New year sheet */
const openNewSheet = guard(async () => {
  if (!confirmLeave()) return;
  const wid = curWid();
  const sug = await api("GET", "/api/sheets/suggest?workbook_id=" + wid);
  const name = el("input", { type: "text", maxlength: 31, value: sug.name, "aria-label": "Sheet name", autocomplete: "off" });
  const d = dateInputs(sug.start, sug.end);
  openModal({ title: "New year sheet",
    body: el("div", {}, el("p", { class: "muted" }, `Creates a new sheet in this workbook with the same layout, formatting and employees as the latest week of "${sug.template_sheet}", starting with one empty week. Your existing sheets${sug.sheets.length > 1 ? " (" + sug.sheets.join(", ") + ")" : ""} and all their entries stay exactly as they are.`),
      el("label", {}, "Sheet name (usually the year)", name), el("p", { class: "muted small", style: "margin:12px 0 0" }, "First week"), d.row),
    actions: close => [el("button", { class: "btn", onclick: close }, "Cancel"),
      el("button", { class: "btn pri", onclick: guard(async () => {
        const r = await api("POST", "/api/sheets", { workbook_id: wid, name: name.value.trim(), week_start: d.start.value, week_end: d.end.value });
        S.sheet = r.sheet; S.week = r.section_id; close();
        toast(`Sheet "${r.sheet}" created with its first week (${r.label}).`); await poll(); render();
      }) }, "Create sheet")] });
});

/* ---- find & export mode: weeks x employees, in the sketch's format */
/* Week numbers: "5-55", "1-5, 9", "5 to 55", "55-5" (order does not matter), separated by comma, semicolon or space.
   Anything else is an error shown next to the box, never silently ignored. */
function parseWeeks(input) {
  const text = String(input || "").trim();
  if (!text) return { list: [], error: null };
  const norm = text.replace(/\s*[-–—]\s*/g, "-").replace(/\s+to\s+/gi, "-");
  const out = new Set();
  for (const tok of norm.split(/[,;\s]+/).filter(Boolean)) {
    let lo, hi, m;
    if ((m = tok.match(/^(\d{1,4})$/))) lo = hi = +m[1];
    else if ((m = tok.match(/^(\d{1,4})-(\d{1,4})$/))) { lo = +m[1]; hi = +m[2]; if (lo > hi) [lo, hi] = [hi, lo]; }
    else return { list: [], error: `“${tok}” is not a week number. Use numbers or ranges like 5-55 or 1-5, 9.` };
    if (lo < 1) return { list: [], error: "Week numbers start at 1." };
    for (let i = lo; i <= hi; i++) { out.add(i); if (out.size > 500) return { list: [], error: "Choose up to 500 weeks at a time." }; }
  }
  return { list: [...out].sort((a, b) => a - b), error: null };
}
function filtersFromUI() {
  const f = S.f, o = { workbook_ids: [curWid()] };
  const sh = f.sheet === null ? S.sheet : f.sheet;           // default: the sheet you are looking at, so week numbers are unambiguous
  if (sh) o.sheets = [sh];
  if (f.dateFrom) o.date_from = f.dateFrom;
  if (f.dateTo) o.date_to = f.dateTo;
  const w = parseWeeks(f.weeks);
  if (w.list.length) o.seqs = w.list;
  if (f.emps.length) o.employee_ids = f.emps.map(Number);
  const dateError = f.dateFrom && f.dateTo && f.dateFrom > f.dateTo ? "The From date is after the To date." : null;
  return { filters: o, weekError: w.error || dateError, dateError };
}
let debounce;
function filterForm(emps, onChange, sheets, weekError) {
  const f = S.f, ch = key => { S.focusKey = key; clearTimeout(debounce); debounce = setTimeout(onChange, 300); };
  const cur = f.sheet === null ? S.sheet : f.sheet;
  const sheetSel = sheets.length > 1 ? el("label", {}, "Sheet", el("select", { "data-key": "sheet", onchange: e => { f.sheet = e.target.value; ch("sheet"); } },
    el("option", { value: "", selected: cur === "" }, "All sheets"), sheets.map(n => el("option", { value: n, selected: cur === n }, n)))) : null;
  const weeks = el("label", { class: weekError && !/date/i.test(weekError) ? "has-err" : "" }, "Week numbers",
    el("input", { type: "text", placeholder: "e.g. 5-55 or 1-5, 9", "data-key": "weeks", value: f.weeks, autocomplete: "off", "aria-invalid": weekError && !/date/i.test(weekError) ? "true" : "false",
      oninput: e => { f.weeks = e.target.value; ch("weeks"); } }),
    weekError && !/date/i.test(weekError) ? el("small", { class: "err", role: "alert" }, weekError) : el("small", { class: "muted" }, "Counted within each sheet. Blank = all weeks."));
  const date = (label, key) => el("label", {}, label, el("input", { type: "date", "data-key": key, value: f[key], oninput: e => { f[key] = e.target.value; ch(key); } }));
  const multi = el("label", {}, "Employees", el("select", { multiple: true, size: 4, "data-key": "emps", onchange: e => { f.emps = [...e.target.selectedOptions].map(o => o.value); ch("emps"); } },
    emps.map(e => el("option", { value: String(e.id), selected: f.emps.includes(String(e.id)) }, e.display_name))));
  const dateErr = weekError && /date/i.test(weekError) ? el("div", { class: "err", role: "alert", style: "margin-top:8px;font-size:12.5px" }, weekError) : null;
  return el("div", { class: "card", style: "margin-bottom:14px" }, el("div", { class: "row" }, sheetSel, weeks, date("From date", "dateFrom"), date("To date", "dateTo"), multi,
    el("button", { class: "btn", onclick: () => { Object.assign(S.f, { sheet: null, dateFrom: "", dateTo: "", weeks: "", emps: [] }); render(); } }, "Reset")), dateErr);
}
function missingNote(m) {
  if (!m.missing.length) return "";
  const where = Object.entries(m.max_seq).map(([s, n]) => `${s} has ${n} week${n === 1 ? "" : "s"}`).join("; ");
  return `Week${m.missing.length === 1 ? "" : "s"} ${m.missing.join(", ")} ${m.missing.length === 1 ? "does" : "do"} not exist (${where}).`;
}
function matrixTable(m) {
  if (!m.weeks.length) return el("div", { class: "card empty" }, "No weeks match these filters. " + missingNote(m));
  const multi = m.sheets.length > 1, emps = m.employees, t = m.totals, all = m.all;
  const open = w => () => { if (!confirmLeave()) return; S.sheet = w.sheet; S.week = w.section_id; S.mode = "sheet"; render(); };
  const head = el("tr", {}, el("th", { class: "wk" }, "Weeks"), emps.map(e => el("th", { class: "num" }, e.name)),
    el("th", { class: "num sum", title: "All employees" }, "All employees"));
  const rows = m.weeks.map(w => el("tr", { class: "click", title: "Open this week in the week sheet", onclick: open(w) },
    el("td", { class: "wk" }, el("b", {}, (multi ? w.sheet + " · " : "") + "Week " + w.seq), el("small", {}, w.label)),
    emps.map(e => { const v = w.values[String(e.id)]; return el("td", { class: "num" + (v ? "" : " absent"), title: v ? "" : `${e.name} is not in this week` }, v && v.production != null ? fmt(v.production) : ""); }),
    el("td", { class: "num sum" }, w.total == null ? "" : fmt(w.total))));
  const foot = (label, key, fmtFn, sumHtml, tip) => el("tr", { class: "foot" }, el("td", { class: "wk", title: tip || "" }, label),
    emps.map(e => el("td", { class: "num" }, fmtFn(t[String(e.id)][key]))), el("td", { class: "num sum" }, sumHtml));
  const sumCell = (value, caption, sub) => [el("div", {}, value), el("small", {}, caption), sub ? el("small", {}, sub) : null];
  const f2 = v => v == null ? "—" : fmt(v);
  const footer = [
    foot("TOTAL PRODN", "production", f2, sumCell(fmt(all.production), "SUM(TOT PRODN)")),
    foot("TOTAL Waste", "waste", f2, sumCell(fmt(all.waste), "SUM(TOT WASTE)", all.waste_pct == null ? null : fmt(all.waste_pct) + " % of production")),
    foot("TOTAL Wages", "wages", f2, sumCell(fmt(all.wages), "SUM(TOT WAGES)")),
    foot("Days", "days", v => fmt(v, 0), "", "Days = the number of weeks the employee is in × 7"),
    foot("Avg pro", "avg_pro", f2, "", "Avg pro = TOTAL PRODN ÷ Days"),
  ];
  return el("div", { class: "tbl matrix-wrap" }, el("table", { class: "matrix" }, el("thead", {}, head), el("tbody", {}, rows), el("tfoot", {}, footer)));
}
async function findMode() {
  const wid = curWid();
  const [empData, sheetList] = await Promise.all([api("GET", "/api/employees"), api("GET", "/api/sheets?workbook_id=" + wid)]);
  const { filters, weekError } = filtersFromUI();
  const m = weekError ? null : await api("POST", "/api/matrix", filters);
  const exp = kind => guard(async () => {
    const r = await api("POST", "/api/export/" + kind, { filters, workbook_id: wid });
    S.lastExport = r; toast("Export saved: " + r.path); render();
  });
  const first = m && m.weeks[0], last = m && m.weeks[m.weeks.length - 1];
  const summary = !m ? null : m.weeks.length
    ? `${m.all.weeks} week${m.all.weeks === 1 ? "" : "s"} (${first.seq === last.seq ? "Week " + first.seq : `Week ${first.seq} to ${last.seq}`}) · ${m.employees.length} employee${m.employees.length === 1 ? "" : "s"}`
    : "No weeks";
  return el("div", {},
    el("p", { class: "sub" }, "Each row is a week and each column an employee (their PRODN for that week), with the totals underneath. Click a week to open it. Exports are always new files; your workbook is never changed."),
    filterForm(empData.employees, render, sheetList.map(x => x.name), weekError),
    el("div", { class: "row", style: "margin-bottom:12px;align-items:center" },
      el("button", { class: "btn pri", disabled: !!weekError, onclick: exp("filtered") }, "Export filtered data"),
      el("button", { class: "btn", disabled: !!weekError, onclick: exp("summary") }, "Export summary report"),
      el("button", { class: "btn", onclick: exp("workbook") }, "Export complete workbook"),
      summary ? el("span", { class: "muted" }, summary) : null),
    m && m.missing.length ? el("div", { class: "banner" }, missingNote(m)) : null,
    S.lastExport ? el("div", { class: "banner info" }, "Last export: ", el("a", { href: `/api/exports/${S.lastExport.id}/download` }, "download"), "  ·  " + S.lastExport.path) : null,
    weekError ? el("div", { class: "card empty" }, "Fix the filter above to see the table.") : matrixTable(m));
}

/* ---- employees mode */
async function employeesMode() {
  const d = await api("GET", "/api/employees");
  const sugg = d.aliases.filter(a => a.status === "suggested"), conf = d.aliases.filter(a => a.status === "confirmed");
  const decide = (a, act) => guard(async () => { await api("POST", "/api/aliases/" + act, { alias_norm: a.alias_norm, canonical_norm: a.canonical_norm }); toast(act === "confirm" ? "Names merged." : "Kept separate."); render(); });
  const hist = S.emp ? await api("GET", `/api/employees/${S.emp}/history`) : null;
  const emp = d.employees.find(e => e.id === S.emp);
  return el("div", {},
    el("p", { class: "sub" }, "Employees are read from each week's header row, so new names and a changed column order are picked up automatically. Click a name for the weekly history."),
    sugg.map(a => el("div", { class: "banner" }, `“${a.alias_norm}” and “${a.canonical_norm}” look like the same person. They are counted separately until you confirm. `,
      el("button", { class: "btn sm", onclick: decide(a, "confirm") }, "Same person"), " ", el("button", { class: "btn sm", onclick: decide(a, "reject") }, "Different people"))),
    el("div", { class: "tbl" }, el("table", {}, el("thead", {}, el("tr", {}, ["Employee", "Weeks", "Production", "Wages"].map((h, i) => el("th", { class: i ? "num" : "" }, h)))),
      el("tbody", {}, d.employees.map(e => el("tr", { class: "click", onclick: () => { S.emp = e.id; render(); } }, el("td", {}, e.display_name), el("td", { class: "num" }, e.weeks), el("td", { class: "num" }, fmt(e.production)), el("td", { class: "num" }, fmt(e.wages))))))),
    conf.length ? el("p", { class: "muted", style: "margin-top:12px" }, "Merged: ", conf.map(a => el("span", {}, `${a.alias_norm} → ${a.canonical_norm} `, el("button", { class: "btn sm", onclick: decide(a, "reject") }, "Undo"), "  "))) : null,
    hist ? el("div", { style: "margin-top:18px" }, el("h2", {}, `${emp ? emp.display_name : ""}: weekly history`),
      panel("Production by week", lineChart(hist.map(h => ({ value: h.production, label: h.label_raw, tick: "W" + h.seq })))),
      el("div", { class: "tbl", style: "margin-top:14px" }, el("table", {}, el("thead", {}, el("tr", {}, ["Week", "Label", "Production", "Wages", "Days"].map((h, i) => el("th", { class: i > 1 ? "num" : "" }, h)))),
        el("tbody", {}, hist.map(h => el("tr", {}, el("td", {}, h.seq), el("td", {}, h.label_raw), el("td", { class: "num" }, fmt(h.production)), el("td", { class: "num" }, fmt(h.wages)), el("td", { class: "num" }, fmt(h.days, 1)))))))) : null);
}

/* --------------------------------------------------------- workbooks */
async function vWorkbooks() {
  const pathIn = el("input", { type: "text", placeholder: "Full path, e.g. C:\\Production\\Prodn particulars.xlsx", style: "min-width:420px" });
  const add = guard(async () => { if (!pathIn.value.trim()) return; const r = await api("POST", "/api/workbooks", { path: pathIn.value }); S.wid = r.id; toast("Workbook added."); await poll(); render(); });
  const cmp = workbooks().length > 1 ? await api("GET", "/api/compare?ids=" + workbooks().map(w => w.id).join(",")) : null;
  const act = (label, fn, cls = "btn sm") => el("button", { class: cls, onclick: guard(fn) }, label);
  const items = workbooks().map(w => el("div", { class: "card", style: "margin-bottom:12px" },
    el("div", { class: "row", style: "justify-content:space-between;align-items:center" },
      el("div", {}, el("h2", { style: "margin:0" }, w.display_name), el("div", { class: "muted" }, w.path)),
      el("span", { class: "pill " + w.status }, w.status)),
    el("p", { class: "muted" }, (w.status_detail || "In sync with the file.") + (w.excel_open ? " Open in Excel." : "") + (w.last_synced_at ? "  Last read " + w.last_synced_at.replace("T", " ") : "")),
    el("div", { class: "row" },
      act("Refresh", async () => { await api("POST", `/api/workbooks/${w.id}/refresh`); toast("Workbook re-read."); await poll(); render(); }),
      act("Parse report", async () => { S.report = { id: w.id, data: await api("GET", `/api/workbooks/${w.id}/report`) }; render(); }),
      act("History", async () => { S.report = { id: w.id, history: await api("GET", `/api/workbooks/${w.id}/history`) }; render(); }),
      act("Back up now", async () => { await api("POST", `/api/backups/create/${w.id}`); toast("Backup created."); }),
      act("Export complete copy", async () => { const r = await api("POST", "/api/export/workbook", { workbook_id: w.id }); S.lastExport = r; toast("Saved: " + r.path); }),
      act("Remove registration", async () => { if (confirm("Remove this workbook from the app? The Excel file itself is not touched.")) { await api("DELETE", "/api/workbooks/" + w.id); if (S.wid === w.id) S.wid = null; await poll(); render(); } }, "btn sm danger"))));
  const rep = S.report && S.report.data ? reportView(S.report.data) : S.report && S.report.history ? historyView(S.report.history) : null;
  return el("div", {}, el("h1", {}, "Workbooks"),
    el("p", { class: "sub" }, "Excel stays the source of truth. The app re-reads a workbook whenever it is saved, even while it is open in Excel."),
    el("div", { class: "row", style: "margin-bottom:16px" }, el("label", {}, "Add a workbook", pathIn), el("button", { class: "btn pri", onclick: add }, "Add")),
    items,
    cmp ? el("div", { style: "margin:18px 0" }, el("h2", {}, "Compare workbooks"), el("div", { class: "tbl" }, el("table", {}, el("thead", {}, el("tr", {}, ["Workbook", "Production", "Employee wages", "Weeks", "Days"].map((h, i) => el("th", { class: i ? "num" : "" }, h)))),
      el("tbody", {}, cmp.map(c => el("tr", {}, el("td", {}, c.name), el("td", { class: "num" }, fmt(c.total_production)), el("td", { class: "num" }, fmt(c.total_employee_wages)),
        el("td", { class: "num" }, c.weeks), el("td", { class: "num" }, fmt(c.working_days, 1)))))))) : null,
    rep);
}
function reportView(r) {
  const k = r.row_kinds;
  return el("div", { class: "card", style: "margin-top:14px" }, el("h2", {}, "Parse report"),
    el("p", {}, `${r.sections} weekly sections, ${r.formulas} formulas, ${r.cached_error_cells} cells showing an Excel error (usually a division by zero days), ${r.rows_with_own_date} rows with their own date.`),
    el("p", { class: "muted" }, `Rows found: OB ${k.ob}, entry ${k.entry}, PC ${k.pc || 0}, waste ${k.waste || 0}, TOTAL ${k.total}, CB ${k.cb}, PRODN ${k.prodn}, Wages ${k.wages}, Days ${k.days || 0}, Avg pro ${k.avg_pro || 0}.`),
    r.warnings.length ? el("div", { class: "banner" }, el("strong", {}, "Warnings"), el("ul", {}, r.warnings.map(w => el("li", {}, w.message)))) : el("p", {}, "No warnings."),
    r.alias_suggestions.length ? el("div", { class: "banner info" }, "Possible same person: ", r.alias_suggestions.map(a => `${a.alias_norm} / ${a.canonical_norm}`).join("; "), ". Confirm in Weeks → Employees.") : null,
    el("p", { class: "muted" }, `Closing balance vs next opening balance differs in ${r.cb_to_next_ob_differences.length} case(s). This is only reported, never corrected.`),
    el("h2", {}, "Questions for the workbook owner"), el("ul", {}, r.unconfirmed_questions.map(q => el("li", {}, q))));
}
function historyView(h) {
  return el("div", { class: "card", style: "margin-top:14px" }, el("h2", {}, "Synchronisation history"),
    el("div", { class: "tbl" }, el("table", {}, el("thead", {}, el("tr", {}, ["When", "Source", "Changed", "Added", "Removed"].map(x => el("th", {}, x)))),
      el("tbody", {}, h.sync.map(s => el("tr", {}, el("td", {}, s.at.replace("T", " ")), el("td", {}, s.source), el("td", {}, s.summary.cells_changed ?? (s.summary.error ? "error" : "")), el("td", {}, s.summary.cells_added ?? ""), el("td", {}, s.summary.cells_removed ?? "")))))),
    el("h2", { style: "margin-top:16px" }, "Edits made in the app"),
    el("div", { class: "tbl" }, el("table", {}, el("thead", {}, el("tr", {}, ["When", "Cell", "Old", "New", "Result", "Detail"].map(x => el("th", {}, x)))),
      el("tbody", {}, h.edits.map(e => el("tr", {}, el("td", {}, e.at.replace("T", " ")), el("td", {}, e.cell), el("td", {}, e.old_value ?? ""), el("td", {}, e.new_value ?? ""), el("td", {}, e.status), el("td", {}, e.detail || "")))))));
}

/* ---------------------------------------------------------- settings */
async function vSettings() {
  const [st, bks, exps] = await Promise.all([api("GET", "/api/settings"), api("GET", "/api/backups" + (S.wid ? "?workbook_id=" + S.wid : "")), api("GET", "/api/exports")]);
  const f = { sync_interval_sec: st.sync_interval_sec, backup_keep: st.backup_keep, export_dir: st.export_dir };
  const field = (label, key, attrs) => el("label", {}, label, el("input", { ...attrs, value: f[key], oninput: e => { f[key] = attrs.type === "number" ? Number(e.target.value) : e.target.value; } }));
  const open = which => guard(async () => { const r = await api("POST", "/api/open-folder", { which }); toast(r.opened ? "Opened." : "Folder: " + r.path); });
  return el("div", {}, el("h1", {}, "Settings & Backups"),
    el("div", { class: "card", style: "margin-bottom:16px" }, el("div", { class: "row" },
      field("Check for Excel changes every (seconds)", "sync_interval_sec", { type: "number", min: 1, max: 600 }),
      field("Backups to keep per workbook", "backup_keep", { type: "number", min: 1, max: 1000 }),
      field("Export folder (blank = default)", "export_dir", { type: "text", style: "min-width:300px", placeholder: st.default_export_dir }),
      el("button", { class: "btn pri", onclick: guard(async () => { await api("PUT", "/api/settings", f); toast("Settings saved. The sync interval applies after the next check."); }) }, "Save")),
      el("p", { class: "muted" }, "Data folder: " + st.data_dir), el("p", { class: "muted" }, "Version " + st.version),
      el("div", { class: "row" }, el("button", { class: "btn", onclick: open("data") }, "Open data folder"), el("button", { class: "btn", onclick: open("exports") }, "Open exports"), el("button", { class: "btn", onclick: open("backups") }, "Open backups"),
        el("button", { class: "btn", onclick: guard(async () => { await api("POST", "/api/backups/database"); toast("Database backed up."); render(); }) }, "Back up the app database"))),
    el("h2", {}, "Workbook backups"),
    el("div", { class: "tbl" }, el("table", {}, el("thead", {}, el("tr", {}, ["When", "Workbook", "Reason", "Kind", ""].map(h => el("th", {}, h)))),
      el("tbody", {}, bks.map(b => el("tr", {}, el("td", {}, b.at.replace("T", " ")), el("td", {}, b.workbook_id ?? ""), el("td", {}, b.reason), el("td", {}, b.kind),
        el("td", {}, b.kind === "workbook" ? el("button", { class: "btn sm", onclick: guard(async () => { if (confirm("Restore this backup over the workbook? The current file is backed up first.")) { await api("POST", `/api/backups/${b.id}/restore`); toast("Backup restored."); poll(); render(); } }) }, "Restore") : "")))))),
    el("h2", { style: "margin-top:18px" }, "Exports"),
    el("div", { class: "tbl" }, el("table", {}, el("thead", {}, el("tr", {}, ["When", "Type", "File", ""].map(h => el("th", {}, h)))),
      el("tbody", {}, exps.map(x => el("tr", {}, el("td", {}, x.at.replace("T", " ")), el("td", {}, x.kind), el("td", {}, x.path), el("td", {}, el("a", { href: `/api/exports/${x.id}/download` }, "Download"))))))));
}

/* -------------------------------------------------------------- boot */
$("#wbSel").addEventListener("change", e => {
  if (!confirmLeave()) { renderTop(); $("#wbSel").value = S.wid || ""; return; }
  S.wid = e.target.value ? Number(e.target.value) : null; S.week = null; render(); renderTop();
});
$("#refresh").addEventListener("click", guard(async () => {
  if (!confirmLeave()) return;
  for (const w of (S.wid ? workbooks().filter(x => x.id === S.wid) : workbooks())) await api("POST", `/api/workbooks/${w.id}/refresh`);
  toast("Re-read from Excel."); await poll(); render();
}));
window.addEventListener("beforeunload", e => { if (dirty()) { e.preventDefault(); e.returnValue = ""; } });
buildNav();
poll().then(() => { if (!S.wid && workbooks().length === 1) S.wid = workbooks()[0].id; renderTop(); render(); });
setInterval(poll, 3000);
