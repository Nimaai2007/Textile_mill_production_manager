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
  if (!r.ok) throw new Error((data && (data.detail && (data.detail.message || JSON.stringify(data.detail)))) || r.statusText);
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
const guard = fn => async (...a) => { try { return await fn(...a); } catch (e) { toast(e.message, true); } };

const ICON = {
  weeks: "M5 4h14v16H5zM5 9h14M9 4v16",
  workbooks: "M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z",
  settings: "M12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6M19 12a7 7 0 0 0-.1-1.2l2-1.5-2-3.4-2.3.9a7 7 0 0 0-2-1.2L14.3 3h-4l-.4 2.6a7 7 0 0 0-2 1.2l-2.3-.9-2 3.4 2 1.5A7 7 0 0 0 5 12c0 .4 0 .8.1 1.2l-2 1.5 2 3.4 2.3-.9a7 7 0 0 0 2 1.2l.4 2.6h4l.4-2.6a7 7 0 0 0 2-1.2l2.3.9 2-3.4-2-1.5c.1-.4.1-.8.1-1.2",
};
const NAV = [["weeks", "Weeks"], ["workbooks", "Workbooks"], ["settings", "Settings & Backups"]];

const S = {
  view: "weeks", mode: "sheet", wid: null, status: null, week: null, emp: null, weekSearch: "",
  stage: new Map(),                         // "row|col" -> {row, col, value | text, strip}
  strip: { date: "", vals: {} },
  f: { dateFrom: "", dateTo: "", weeks: "", emps: [], kinds: [], vmin: "", vmax: "", rmin: "", rmax: "", text: "" },
  sort: { key: null, dir: 1 }, lastExport: null, report: null, highlight: null, focusKey: null,
};
const workbooks = () => (S.status ? S.status.workbooks : []);
const curWid = () => S.wid || (workbooks()[0] && workbooks()[0].id) || null;
const baseF = () => (S.wid ? { workbook_ids: [S.wid] } : {});
const dirty = () => S.stage.size > 0;
function confirmLeave() {
  if (!dirty()) return true;
  if (!confirm(`You have ${S.stage.size} unsaved change(s). Discard them?`)) return false;
  S.stage.clear(); S.strip = { date: "", vals: {} };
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

/* ---- sheet mode: the workbook, week by week, editable like Excel */
const NUM = /^-?(\d+\.?\d*|\.\d+)$/;
const fmtDate = iso => { const [y, m, d] = iso.split("-"); return `${+d}.${+m}.${y.slice(2)}`; };
let previewTimer, previewSeq = 0;

async function sheetMode() {
  const wid = curWid();
  const list = await api("GET", "/api/weeks?workbook_id=" + wid);
  if (!list.length) return el("div", { class: "empty" }, "No weekly sections were found in this workbook.");
  if (!S.week || !list.some(w => w.id === S.week)) S.week = list[list.length - 1].id;
  const grid = await api("GET", "/api/weeks/" + S.week);
  S.grid = grid;
  const idx = list.findIndex(w => w.id === S.week);
  const goWeek = id => { if (!confirmLeave()) return; S.week = id; render(); };
  const q = S.weekSearch.trim().toLowerCase();
  const shown = list.filter(w => !q || `week ${w.seq} ${w.label_raw}`.toLowerCase().includes(q));
  const side = el("div", { class: "weeklist" },
    el("input", { class: "search", type: "search", placeholder: "Find a week…", value: S.weekSearch, "aria-label": "Find a week", "data-key": "weekSearch",
      oninput: e => { S.weekSearch = e.target.value; S.focusKey = "weekSearch"; render(); } }),
    shown.map(w => el("button", { class: w.id === S.week ? "on" : "", onclick: () => goWeek(w.id) },
      `Week ${w.seq}`, el("small", {}, w.label_raw + (w.date_status === "warn" || w.date_status === "invalid" ? "  ⚠" : "")),
      w.production != null ? el("small", {}, "Production ", el("b", {}, fmt(w.production))) : null)));
  const s = grid.section;
  const toolbar = el("div", { class: "toolbar" },
    el("button", { class: "btn sm", disabled: idx <= 0, onclick: () => goWeek(list[idx - 1].id), "aria-label": "Previous week" }, "‹ Prev"),
    el("h2", {}, `Week ${s.seq}: ${s.label_raw}`),
    el("button", { class: "btn sm", disabled: idx >= list.length - 1, onclick: () => goWeek(list[idx + 1].id), "aria-label": "Next week" }, "Next ›"),
    el("button", { class: "btn sm", disabled: idx >= list.length - 1, onclick: () => goWeek(list[list.length - 1].id) }, "Latest"));
  const savebar = el("div", { class: "savebar", id: "savebar", hidden: true },
    el("span", { id: "savetext" }),
    el("span", { class: "row" }, el("button", { class: "btn", onclick: () => { S.stage.clear(); S.strip = { date: "", vals: {} }; render(); } }, "Discard"),
      el("button", { class: "btn pri", onclick: saveStaged }, "Save to Excel")));
  const out = el("div", { class: "split" }, side, el("div", {},
    toolbar, dateFix(s),
    el("p", { class: "sub", style: "margin-bottom:10px" }, "Click any white cell and type, like Excel. Tab moves right, Enter moves down. Totals recalculate as you type; nothing is written until you press Save to Excel."),
    stripCard(grid), renderGrid(grid), savebar));
  return out;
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
function stripCard(grid) {
  S.stripEls = {};
  const free = col => grid.rows.filter(r => r.kind === "entry" && r.cells[col] && r.cells[col].editable && r.cells[col].v == null).length;
  const fields = grid.columns.map(c => {
    const inp = el("input", { type: "text", inputmode: "decimal", placeholder: "—", autocomplete: "off", "aria-label": `New entry for ${c.employee}`, value: S.strip.vals[c.col] || "",
      oninput: e => { S.strip.vals[c.col] = e.target.value; applyStrip(); },
      onkeydown: e => { if (e.key === "Enter") { e.preventDefault(); saveStaged(); } } });
    S.stripEls[c.col] = inp;
    const n = free(c.col);
    return el("label", { class: "sf" }, c.employee, inp, el("small", { class: n ? "" : "warn" }, n ? `${n} free` : "column full"));
  });
  const date = el("input", { type: "date", value: S.strip.date, "aria-label": "Entry date", onchange: e => { S.strip.date = e.target.value; applyStrip(); } });
  return el("div", { class: "card strip" },
    el("div", { class: "strip-h" }, el("strong", {}, "Add entry"),
      el("span", { class: "muted" }, "Type a value per employee. Each lands in that employee's next free entry cell, in the same format as the rest of the sheet. Enter saves.")),
    el("div", { class: "row" }, el("label", { class: "sf" }, "Date (optional)", date), fields,
      el("button", { class: "btn", onclick: () => { clearStrip(); } }, "Clear")));
}
function renderGrid(grid) {
  S.inputs = new Map(); S.calc = new Map(); S.labelTd = new Map(); S.rowObj = new Map();
  const cols = grid.columns.map(c => c.col), all = [...cols, ...grid.extra_columns];
  const head = el("tr", {}, el("th", {}, "Row"),
    grid.columns.map(c => el("th", { class: "num emp", title: "Open this employee's history", onclick: () => { if (!confirmLeave()) return; S.emp = c.employee_id; S.mode = "employees"; render(); } }, c.employee)),
    grid.extra_columns.map(() => el("th", {}, "")));
  const body = grid.rows.map(r => {
    S.rowObj.set(r.row, r);
    const lab = el("td", { class: "lab" }, r.label || r.entry_date || "", !r.label && !r.entry_date && r.kind === "entry" ? el("span", { class: "muted" }, "entry " + r.entry_index) : null);
    lab.dataset.orig = lab.textContent;
    S.labelTd.set(r.row, lab);
    return el("tr", { class: "k-" + r.kind }, lab, all.map(col => {
      const c = r.cells[col];
      if (!c) return el("td", {});
      const coord = col + r.row;
      if (c.editable) {
        const inp = el("input", { type: "text", inputmode: "decimal", autocomplete: "off", value: disp(c.v), "aria-label": `${r.label || r.kind} ${coord}` });
        inp.dataset.row = r.row; inp.dataset.col = col; inp.dataset.orig = c.v == null ? "" : String(c.v);
        inp.addEventListener("input", () => onCellInput(inp));
        inp.addEventListener("focus", () => inp.select());
        inp.addEventListener("keydown", e => cellKey(e, inp));
        S.inputs.set(`${r.row}|${col}`, inp);
        return el("td", { class: "edit" }, inp);
      }
      const text = c.err ? "—" : c.v != null ? fmt(c.v) : (c.t || "");
      const td = el("td", { class: "num" + (c.f ? " calc" : "") + (c.err ? " err" : ""), title: c.f || c.err || "", "data-coord": coord }, text);
      td.dataset.orig = text;
      if (c.f) S.calc.set(coord, td);
      return td;
    }));
  });
  return el("div", { class: "tbl" }, el("table", { class: "ledger" }, el("thead", {}, head), el("tbody", {}, body)));
}
function onCellInput(inp) {
  const row = +inp.dataset.row, col = inp.dataset.col, key = `${row}|${col}`, td = inp.closest("td");
  const raw = inp.value.trim().replace(/,/g, "");
  const orig = inp.dataset.orig === "" ? null : Number(inp.dataset.orig);
  if (raw !== "" && !NUM.test(raw)) { td.classList.add("bad"); return; }
  td.classList.remove("bad", "strip-staged");
  const val = raw === "" ? null : Number(raw);
  if ((val === null && orig === null) || (val !== null && orig !== null && Math.abs(val - orig) < 1e-9)) { S.stage.delete(key); td.classList.remove("staged"); }
  else { S.stage.set(key, { row, col, value: val, strip: false }); td.classList.add("staged"); }
  updateBar(); schedulePreview();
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
function revertCell(e) {
  if (e.col === "B") { const td = S.labelTd.get(e.row); if (td) { td.textContent = td.dataset.orig; td.classList.remove("strip-staged"); } return; }
  const inp = S.inputs.get(`${e.row}|${e.col}`);
  if (!inp) return;
  inp.value = inp.dataset.orig === "" ? "" : disp(Number(inp.dataset.orig));
  inp.closest("td").classList.remove("staged", "strip-staged", "bad");
}
function applyStrip() {
  for (const [k, e] of [...S.stage]) if (e.strip) { S.stage.delete(k); revertCell(e); }
  const usedRows = new Set();
  for (const c of S.grid.columns) {
    const raw = (S.strip.vals[c.col] || "").trim().replace(/,/g, ""), field = S.stripEls[c.col];
    field.classList.remove("bad"); field.title = "";
    if (!raw) continue;
    if (!NUM.test(raw)) { field.classList.add("bad"); continue; }
    const target = S.grid.rows.find(r => r.kind === "entry" && r.cells[c.col] && r.cells[c.col].editable && r.cells[c.col].v == null && !S.stage.has(`${r.row}|${c.col}`));
    if (!target) { field.classList.add("bad"); field.title = "No free entry cell left in this column. Insert a row in Excel."; continue; }
    const inp = S.inputs.get(`${target.row}|${c.col}`);
    inp.value = raw;
    inp.closest("td").classList.add("strip-staged");
    S.stage.set(`${target.row}|${c.col}`, { row: target.row, col: c.col, value: Number(raw), strip: true });
    usedRows.add(target.row);
  }
  if (S.strip.date) {
    const text = fmtDate(S.strip.date);
    for (const row of usedRows) {
      const r = S.rowObj.get(row);
      if (r && !r.label && !r.entry_date) {
        S.stage.set(`${row}|B`, { row, col: "B", text, strip: true });
        const td = S.labelTd.get(row); td.textContent = text; td.classList.add("strip-staged");
      }
    }
  }
  updateBar(); schedulePreview();
}
function clearStrip() {
  for (const [k, e] of [...S.stage]) if (e.strip) { S.stage.delete(k); revertCell(e); }
  S.strip = { date: "", vals: {} };
  for (const inp of Object.values(S.stripEls || {})) { inp.value = ""; inp.classList.remove("bad"); }
  const d = $(".strip input[type=date]"); if (d) d.value = "";
  updateBar(); schedulePreview();
}
function updateBar() {
  const bar = $("#savebar"); if (!bar) return;
  const n = S.stage.size;
  bar.hidden = n === 0;
  const cells = [...S.stage.values()].filter(e => e.text == null).length;
  $("#savetext").textContent = `${cells} cell${cells === 1 ? "" : "s"} changed` + (n > cells ? ` · ${n - cells} date label${n - cells === 1 ? "" : "s"}` : "") + ". Not saved to Excel yet.";
}
function schedulePreview() { clearTimeout(previewTimer); previewTimer = setTimeout(runPreview, 220); }
async function runPreview() {
  const edits = [...S.stage.values()].filter(e => e.text == null).map(e => ({ row: e.row, col: e.col, value: e.value }));
  const my = ++previewSeq;
  let changes = [];
  if (edits.length) {
    try { changes = (await api("POST", "/api/preview", { workbook_id: curWid(), edits })).changes; } catch (_) { return; }
  }
  if (my !== previewSeq || !S.calc) return;
  const by = Object.fromEntries(changes.map(c => [c.coord, c]));
  for (const [coord, td] of S.calc) {
    const c = by[coord];
    if (c) { td.textContent = c.err ? "—" : fmt(c.v); td.classList.add("prev"); td.title = "Recalculated preview (not saved yet)"; }
    else if (td.classList.contains("prev")) { td.textContent = td.dataset.orig; td.classList.remove("prev"); }
  }
}
const saveStaged = guard(async () => {
  if (!dirty()) { toast("Nothing to save."); return; }
  const edits = [...S.stage.values()].map(e => e.text != null ? { row: e.row, col: e.col, text: e.text } : { row: e.row, col: e.col, value: e.value });
  const r = await api("PUT", "/api/cells", { workbook_id: curWid(), edits });
  S.stage.clear(); S.strip = { date: "", vals: {} };
  toast(r.queued ? r.message : `Saved to Excel: ${r.cells_written} cell(s)` + (r.cells_created ? `, ${r.cells_created} created in the sheet's format` : "") + ". Totals updated.");
  await poll(); render();
});

/* ---- find & export mode (filters, live calculations, exports) */
function parseWeeks(s) {
  const out = [];
  for (const part of s.split(",").map(x => x.trim()).filter(Boolean)) {
    const m = part.match(/^(\d+)\s*-\s*(\d+)$/);
    if (m) for (let i = +m[1]; i <= +m[2] && out.length < 500; i++) out.push(i);
    else if (/^\d+$/.test(part)) out.push(+part);
  }
  return out;
}
const KINDS = ["prodn", "wages", "days", "entry", "ob", "cb", "pc", "waste", "total", "summary", "ratio", "avg_pro", "avg_wage_per_day", "note"];
function filtersFromUI() {
  const f = S.f, o = baseF();
  if (f.dateFrom) o.date_from = f.dateFrom;
  if (f.dateTo) o.date_to = f.dateTo;
  const w = parseWeeks(f.weeks); if (w.length) o.seqs = w;
  if (f.emps.length) o.employee_ids = f.emps.map(Number);
  if (f.kinds.length) o.kinds = f.kinds;
  if (f.vmin !== "") o.value_min = Number(f.vmin);
  if (f.vmax !== "") o.value_max = Number(f.vmax);
  if (f.rmin !== "") o.row_min = Number(f.rmin);
  if (f.rmax !== "") o.row_max = Number(f.rmax);
  if (f.text) o.text = f.text;
  return o;
}
let debounce;
function filterForm(emps, onChange) {
  const f = S.f, ch = key => { S.focusKey = key; clearTimeout(debounce); debounce = setTimeout(onChange, 250); };
  const inp = (label, key, attrs = {}) => el("label", {}, label, el("input", { ...attrs, "data-key": key, value: f[key], oninput: e => { f[key] = e.target.value; ch(key); } }));
  const multi = (label, key, options) => el("label", {}, label, el("select", { multiple: true, size: 4, "data-key": key, onchange: e => { f[key] = [...e.target.selectedOptions].map(o => o.value); ch(key); } },
    options.map(([v, t]) => el("option", { value: v, selected: f[key].includes(String(v)) }, t))));
  return el("div", { class: "card", style: "margin-bottom:14px" }, el("div", { class: "row" },
    inp("From", "dateFrom", { type: "date" }), inp("To", "dateTo", { type: "date" }),
    inp("Week numbers", "weeks", { placeholder: "e.g. 1-5, 9" }),
    multi("Employees", "emps", emps.map(e => [String(e.id), e.display_name])),
    multi("Cell type", "kinds", KINDS.map(k => [k, k])),
    inp("Value from", "vmin", { type: "number", step: "any" }), inp("Value to", "vmax", { type: "number", step: "any" }),
    inp("Excel row from", "rmin", { type: "number" }), inp("Excel row to", "rmax", { type: "number" }),
    inp("Search text", "text", { placeholder: "notes, labels" }),
    el("button", { class: "btn", onclick: () => { Object.assign(S.f, { dateFrom: "", dateTo: "", weeks: "", emps: [], kinds: [], vmin: "", vmax: "", rmin: "", rmax: "", text: "" }); render(); } }, "Reset")));
}
const statCards = st => el("div", { class: "grid cards", style: "margin-bottom:14px" },
  ["sum", "average", "min", "max", "count", "median"].map(k => card(k.toUpperCase(), k === "count" ? fmt(st[k], 0) : fmt(st[k]))));
async function findMode() {
  const emps = (await api("GET", "/api/employees")).employees;
  const filters = filtersFromUI();
  const res = await api("POST", "/api/query", { filters, limit: 500 });
  const exp = kind => guard(async () => {
    const r = await api("POST", "/api/export/" + kind, { filters, workbook_id: kind === "workbook" ? curWid() : (S.wid || null) });
    S.lastExport = r; toast("Export saved: " + r.path); render();
  });
  const rows = res.rows.slice();
  if (S.sort.key) rows.sort((a, b) => ((a[S.sort.key] ?? "") > (b[S.sort.key] ?? "") ? 1 : -1) * S.sort.dir);
  const th = (label, key, num) => el("th", { class: num ? "num" : "", onclick: () => { S.sort = { key, dir: S.sort.key === key ? -S.sort.dir : 1 }; render(); } }, label);
  const jump = r => () => { if (!confirmLeave()) return; S.wid = r.workbook_id; S.week = r.section_id; S.mode = "sheet"; S.highlight = { row: r.row, col: r.col }; renderTop(); render(); };
  return el("div", {},
    el("p", { class: "sub" }, "Combine filters to find exact cells and see the calculations for the result. Click a row to open it in the week sheet. Exports are always new files; your workbook is never changed."),
    filterForm(emps, render), statCards(res.stats),
    el("div", { class: "row", style: "margin-bottom:12px" },
      el("button", { class: "btn pri", onclick: exp("filtered") }, "Export filtered data"),
      el("button", { class: "btn", onclick: exp("summary") }, "Export summary report"),
      el("button", { class: "btn", onclick: exp("workbook") }, "Export complete workbook"),
      el("span", { class: "muted" }, `${fmt(res.total, 0)} matching cells` + (res.total > 500 ? " (first 500 shown)" : ""))),
    S.lastExport ? el("div", { class: "banner info" }, "Last export: ", el("a", { href: `/api/exports/${S.lastExport.id}/download` }, "download"), "  ·  " + S.lastExport.path) : null,
    el("div", { class: "tbl" }, el("table", {}, el("thead", {}, el("tr", {}, th("Workbook", "workbook"), th("Week", "week_no", true), th("Week label", "week_label"),
      th("Employee", "employee"), th("Type", "kind"), th("Row label", "row_label"), th("Value", "value_num", true), th("Text", "value_text"), th("Cell", "cell"))),
      el("tbody", {}, rows.map(r => el("tr", { class: "click", title: "Open in the week sheet", onclick: jump(r) }, el("td", {}, r.workbook), el("td", { class: "num" }, r.week_no), el("td", {}, r.week_label), el("td", {}, r.employee || ""),
        el("td", {}, r.kind), el("td", {}, r.row_label), el("td", { class: "num" }, r.value_num != null ? fmt(r.value_num) : r.cached_error ? "—" : ""),
        el("td", {}, r.value_text || ""), el("td", {}, r.cell)))))));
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
    cmp ? el("div", { style: "margin:18px 0" }, el("h2", {}, "Compare workbooks"), el("div", { class: "tbl" }, el("table", {}, el("thead", {}, el("tr", {}, ["Workbook", "Production", "Employee wages", "Weekly wage total", "Weeks", "Days"].map((h, i) => el("th", { class: i ? "num" : "" }, h)))),
      el("tbody", {}, cmp.map(c => el("tr", {}, el("td", {}, c.name), el("td", { class: "num" }, fmt(c.total_production)), el("td", { class: "num" }, fmt(c.total_employee_wages)),
        el("td", { class: "num" }, fmt(c.weekly_wage_total_as_in_excel)), el("td", { class: "num" }, c.weeks), el("td", { class: "num" }, fmt(c.working_days, 1)))))))) : null,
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
