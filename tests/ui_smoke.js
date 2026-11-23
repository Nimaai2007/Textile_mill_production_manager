/* Optional browser-level smoke test of the UI (jsdom, no real browser needed).
 *   1. python -m app --port 8799 --no-browser --data-dir /tmp/uitest-data
 *   2. copy the reference workbook to /tmp/uitest/wb.xlsx
 *   3. npm install jsdom && node tests/ui_smoke.js
 * It registers the workbook, adds an entry through the strip, saves, and checks every mode. Use a COPY of the workbook. */
const { JSDOM, VirtualConsole } = require("jsdom");
const base = "http://127.0.0.1:8799/";
const errors = [];
const vc = new VirtualConsole();
vc.on("jsdomError", e => errors.push("jsdomError: " + (e.detail || e.message)));
const sleep = ms => new Promise(r => setTimeout(r, ms));
const ok = (c, m) => console.log((c ? "PASS " : "FAIL ") + m);
(async () => {
  const dom = await JSDOM.fromURL(base, { runScripts: "dangerously", resources: "usable", pretendToBeVisual: true, virtualConsole: vc,
    beforeParse(w) { w.fetch = (u, o) => fetch(new URL(u, base), o); w.confirm = () => true; w.HTMLElement.prototype.scrollIntoView = () => {}; } });
  const w = dom.window, d = w.document, $ = s => d.querySelector(s), $$ = s => [...d.querySelectorAll(s)];
  const fire = (el, type, init) => el.dispatchEvent(new w.Event(type, { bubbles: true, ...init }));
  await sleep(1200);
  ok($$("#nav button").length === 3 && $$("#nav button").map(b => b.textContent).join("|") === "Weeks|Workbooks|Settings & Backups", "nav is Weeks | Workbooks | Settings & Backups (Overview, Entries, Analytics, Employees tabs gone)");
  $("#nav button:nth-child(2)").click(); await sleep(500);
  $("#main input[type=text]").value = "/tmp/uitest/wb.xlsx";
  $$("#main button").find(b => b.textContent === "Add").click(); await sleep(2500);
  $("#nav button:nth-child(1)").click(); await sleep(1500);
  ok($$(".seg button").map(b => b.textContent).join("|") === "Week sheet|Find & Export|Employees", "Weeks tab has the three modes");
  ok(/Week 54/.test($(".toolbar h2").textContent), "opens on the latest week: " + $(".toolbar h2").textContent);
  const pcInputs = $$("tr.k-pc td.edit input").length, cbInputs = $$("tr.k-cb td.edit input").length, wasteInputs = $$("tr.k-waste td.edit input").length;
  ok(pcInputs >= 5 && cbInputs >= 5 && wasteInputs >= 5, `pc / waste / CB rows are editable inputs (pc ${pcInputs}, waste ${wasteInputs}, CB ${cbInputs})`);
  ok($$("tr.k-total td.edit").length === 0 && $$("tr.k-prodn td.edit").length === 0, "TOTAL / PRODN rows are not editable");
  // ---- Add entry strip
  const stripInputs = $$(".strip .sf input[type=text]");
  ok(stripInputs.length === 5, "strip has one field per employee column in the sheet's order: " + $$(".strip .sf").map(l => l.firstChild.textContent).join(", "));
  const jothi = stripInputs[3]; jothi.value = "12.5"; fire(jothi, "input");
  const girija = stripInputs[4]; girija.value = "7.25"; fire(girija, "input");
  const dateIn = $(".strip input[type=date]"); dateIn.value = "2026-11-21"; fire(dateIn, "change");
  await sleep(900);
  const staged = $$("td.strip-staged");
  ok(staged.length >= 3, "values + date label staged in the grid in green (" + staged.length + " cells)");
  ok(!$("#savebar").hidden && /2 cells changed/.test($("#savetext").textContent), "save bar: " + $("#savetext").textContent);
  const prev = $$("td.calc.prev");
  ok(prev.length >= 2, "totals recalculated live before saving: " + prev.slice(0, 4).map(t => t.dataset.coord + "=" + t.textContent).join(", "));
  const labelTd = $$("td.lab.strip-staged")[0]; ok(labelTd && labelTd.textContent === "21.11.26", "date label shown in workbook format d.m.yy: " + (labelTd && labelTd.textContent));
  // ---- direct edit + discard
  const pcInp = $$("tr.k-pc td.edit input")[0]; const before = pcInp.value; pcInp.value = "4"; fire(pcInp, "input");
  ok(pcInp.closest("td").classList.contains("staged"), "direct edit in a pc cell stages it (amber)");
  const bad = $$("tr.k-pc td.edit input")[1]; bad.value = "abc"; fire(bad, "input");
  ok(bad.closest("td").classList.contains("bad"), "non-numeric input is flagged");
  pcInp.dispatchEvent(new w.KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
  ok(pcInp.value === before && !pcInp.closest("td").classList.contains("staged"), "Escape reverts a cell");
  bad.value = ""; fire(bad, "input");
  // ---- save with Enter in the strip
  jothi.dispatchEvent(new w.KeyboardEvent("keydown", { key: "Enter", bubbles: true })); await sleep(3500);
  ok(/Saved to Excel: 3 cell/.test($("#toast").textContent) || /Saved to Excel/.test($("#toast").textContent), "toast: " + $("#toast").textContent);
  const ins = $$("tr.k-entry td.edit input").map(i => i.value);
  ok(ins.includes("12.5") && ins.includes("7.25"), "saved values now appear as normal sheet cells");
  ok($("#savebar").hidden, "save bar hidden after saving");
  // ---- find mode and jump
  $$(".seg button")[1].click(); await sleep(1200);
  ok($$(".card .k").length === 6 && $$("tbody tr.click").length > 0, "Find & Export shows stats + results + exports: " + $$("#main .btn").map(b => b.textContent).filter(t => /Export/.test(t)).join(" / "));
  $$("tbody tr.click")[5].click(); await sleep(1500);
  ok($$(".seg button")[0].classList.contains("on") && $$(".flash").length === 1, "clicking a result opens that cell in the week sheet and highlights it");
  // ---- employees mode
  $$(".seg button")[2].click(); await sleep(900);
  ok($$("#main tbody tr.click").length >= 5, "Employees mode lists employees (" + $$("#main tbody tr.click").length + ")");
  $$("#main tbody tr.click")[0].click(); await sleep(900);
  ok($$("#main svg.chart").length === 1, "employee history chart renders");
  // header click from the sheet opens employee
  $$(".seg button")[0].click(); await sleep(900);
  $$("th.emp")[0].click(); await sleep(900);
  ok($$(".seg button")[2].classList.contains("on"), "clicking an employee column header opens that employee");
  console.log("errors:", errors.length ? errors : "none");
  process.exit(0);
})().catch(e => { console.log("FAILED", e); process.exit(1); });
