/* Optional browser-level smoke test of the UI (jsdom, no real browser needed).
 *   1. python -m app --port 8799 --no-browser --data-dir /tmp/uitest/data
 *   2. copy the reference workbook to /tmp/uitest/wb.xlsx
 *   3. npm install jsdom && node tests/ui_smoke.js
 * It registers the workbook, adds a new week with Add Entry, types entries, checks the live totals, saves,
 * and exercises the export-folder validation. Use a COPY of the workbook. */
const { JSDOM, VirtualConsole } = require("jsdom");
const base = "http://127.0.0.1:8799/";
const errors = [];
const vc = new VirtualConsole();
vc.on("jsdomError", e => errors.push("jsdomError: " + (e.detail || e.message)));
const sleep = ms => new Promise(r => setTimeout(r, ms));
let fails = 0;
const ok = (c, m) => { if (!c) fails++; console.log((c ? "PASS " : "FAIL ") + m); };
(async () => {
  const dom = await JSDOM.fromURL(base, { runScripts: "dangerously", resources: "usable", pretendToBeVisual: true, virtualConsole: vc,
    beforeParse(w) { w.fetch = (u, o) => fetch(new URL(u, base), o); w.confirm = () => true; w.HTMLElement.prototype.scrollIntoView = () => {}; } });
  const w = dom.window, d = w.document, $ = s => d.querySelector(s), $$ = s => [...d.querySelectorAll(s)];
  const fire = (el, type) => el.dispatchEvent(new w.Event(type, { bubbles: true }));
  const toast = () => $("#toast").textContent;
  await sleep(1200);
  $("#nav button:nth-child(2)").click(); await sleep(500);
  $("#main input[type=text]").value = "/tmp/uitest/wb.xlsx";
  $$("#main button").find(b => b.textContent === "Add").click(); await sleep(2500);
  $("#nav button:nth-child(1)").click(); await sleep(1500);

  ok(!$(".strip"), "the crossed-out 'Add entry' strip is gone");
  ok(/Week 54/.test($(".toolbar h2").textContent), "opens on the latest week: " + $(".toolbar h2").textContent);
  const addBtn = $("button.addweek");
  ok(addBtn && /Add Entry/.test(addBtn.textContent), "'Add Entry' button sits under the week list: " + (addBtn && addBtn.textContent));
  ok($("#saveBtn") && $("#saveBtn").disabled, "Save to Excel button is always visible (disabled until there are changes)");

  // ---- Add Entry -> dialog -> new empty week
  addBtn.click(); await sleep(900);
  const modal = $(".modal");
  ok(!!modal && /new week/i.test(modal.textContent), "dialog opens");
  const dates = $$(".modal input[type=date]").map(i => i.value);
  ok(dates.join() === "2026-11-14,2026-11-20", "dates default to the 7 days after the last week: " + dates.join(" to "));
  const startIn = $$(".modal input[type=date]")[0]; startIn.value = "2026-11-15"; fire(startIn, "change");
  ok($$(".modal input[type=date]")[1].value === "2026-11-21", "changing the start moves the end by 6 days");
  startIn.value = "2026-11-14"; fire(startIn, "change");
  $$(".modal button").find(b => b.textContent === "Create week").click(); await sleep(4000);
  ok(!$(".modal"), "dialog closes");
  ok(/Week 55: 14\.11\.26 to 20\.11\.26/.test($(".toolbar h2").textContent), "new week is selected: " + $(".toolbar h2").textContent);
  ok($$(".weeklist button").some(b => /Week 55/.test(b.textContent)), "new week appears in the list");
  ok(/Week 55 \(14\.11\.26 to 20\.11\.26\) added/.test(toast()) || /added to the Excel file/.test(toast()), "toast: " + toast().slice(0, 90));
  const headers = $$("th.emp").map(t => t.textContent).join(",");
  ok(headers === "Leela,Pechi,Aseena,Jothi,Girija", "same employee columns as the previous week: " + headers);
  ok($$("tr.k-entry td.edit input").every(i => i.value === "") && $$("tr.k-ob td.edit input").every(i => i.value === ""), "all entry/OB cells are empty");
  ok($$("tr.k-total, tr.k-prodn, tr.k-wages, tr.k-days, tr.k-avg_pro").length >= 5, "TOTAL / CB / PRODN / Wages / Days / Avg pro rows are all there");

  // ---- type entries, live totals, save
  const entries = $$("tr.k-entry td.edit input");
  const obIn = $$("tr.k-ob td.edit input")[0];
  entries[0].value = "40"; fire(entries[0], "input");
  entries[5].value = "52.5"; fire(entries[5], "input");   // second row, first employee (5 employee columns)
  obIn.value = "10"; fire(obIn, "input");
  await sleep(900);
  ok(!$("#saveBtn").disabled && /3 cells changed/.test($("#savetext").textContent), "Save button enables: " + $("#savetext").textContent);
  const prev = $$("tr.k-total td.calc.prev").map(t => t.textContent);
  ok(prev.includes("102.5"), "TOTAL recalculates live before saving (10 + 40 + 52.5): " + prev.join(","));
  $("#saveBtn").click(); await sleep(3500);
  ok(/Saved to Excel: 3 cell/.test(toast()), "toast: " + toast());
  ok($("#savebar").hidden && $("#saveBtn").disabled, "save controls reset after saving");
  ok($$("tr.k-total td.calc").map(t => t.textContent).includes("102.5"), "saved TOTAL now comes from the Excel file: 102.5");

  // ---- adding yet another week works after this one has entries; a second empty one is refused
  $("button.addweek").click(); await sleep(900);
  $$(".modal button").find(b => b.textContent === "Create week").click(); await sleep(4000);
  ok(/Week 56/.test($(".toolbar h2").textContent), "week 56 created: " + $(".toolbar h2").textContent);
  $("button.addweek").click(); await sleep(900);
  ok(/still empty/.test($(".modal").textContent) && $$(".modal button").find(b => b.textContent === "Create week").disabled, "adding another week while the latest is empty is blocked with an explanation");
  $$(".modal button").find(b => b.textContent === "Cancel").click(); await sleep(200);
  ok(!$(".modal"), "Cancel closes the dialog");

  // ---- the reported crash: export folder set to a file
  $("#nav button:nth-child(3)").click(); await sleep(1200);
  const folderIn = $$("#main input[type=text]")[0];
  folderIn.value = "/tmp/uitest/wb.xlsx"; fire(folderIn, "input");
  $$("#main button").find(b => b.textContent === "Save").click(); await sleep(900);
  ok(/file, not a folder/.test(toast()), "bad export folder is rejected with a readable message: " + toast().slice(0, 80));
  folderIn.value = "/tmp/uitest/My Exports"; fire(folderIn, "input");
  $$("#main button").find(b => b.textContent === "Save").click(); await sleep(900);
  ok(/Settings saved/.test(toast()), "a real folder is accepted");
  console.log(fails ? `\n${fails} FAILED` : "\nALL PASSED", "| errors:", errors.length ? errors : "none");
  process.exit(fails ? 1 : 0);
})().catch(e => { console.log("FAILED", e); process.exit(1); });
