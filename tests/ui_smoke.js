/* Optional browser-level smoke test of the UI (jsdom, no real browser needed).
 *   1. python -m app --port 8799 --no-browser --data-dir /tmp/uitest/data
 *   2. copy the reference workbook to /tmp/uitest/wb.xlsx
 *   3. npm install jsdom && node tests/ui_smoke.js
 * It registers the workbook and exercises the Weeks workspace: year tabs, rate/count with live recalculation,
 * employees (+ / rename / x, similar-name check), Add Entry, a new year sheet, and Find & Export.
 * Use a COPY of the workbook. */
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
  const within = (root, sel) => [...root.querySelectorAll(sel)];
  const typeIn = (el, v) => { el.value = v; fire(el, "input"); };
  const toast = () => $("#toast").textContent;
  const click = (sel, text) => { const b = $$(sel).find(x => !text || x.textContent.trim() === text); if (!b) throw new Error("no button " + sel + " " + text); b.click(); };
  const stat = label => $$(".stat").find(s => s.querySelector(".k").textContent === label).querySelector(".v").textContent;
  const num = t => Number(t.replace(/[^0-9.\-]/g, ""));
  await sleep(1200);
  $("#nav button:nth-child(2)").click(); await sleep(500);
  $("#main input[type=text]").value = "/tmp/uitest/wb.xlsx";
  click("#main button", "Add"); await sleep(2500);
  $("#nav button:nth-child(1)").click(); await sleep(1800);

  // ---------- layout
  ok($$(".tab").map(t => t.textContent).join("|") === "Sheet154 wk|+ New year", "year sheet tabs: " + $$(".tab").map(t => t.textContent).join(" | "));
  ok(/Week 54/.test($(".toolbar h2").textContent), "opens on the latest week: " + $(".toolbar h2").textContent.replace(/\s+/g, " "));
  ok($$("th.tot").map(t => t.textContent).join(",") === "Total,Waste %", "total columns are labelled: " + $$("th.tot").map(t => t.textContent).join(","));
  const wagesCells = $$("tr.k-wages td").filter(td => td.classList.contains("num") && !td.classList.contains("edit"));
  const lastWages = $$("tr.k-wages td").slice(-2).map(t => t.textContent.trim());
  ok(lastWages.every(t => t === ""), "the struck-out weekly wage total and ratio cells are gone (wages row, right side): " + JSON.stringify(lastWages));
  ok(!$$("tr.k-prodn td").slice(-1)[0].textContent.trim(), "no ratio cell on the PRODN row");
  ok($$(".stat .k").map(k => k.textContent).join(",") === "Production,Waste,Waste %,Wages,Days", "summary card: " + $$(".stat").map(s => s.textContent).join(" | "));

  // ---------- week 26 has a waste % cell, check it against the summary maths
  $$(".weeklist button").find(b => /^Week 26/.test(b.textContent)).click(); await sleep(1200);
  const wasteRow = $("tr.k-waste"); const wp = wasteRow.querySelector("td.calc:last-child, td:last-child");
  const pctCell = $$("tr.k-waste td").filter(t => /%$/.test(t.textContent.trim()))[0];
  ok(pctCell && pctCell.textContent.trim() === "1.98 %", "week 26 waste % cell shows 1.98 %: " + (pctCell && pctCell.textContent));
  ok(stat("Waste %") === "1.98 %" && /^986\.94/.test(stat("Production")), "summary shows Waste % = Waste / Production x 100 = " + stat("Waste %") + " (production " + stat("Production") + ")");
  ok($$(".x").length === 0 && !$(".plus"), "older weeks keep their roster: no x / + controls");
  $$(".weeklist button").find(b => /^Week 54/.test(b.textContent)).click(); await sleep(1200);

  // ---------- count & rate
  const rateIn = $("input[aria-label='Rate per unit']"), countIn = $("input[aria-label='Yarn count']");
  ok(rateIn.value === "9" && /written inside/.test($(".rate p").textContent), "rate box shows 9, not yet linked");
  ok($$("#known-counts option").map(o => o.value).includes("30 S"), "known yarn counts offered: " + $$("#known-counts option").map(o => o.value + "=" + o.textContent).join(", "));
  const wagesBefore = num(stat("Wages"));
  typeIn(countIn, "30 S");
  ok(rateIn.value === "7", "choosing a known count fills in the rate it had (30 S -> 7)");
  typeIn(rateIn, "11.5"); typeIn(countIn, "40 S");
  await sleep(900);
  ok(!$("#savebar").hidden && /count \/ rate changed/.test($("#savetext").textContent), "save bar: " + $("#savetext").textContent);
  ok(Math.abs(num(stat("Wages")) - wagesBefore * 11.5 / 9) < 0.5, `wages recalculate live: ${wagesBefore} -> ${num(stat("Wages"))} (x11.5/9)`);
  click("#saveBtn"); await sleep(4000);
  ok(/rate linked/.test(toast()), "toast: " + toast());
  ok(/Wages = PRODN × rate/.test($(".rate p").textContent) && $("input[aria-label='Rate per unit']").value === "11.5" && $("input[aria-label='Yarn count']").value === "40 S", "rate and count now live in the sheet: " + $(".rate p").textContent);
  ok(Math.abs(num(stat("Wages")) - wagesBefore * 11.5 / 9) < 0.5, "wages from Excel after saving: " + stat("Wages"));

  // ---------- employees
  const heads = () => $$(".empname").map(b => b.textContent);
  ok(heads().join() === "Leela,Pechi,Aseena,Jothi,Girija" && $$(".x").length === 5 && !!$(".plus"), "employee names with x buttons and a + at the end: " + heads().join(", "));
  $(".plus").click(); await sleep(300);
  typeIn($(".modal input[type=text]"), "Leelaa"); click(".modal button", "Add employee"); await sleep(1500);
  ok(/very similar/.test($(".modal .banner").textContent) && $$(".modal .banner button").map(b => b.textContent).join("|") === "It's Leela|Add \"Leelaa\" as a new person", "similar-name check: " + $(".modal .banner").textContent.replace(/\s+/g, " ").slice(0, 90));
  click(".modal .banner button", "It's Leela"); await sleep(1500);
  ok(/already in this week/.test($(".modal .banner").textContent), "choosing the existing person is refused as a duplicate: " + $(".modal .banner").textContent.slice(0, 60));
  click(".modal .banner button", "Add \"Leelaa\" as a new person"); await sleep(4000);
  ok(!$(".modal") && heads().join() === "Leela,Pechi,Aseena,Jothi,Girija,Leelaa", "new person added as a column: " + heads().join(", "));
  ok($$("tr.k-entry td.edit").length > 0 && $$("tr.k-entry").every(tr => tr.querySelectorAll("td.edit").length === 6), "new column is editable like the others (6 input cells per entry row)");
  $$(".x")[5].click(); await sleep(300);
  ok(/Remove Leelaa/.test($(".modal h2").textContent), "remove asks for confirmation: " + $(".modal p").textContent.slice(0, 80));
  click(".modal button", "Remove"); await sleep(4000);
  ok(heads().join() === "Leela,Pechi,Aseena,Jothi,Girija", "removed again: " + heads().join(", "));
  $$(".empname")[1].click(); await sleep(300);
  typeIn($(".modal input[type=text]"), "Pechi Devi"); click(".modal button", "Rename"); await sleep(6000);
  ok(/Renamed in 54 header cells/.test(toast()) && heads()[1] === "Pechi Devi", "rename in all weeks: " + toast() + " -> " + heads().join(", "));

  // ---------- Add Entry (new week) in this sheet
  const e1 = $$("tr.k-entry td.edit input")[0]; typeIn(e1, "5"); typeIn($$("tr.k-ob td.edit input")[0], "1");
  await sleep(400); click("#saveBtn"); await sleep(3500);
  click("button.addweek"); await sleep(900);
  click(".modal button", "Create week"); await sleep(4500);
  ok(/Week 55/.test($(".toolbar h2").textContent) && $$(".empname").map(b => b.textContent)[1] === "Pechi Devi", "Add Entry creates week 55 with the current roster: " + $(".toolbar h2").textContent.replace(/\s+/g, " "));
  ok($("input[aria-label='Rate per unit']").value === "11.5" && $("input[aria-label='Yarn count']").value === "40 S" && /Wages = PRODN/.test($(".rate p").textContent), "the new week inherits count 40 S and rate 11.5, already linked");

  // ---------- new year sheet
  click("button.tab.add"); await sleep(900);
  ok($(".modal input[type=text]").value === "2027" && /Sheet1/.test($(".modal p").textContent), "new year sheet dialog suggests: " + $(".modal input[type=text]").value);
  click(".modal button", "Create sheet"); await sleep(5000);
  ok($$(".tab").map(t => t.firstChild.textContent).join("|") === "Sheet1|2027|+ New year" && $(".tab.on").firstChild.textContent === "2027", "tabs: " + $$(".tab").map(t => t.textContent).join(" | "));
  ok(/Week 1/.test($(".toolbar h2").textContent) && $$(".weeklist button").length === 1 && $$(".empname").length === 5, "2027 starts with one empty week in the same format: " + $(".toolbar h2").textContent.replace(/\s+/g, " "));
  typeIn($$("tr.k-entry td.edit input")[0], "33"); await sleep(400); click("#saveBtn"); await sleep(3500);
  ok(/Saved to Excel: 1 cell/.test(toast()), "entry saved into the 2027 sheet: " + toast());
  $$(".tab")[0].click(); await sleep(1500);
  ok($$(".weeklist button").length >= 55 && /Week 55/.test($(".toolbar h2").textContent), "switching back to Sheet1 shows its own weeks");

  // ---------- week-number parser (pure function)
  const pw = x => w.parseWeeks(x);
  const same = (x, y) => JSON.stringify(x) === JSON.stringify(y);
  ok(same(pw("5-55").list, Array.from({ length: 51 }, (_, i) => i + 5)), "parseWeeks('5-55') = 5..55");
  ok(same(pw("55-5").list, pw("5-55").list), "a reversed range is the same range: 55-5");
  ok(same(pw("1-5, 9").list, [1, 2, 3, 4, 5, 9]) && same(pw("1-3;9 12").list, [1, 2, 3, 9, 12]), "comma, semicolon and space separators");
  ok(same(pw(" 5 - 7 ").list, [5, 6, 7]) && same(pw("5 to 7").list, [5, 6, 7]) && same(pw("5–7").list, [5, 6, 7]), "spaces, 'to' and en-dash are understood");
  ok(same(pw("3,3,2-3").list, [2, 3]) && same(pw("").list, []) && pw("").error === null, "duplicates removed; blank = no filter");
  ok(["abc", "5-", "-3", "5-x", "0", "1.5", "5/7", "1-100000"].every(t => pw(t).error), "invalid input is an error, never silently ignored");

  // ---------- Find & Export: weeks x employees
  $$(".seg button")[1].click(); await sleep(1500);
  ok(!$(".stat") && $$(".card .k").length === 0, "the SUM / AVERAGE / MIN / MAX / COUNT / MEDIAN cards are gone");
  ok(!$$("th").some(t => ["Type", "Row label", "Cell", "Text"].includes(t.textContent)), "the long cell-by-cell table is gone");
  const mHeads = () => $$("table.matrix thead th").map(t => t.textContent);
  const rowsOf = () => $$("table.matrix tbody tr");
  ok(mHeads()[0] === "Weeks" && mHeads().slice(-1)[0] === "All employees" && mHeads().includes("Leela"), "header like the sketch: " + mHeads().join(" | "));
  ok($$("table.matrix tfoot tr td:first-child").map(t => t.textContent).join("|") === "TOTAL PRODN|TOTAL Waste|TOTAL Wages|Days|Avg pro", "footer rows: " + $$("table.matrix tfoot tr td:first-child").map(t => t.textContent).join(" | "));
  ok(rowsOf().length === 55, "all 55 weeks of Sheet1 by default: " + rowsOf().length);
  const wk = $("input[data-key=weeks]");
  typeIn(wk, "5-55"); await sleep(1500);
  ok(rowsOf().length === 51 && /^Week 5/.test(rowsOf()[0].textContent) && /^Week 55/.test(rowsOf()[50].textContent), "Week numbers 5-55 -> 51 rows, from Week 5 to Week 55");
  const daysRow = $$("table.matrix tfoot tr")[3];
  ok(daysRow.querySelector("td").textContent === "Days" && within(daysRow, "td").slice(1, 6).every(t => t.textContent === "357"), "Days = weeks x 7 = 357 for every employee in all 51 weeks");
  ok($$("table.matrix tfoot tr")[0].textContent.includes("SUM(TOT PRODN)") && $$("table.matrix tfoot tr")[1].textContent.includes("SUM(TOT WASTE)"), "SUM(TOT PRODN) and SUM(TOT WASTE) on the right");
  const prod = $$("table.matrix tfoot tr")[0].querySelectorAll("td"), avg = $$("table.matrix tfoot tr")[4].querySelectorAll("td");
  const n = t => Number(t.textContent.replace(/,/g, "").split(/[A-Za-z]/)[0]);
  ok(Math.abs(n(avg[1]) - n(prod[1]) / 357) < 0.01, `Avg pro = TOTAL PRODN / Days (${n(prod[1])} / 357 = ${n(avg[1])})`);
  typeIn(wk, "55-5"); await sleep(1500);
  ok(rowsOf().length === 51, "55-5 gives the same 51 weeks");
  typeIn(wk, "1-3, 9"); await sleep(1500);
  ok(rowsOf().map(r => r.querySelector("b").textContent).join() === "Week 1,Week 2,Week 3,Week 9", "1-3, 9 -> " + rowsOf().map(r => r.querySelector("b").textContent).join(", "));
  typeIn(wk, "54-60"); await sleep(1500);
  ok(rowsOf().length === 2 && /Weeks? 56, 57, 58, 59, 60 do(es)? not exist/.test($(".banner").textContent), "weeks that do not exist are reported: " + $(".banner").textContent.slice(0, 90));
  typeIn(wk, "abc"); await sleep(1500);
  ok(!!$("small.err") && !$("table.matrix") && $$("#main button").find(b => b.textContent === "Export filtered data").disabled, "invalid week numbers show an error, no table, exports disabled: " + $("small.err").textContent.slice(0, 60));
  typeIn(wk, "7"); await sleep(1500);
  ok(rowsOf().length === 1, "a single week number works");
  rowsOf()[0].click(); await sleep(1500);
  ok($$(".seg button")[0].classList.contains("on") && /Week 7/.test($(".toolbar h2").textContent), "clicking a week opens it in the week sheet: " + $(".toolbar h2").textContent.replace(/\s+/g, " "));

  // ---------- sheet filter in Find & Export
  $$(".seg button")[1].click(); await sleep(1500);
  const sel = $("select[data-key=sheet]");
  ok(!!sel && within(sel, "option").map(o => o.textContent).join() === "All sheets,Sheet1,2027" && sel.value === "Sheet1", "sheet filter defaults to the sheet you were on: " + sel.value);
  typeIn($("input[data-key=weeks]"), "1"); sel.value = ""; fire(sel, "change"); await sleep(1500);
  ok(rowsOf().map(r => r.querySelector("b").textContent).join() === "Sheet1 · Week 1,2027 · Week 1", "all sheets + week 1 -> one row per sheet: " + rowsOf().map(r => r.querySelector("b").textContent).join(", "));
  $("button.btn:not(.pri)").click ? null : null;
  click("#main button", "Reset"); await sleep(1500);
  ok(rowsOf().length === 55 && $("select[data-key=sheet]").value === "Sheet1", "Reset returns to every week of the current sheet");
  console.log(fails ? `\n${fails} FAILED` : "\nALL PASSED", "| errors:", errors.length ? errors : "none");
  process.exit(fails ? 1 : 0);
})().catch(e => { console.log("FAILED", e); process.exit(1); });
