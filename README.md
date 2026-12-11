# Textile Mill Production Manager

An offline desktop-style app (runs on your PC, opens in your browser, needs no internet after setup) that
reads textile mill production workbooks kept in Excel, shows analytics, filters and exports them, and lets you
edit input cells safely. **Excel stays the source of truth**: the app re-reads a workbook whenever it is saved,
and it never replaces or rebuilds your file.

## Quick start

**Windows:** install Python 3.10 or newer from python.org (tick "Add to PATH"), then double-click `start.bat`.
The first run installs three small packages (internet needed once). Later runs start immediately.

**Mac / Linux:** `./start.sh`

The app opens at http://127.0.0.1:8765. Go to **Workbooks**, paste the full path of your `.xlsx` file and click Add.
Options: `--data-dir D:\MillData` (where the database, backups and exports live; default `./data`), `--port 9000`, `--no-browser`.

Keep a copy of your original workbook somewhere safe the first time you try the editing features.

## How the workbook is understood

The reference workbook (`Prodn particulars.xlsx`) is a list of **weekly sections**. Everything is read from the sheet
itself, nothing is hard-coded:

* Employees come from each week's header row, so a changed column order or a new name is picked up automatically.
* Rows are recognised by their labels (OB, TOTAL, CB, PRODN, Wages, pc, waste, Days, Avg pro); which cells feed a TOTAL
  is taken from its formula range.
* **Dates exist per week, not per day** (only 3 of 544 data rows have their own date). The app therefore reports by
  week and month (month = the week's start date, a setting) and never invents daily dates.
* Week labels with problems (a 13-day week, a label that overlaps the previous week) are flagged on the Parse Report;
  you can override a week's dates in the database without touching Excel.
* Excel's own cached results are the numbers shown. The app contains a small formula evaluator that reproduces all
  1,640 formulas of the reference workbook exactly (tested), used for previewing edits and refreshing cached values.
* `Asseena` vs `aseena` looks like one person with two spellings. The app **suggests** merging them and counts them
  separately until you confirm (Employees page). Nothing is merged automatically.
* "Employee wages" (sum of each person's wages) and "Weekly wage total (as in Excel)" are different numbers: Excel's
  weekly total adds a fixed amount per week. Both are shown and labelled; neither is interpreted.

## Safety rules for your workbook

* **Reading never changes the file.**
* **Editing** is limited to numeric input cells (OB, entry rows, pc, waste, CB, Days) and the date label of an empty
  entry row. Formulas, totals, existing labels and notes cannot be edited from the app. Inserting or deleting rows is
  done in Excel.
* An edit patches only that cell (and the stored results of formulas that depend on it) inside the file. Every other
  part of the .xlsx stays byte-identical, formatting included, and Excel recalculates when it next opens the file.
  This avoids rewriting the whole workbook (a normal load-and-save would drop every cached formula value).
* Order of an edit: confirm the file has not changed since it was read, build the new file beside it, verify it
  (parts, styles, formulas, dimensions, row heights, column widths, cached values), take a verified timestamped backup,
  then atomically replace the original. If any check fails, nothing is changed.
* If Excel has the workbook open and the file cannot be replaced, the edit is **queued** (status "Pending") and written
  when the file is released. If Excel changed the file in the meantime, the queued edit is discarded: Excel wins.
* If Excel saved a change before your edit, your edit is discarded and the data refreshed. Excel always wins.
* Workbooks containing charts, drawings, pivot tables, external links, macros or protection open **read-only**.
* "Remove registration" only forgets the workbook in the app. It never deletes the Excel file.

## Synchronisation

A background check (every 5 seconds by default) watches each registered workbook. A change is imported once the file
looks the same on two consecutive checks, is a complete .xlsx, and has a different SHA-256 from the last import, so
half-written saves and temporary files are ignored, and the app's own writes are never treated as outside changes.
Saving in Excel while it stays open is detected. On start-up every workbook is re-read before anything is shown.
Status values: Connected, Syncing, Updated, Pending, Warning, Error.

## The Weeks tab (everything day-to-day happens here)

The Weeks tab has three modes (**Week sheet**, **Find & Export**, **Employees**) and a row of **year sheet** tabs.

**Week sheet** shows each week as it appears in Excel. Every white cell is a real input (OB, entries, PC, waste, CB,
Days): type, **Tab** moves right, **Enter** moves down, **Esc** undoes a cell. Changes are *staged* (amber) and the
totals recalculate live (blue) as you type; nothing touches Excel until you press **Save to Excel**, which writes
everything as one verified, backed-up operation.

* **Yarn count & rate** card: two linked boxes, *Count* (e.g. `30 S`) and *Rate / unit*. The rate drives the wages
  (Wages = PRODN x rate). Choosing a count you used before fills in the rate it had. In Excel these live in the
  week's label row (Count in column E, as your sheet already does for `30 S`, Rate in G with its label in F). The
  first time you save a rate for a week whose wages formulas still contain a fixed number (like `x9`), those
  formulas are re-pointed at the Rate cell; after that, changing the rate is just a value change.
* **This week** card: Production, Waste, **Waste %**, Wages, Days, updating live.
  Waste % = Waste / Production x 100, the same formula as your sheet's own waste-percentage cell.
* **Employees** are the column headers. In the **latest week of a sheet**: click a name to rename it (in all weeks,
  which keeps their history together, or this week only), **x** removes the column (with a confirmation that says how
  many entered values go with it), **+** adds a new column. Adding checks the name: an exact duplicate is refused,
  and a near match (for example `Leelaa` when `Leela` exists) asks whether it is the same person. Earlier weeks keep
  their own roster, and new weeks copy the current one.
* **Add Entry** (under the week list) appends a new, empty week below the last week of the sheet, exactly like the
  weeks already there (dates above it, same employee columns, rows, borders, number formats, row heights and
  formulas), with the previous week's count and rate already linked. A second new week is refused while the latest
  one is still empty.
* **Year sheets**: *+ New year* creates a new sheet in the same workbook (named e.g. `2027`) with the same sheet
  settings and employees as the latest week, starting with one empty week. Your existing sheet and all its entries
  are not changed or renamed. Every sheet gets its own week list; Add Entry and edits apply to the selected sheet.
* A week with a wrong date label shows a banner where you can correct how the app reads it (the Excel file is not
  changed).

**Not shown anywhere:** the weekly wage total that includes a fixed amount, and the ratio cell next to PRODN. They
stay in your old weeks inside Excel (the app never deletes them) but are hidden in the app, left out of every total
and export, and not copied into new weeks.

**Find & Export** shows a **weeks x employees** table, laid out like a worksheet: one row per week, one column per
employee (their PRODN for that week), then the footer rows **TOTAL PRODN**, **TOTAL Waste**, **TOTAL Wages**,
**Days** and **Avg pro**, and an *All employees* column on the right with `SUM(TOT PRODN)`, `SUM(TOT WASTE)` (and the
waste percentage) and the wages sum. **Days = the number of weeks the employee is in x 7**, and **Avg pro = TOTAL PRODN /
Days**. An employee who was not in a week (for example before they joined) has a hatched empty cell and that week does
not count toward their Days. Click a week to open it in the week sheet.

Filters: **Sheet** (defaults to the sheet you are looking at, so week numbers are unambiguous), **Week numbers**,
**From / To date** (weeks that overlap the range) and **Employees**; they combine with AND. Week numbers accept
`5-55`, `1-5, 9`, `5 to 55`, `55-5` (order does not matter) separated by commas, semicolons or spaces, are counted
within each sheet, and are validated: anything else (`abc`, `5-`, `0`) shows an error next to the box instead of
being ignored, and week numbers that do not exist (for example `50-60` in a 54-week sheet) are listed in a notice.
The three exports follow the same filters; **Export filtered data** puts this same weeks x employees table first,
followed by the detailed cell list. **Employees**: list, weekly history chart, alias confirmation (`Asseena` / `aseena`).

Other tabs: **Workbooks** (add, refresh, parse report, history, compare, backup, remove registration) and
**Settings & Backups** (restore, database backup, exports, folders).

Exports always create new files and never overwrite one: **Filtered data**, **Summary report** (per employee and
per week, including waste and waste %), **Complete workbook** (byte-for-byte copy, verified by SHA-256).

## What "same format in Excel" means here

**New week:** the new block is a clone of the latest week (cell styles, row attributes such as heights and thick
borders, labels, employee names, and every formula re-pointed at the new rows). Input cells and week-specific notes
are left empty; the date label is the only new text. The spacing between weeks uses the most common gap of the last
8 weeks (your sheet varies from 1 to 10 blank rows). **Check the copied constants:** formulas are copied as they are,
including the wage rate and the fixed weekly amounts of the latest week, so confirm they are right for the new week.
The empty week shows `#DIV/0!` in Avg pro until Days are entered, as a copied block does in Excel.

**Excel's calculation index (`calcChain.xml`):** adding formulas makes the old index stale, so it is removed from the
file (Excel rebuilds it silently and recalculates on open; Excel may ask to save when you close it). This is the only
package part other than the sheet that changes when a week is added. It has been verified by reopening and
re-parsing the result, but **I could not open it in Excel itself**: after your first Add Entry, open the file in
Excel and look it over. A backup of the previous version is in `data/backups`.

**Cell edits:** 

New values are written into the sheet's existing, already formatted cells, so number format, borders, fonts and
fills are the original ones. If a cell has no formatting record in the file at all (1 of 4,243 input cells in the
reference workbook), the app creates it with the style of its nearest neighbour in the same row. Rows are never
inserted or deleted by the app: when an employee's column has no free entry cell left (the strip shows "column
full"), insert a row inside the entries in Excel, which also extends that week's TOTAL, and the app picks it up on
the next save. In the reference workbook weeks 12, 15, 16, 40 and 43 are currently completely full; the recent
weeks have 2 to 6 free rows.

## How the structural changes are made

Employee columns, rates, new weeks and new sheets are made by patching the workbook's XML, never by rebuilding the
file, and each one is verified before the original is replaced (and backed up first): every other package part is
byte-identical, every untouched cell keeps its value, formula and style, all formulas are re-evaluated and must match
their cached values, and the result must re-parse to exactly the structure expected. Adding or removing an employee
column re-points that one week's formulas only (`SUM(C:G)` becomes `SUM(C:H)` and so on); it is refused if the week's
formulas refer to other weeks or other parts of the sheet refer to it. Weeks 19 and 21-26 of the reference workbook
contain such cross-week formulas, which is why roster changes are limited to the latest week.

Adding formulas or columns makes Excel's internal calculation index (`calcChain.xml`) stale, so it is removed
(Excel rebuilds it silently and recalculates on open; it may ask to save when you close). **None of this has been
opened in Excel itself**: after your first Add Entry, employee change or new sheet, open the file in Excel and look it
over. Every change is preceded by a backup in `data/backups`.

## Export folder

Settings -> *Export folder* must be a **folder**, not a file (for example `C:\\Users\\you\\Documents\\Exports`), or left
blank for the default `data/exports`. A file path, or a folder that cannot be created, is refused with a clear message
instead of failing during an export. Quotes pasted around the path are ignored.

## Open questions for the workbook owner

The app shows these on the Parse Report and does not guess: what `pc` numbers are (they feed TOTAL), what `waste`
and its percentage mean, what Days / Avg pro / the Wages-per-Days row mean, what the fixed weekly amounts and the
ratio cell represent, why the wage rate is 7 instead of 9 in two weeks, and whether weeks that cross a month should
count toward the start month.

## Tests

`pip install -r requirements-dev.txt` then `python -m pytest`. `tests/ui_smoke.js` is an optional browser-level check (see its header). 200+ tests cover: parser golden counts on the reference
workbook, formula parity for all 1,640 formulas, write-back fidelity (byte-identical parts, styles, formulas,
dimensions), refusals, rollback on failed verification, locked-file queueing, Excel-wins conflicts, sync debounce and
own-write suppression, start-up reconcile, backups and restore, exports and the API, plus (v1.3) employee columns (add / remove / rename, similar names, formula re-pointing),
count and rate linking, year sheets, hidden cells and waste percent. A guard test fails if the
reference workbook in `tests/fixtures` is ever modified. Tests only use temporary copies.

## What differs from the original plan (and what is not included)

* **Not included:** the Tauri desktop shell and a bundled Windows installer, and the optional Excel COM writer. The
  app is a local web app started by `start.bat`. Packaging into a single .exe (for example with PyInstaller) has not
  been done or tested.
* The UI is plain HTML/CSS/JS served by the app (no React/Tailwind build, no CDN) so it works offline with no Node.
* Change detection uses polling rather than the watchdog library (more reliable on network drives and OneDrive).
* Storage is the standard-library `sqlite3`; pandas is not needed.
* Per-day views and the Category / S.No filters were dropped because the workbook has no such data.
* This was developed and tested on Linux with the real workbook. It has **not** been run on Windows with Excel
  holding the file open; the locked-file path is covered by a simulated lock. Try it on a copy first.

## Upgrading from 1.0.0 - 1.2.0

Replace the program folder with the new one but **keep your `data` folder** (or pass `--data-dir`). The database is
upgraded automatically and every workbook is re-read once on first start. Your Excel files are not touched by the
upgrade.

## Layout

```
app/            parser, formula_eval, db (schema + import), analytics, writer (safe cell edits), backup,
                exporter, service, sync, main (API), static/ (UI)
parser_profiles/default.json   label names and tolerances for the parser
tests/          pytest suite and the reference workbook fixture
data/           created on first run: database/, backups/, exports/
```
