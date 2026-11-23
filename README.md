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

Overview, Analytics, the separate Entries page and the separate Employees page are gone; their useful parts live in
the **Weeks** tab, which has three modes:

* **Week sheet** (default): each week laid out exactly as in Excel (employees in that week's own column order).
  Every white cell is a real input: OB, entries, `pc`, `waste`, CB and Days. Type, **Tab** to move right,
  **Enter**/arrow keys to move down, **Esc** to undo a cell. Changes are *staged* (amber) and the totals,
  PRODN, wages and averages **recalculate live** (blue) as you type; nothing touches Excel until you press
  **Save to Excel**, which writes all staged cells as one verified, backed-up operation.
  * **Add Entry** (button under the week list): appends a new, empty week to the Excel file *below the last week*,
    exactly like the weeks already there: the dates above it, the same employee columns, rows, borders, number
    formats, row heights and formulas, all copied from the latest week. You pick the dates (default: the 7 days after
    the last week). Then type the entries and press **Save to Excel**. Nothing existing is moved. The workbook is
    backed up first, and a second new week is refused while the latest one is still empty.
  * Click an employee's column header to open their history. A week with a wrong date label shows a banner where
    you can correct how the app reads it (the Excel file is not changed).
* **Find & Export**: filter builder (date range, week numbers, employees, cell type, value range, Excel row range,
  text), live SUM / AVERAGE / MIN / MAX / COUNT / MEDIAN, and the three exports. Click any result to jump to
  that cell in the week sheet. Wages and Days ranges: choose cell type = wages/days plus a value range.
* **Employees**: list, weekly history chart and the alias confirmation (`Asseena` / `aseena`).

Other tabs: **Workbooks** (add, refresh, parse report, history, compare, backup, remove registration) and
**Settings & Backups** (restore, database backup, exports, folders).

Exports always create new files and never overwrite one: **Filtered data** (flat Entries sheet, Summary, Filters),
**Summary report**, **Complete workbook** (byte-for-byte copy, verified by SHA-256). The filtered export does not
reproduce the original weekly layout; use the complete workbook for that.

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

`pip install -r requirements-dev.txt` then `python -m pytest`. `tests/ui_smoke.js` is an optional browser-level check (see its header). 103 tests cover: parser golden counts on the reference
workbook, formula parity for all 1,640 formulas, write-back fidelity (byte-identical parts, styles, formulas,
dimensions), refusals, rollback on failed verification, locked-file queueing, Excel-wins conflicts, sync debounce and
own-write suppression, start-up reconcile, backups and restore, exports and the API. A guard test fails if the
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

## Upgrading from 1.0.0 or 1.1.0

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
