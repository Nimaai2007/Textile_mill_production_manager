"""Exports. Always separate files: the source workbook is never written to, and an
existing export is never overwritten."""
import json
import shutil
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import analytics
from .db import file_sha256, now

HEADER_FILL = PatternFill("solid", fgColor="F2F2F2")


def unique_path(folder, base, ext):
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    p = folder / f"{base}_{stamp}{ext}"
    n = 1
    while p.exists():
        p = folder / f"{base}_{stamp}_{n}{ext}"
        n += 1
    return p


def _record(conn, kind, path, wid, filters):
    with conn:
        cur = conn.execute("INSERT INTO export_history(at, kind, path, workbook_id, filters_json) VALUES(?,?,?,?,?)",
                           (now(), kind, str(path), wid, json.dumps(filters)))
    return cur.lastrowid


def _source_styles(conn, rows):
    """Number formats / font / widths taken from the source workbooks so exports look like the originals."""
    styles = {}
    for wid in {r["workbook_id"] for r in rows}:
        wb = conn.execute("SELECT path, sheet_name FROM workbooks WHERE id=?", (wid,)).fetchone()
        try:
            book = load_workbook(wb["path"])
            ws = book[wb["sheet_name"]]
            base_font = next((c.font for r in ws.iter_rows(min_row=1, max_row=40) for c in r if c.value is not None), None)
            styles[wid] = {"wb": book, "font": (base_font.name, base_font.sz) if base_font else ("Calibri", 11)}
        except Exception:
            styles[wid] = None
    return styles


def _header(ws, headers, font):
    ws.append(headers)
    for c in ws[ws.max_row]:
        c.font = Font(name=font[0], size=font[1], bold=True)
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _d(s):
    try:
        return date.fromisoformat(s) if s else None
    except ValueError:
        return None


def _filter_lines(f):
    return [(k, ", ".join(map(str, v)) if isinstance(v, list) else v) for k, v in (f or {}).items() if v not in (None, [], "")] or [("(none)", "All records")]


def _write_matrix(ws, m, font):
    """The weeks x employees sheet: PRODN per week per employee, then the footer rows."""
    multi = len(m["sheets"]) > 1
    emps = m["employees"]
    ws.append(["Weeks"] + [e["name"] for e in emps] + ["All employees"])
    for c in ws[ws.max_row]:
        c.font = Font(name=font[0], size=font[1], bold=True)
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for w in m["weeks"]:
        label = (f"{w['sheet']} - Week {w['seq']}" if multi else f"Week {w['seq']}") + f" ({w['label']})"
        ws.append([label] + [(w["values"].get(str(e["id"])) or {}).get("production") for e in emps] + [w["total"]])
    t = m["totals"]
    foot = [("TOTAL PRODN", "production", m["all"]["production"]), ("TOTAL Waste", "waste", m["all"]["waste"]),
            ("TOTAL Wages", "wages", m["all"]["wages"]), ("Days (weeks x 7)", "days", None), ("Avg pro (PRODN / Days)", "avg_pro", None)]
    for name, key, allv in foot:
        ws.append([name] + [t[str(e["id"])][key] for e in emps] + [allv])
        for c in ws[ws.max_row]:
            c.font = Font(name=font[0], size=font[1], bold=True)
    ws.append([])
    ws.append(["SUM(TOT PRODN)", m["all"]["production"]])
    ws.append(["SUM(TOT WASTE)", m["all"]["waste"]])
    ws.append(["Waste % (waste / production x 100)", m["all"]["waste_pct"]])
    for row in ws.iter_rows(min_row=2):
        for c in row[1:]:
            if isinstance(c.value, (int, float)):
                c.number_format = "0.00"
    ws.freeze_panes = "B2"
    _widths(ws, [34] + [14] * len(emps) + [16])


def export_filtered(conn, f, out_dir, workbook_id=None):
    res = analytics.query_entries(conn, f, limit=10**7)
    rows = res["rows"]
    styles = _source_styles(conn, rows)
    font = next((s["font"] for s in styles.values() if s), ("Calibri", 11))
    wb = Workbook()
    _write_matrix(wb.active, analytics.matrix(conn, f), font)
    wb.active.title = "Weeks"
    ws = wb.create_sheet("Entries")
    _header(ws, ["Workbook", "Sheet", "Week no.", "Week label", "Week start", "Week end", "Employee", "Kind", "Row label",
                 "Entry no.", "Entry date", "Value", "Note / text", "Excel cell"], font)
    for r in rows:
        ws.append([r["workbook"], r["sheet"], r["week_no"], r["week_label"], _d(r["week_start"]), _d(r["week_end"]), r["employee"],
                   r["kind"], r["row_label"], r["entry_index"], _d(r["entry_date"]), r["value_num"],
                   r["value_text"] or r["cached_error"], r["cell"]])
        row = ws.max_row
        for col in (5, 6, 11):
            ws.cell(row, col).number_format = "dd-mm-yyyy"
        st = styles.get(r["workbook_id"])
        if st and r["value_num"] is not None:
            try:
                ws.cell(row, 12).number_format = st["wb"][r["sheet"]][r["cell"]].number_format
            except KeyError:
                pass
        for c in ws[row]:
            c.font = Font(name=font[0], size=font[1])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    _widths(ws, [20, 10, 9, 24, 12, 12, 16, 10, 12, 9, 12, 12, 26, 11])

    sm = wb.create_sheet("Summary")
    _header(sm, ["Statistic", "Value"], font)
    for k in ("sum", "average", "min", "max", "count", "median"):
        sm.append([k.upper() if k != "average" else "AVERAGE", res["stats"][k]])
    sm.append([])
    _header(sm, ["Employee", "Count", "Sum", "Average", "Min", "Max"], font)
    by = {}
    for r in rows:
        if r["value_num"] is not None:
            by.setdefault(r["employee"] or "(no employee)", []).append(r["value_num"])
    for name, vals in sorted(by.items()):
        s = analytics.stats(vals)
        sm.append([name, s["count"], s["sum"], s["average"], s["min"], s["max"]])
    sm.append([])
    _header(sm, ["Week", "Count", "Sum", "Average", "Min", "Max"], font)
    byw = {}
    for r in rows:
        if r["value_num"] is not None:
            byw.setdefault((r["workbook"], r["week_no"], r["week_label"]), []).append(r["value_num"])
    for (wbn, no, label), vals in sorted(byw.items()):
        s = analytics.stats(vals)
        sm.append([f"{wbn} / {no}: {label}", s["count"], s["sum"], s["average"], s["min"], s["max"]])
    _widths(sm, [34, 10, 14, 14, 12, 12])

    fs = wb.create_sheet("Filters")
    _header(fs, ["Filter", "Value"], font)
    for k, v in _filter_lines(f):
        fs.append([k, v])
    fs.append([])
    fs.append(["Generated", now()])
    for wid in sorted({r["workbook_id"] for r in rows}):
        w = conn.execute("SELECT path FROM workbooks WHERE id=?", (wid,)).fetchone()
        fs.append(["Source file", w["path"]])
        fs.append(["Source SHA-256", file_sha256(w["path"])])
    fs.append(["Note", "The original weekly layout is not reproduced here. Use 'Export complete workbook' for the original layout."])
    _widths(fs, [18, 90])
    path = unique_path(out_dir, "filtered_export", ".xlsx")
    wb.save(path)
    return {"path": str(path), "id": _record(conn, "filtered", path, workbook_id, f), "rows": len(rows)}


def export_summary(conn, f, out_dir, workbook_id=None):
    s = analytics.summary(conn, f)
    wb = Workbook()
    font = ("Calibri", 11)
    ws = wb.active
    ws.title = "Filters"
    _header(ws, ["Filter", "Value"], font)
    for k, v in _filter_lines(f):
        ws.append([k, v])
    ws.append(["Generated", now()])
    _widths(ws, [18, 60])
    e = wb.create_sheet("Employees")
    _header(e, ["Employee", "Weeks", "Production", "Employee wages", "Days", "Production per day", "Entries"], font)
    for r in s["employees"]:
        e.append([r["employee"], r["weeks"], r["production"], r["wages"], r["days"], r["production_per_day"], r["entries"]])
    e.append(["TOTAL", None, s["totals"]["production"], s["totals"]["wages"], s["totals"]["days"], None, None])
    e[e.max_row][0].font = Font(bold=True)
    _widths(e, [18, 8, 14, 16, 8, 18, 9])
    w = wb.create_sheet("Weeks")
    _header(w, ["Workbook", "Sheet", "Week no.", "Week label", "Production", "Waste", "Waste %", "Employee wages", "Days"], font)
    for r in s["weeks"]:
        w.append([r["workbook"], r["sheet"], r["week_no"], r["week_label"], r["production"], r["waste"], r["waste_pct"],
                  r["employee_wages"], r["days"]])
        w.cell(w.max_row, 7).number_format = "0.00"
    _widths(w, [18, 10, 9, 24, 14, 10, 10, 16, 8])
    d = wb.create_sheet("Definitions")
    for line in [
        "Values are calculated by the app from Excel's own results; formulas in the source workbook are untouched.",
        "Production = sum of the PRODN cells. Employee wages = sum of the Wages cells per employee.",
        "Waste % = Waste / Production x 100 (the same as the workbook's own waste percentage cell).",
        "Production per day = production / Days, shown only where Days is above zero.",
        "Weeks without a valid date range are excluded when a date filter is applied.",
    ]:
        d.append([line])
    d.column_dimensions["A"].width = 130
    path = unique_path(out_dir, "summary_report", ".xlsx")
    wb.save(path)
    return {"path": str(path), "id": _record(conn, "summary", path, workbook_id, f)}


def export_workbook(conn, wid, out_dir):
    """Byte-for-byte copy of the current file, verified by SHA-256."""
    w = conn.execute("SELECT * FROM workbooks WHERE id=?", (wid,)).fetchone()
    src = Path(w["path"])
    dest = unique_path(out_dir, f"{src.stem}_complete", src.suffix)
    shutil.copy2(src, dest)
    if file_sha256(dest) != file_sha256(src):
        dest.unlink(missing_ok=True)
        raise RuntimeError("Export verification failed; no file was kept.")
    return {"path": str(dest), "id": _record(conn, "workbook", dest, wid, {}), "sha256": file_sha256(dest)}
