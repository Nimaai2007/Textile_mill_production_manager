"""Metrics, filters and week grids. Excel's cached values are the source of every number;
nothing here writes back to Excel. All SQL is parameterised."""
import statistics
from collections import defaultdict

from .config import INPUT_KINDS


def stats(values):
    vals = [float(v) for v in values if v is not None]
    if not vals:
        return {"count": 0, "sum": None, "average": None, "min": None, "max": None, "median": None}
    return {"count": len(vals), "sum": sum(vals), "average": sum(vals) / len(vals),
            "min": min(vals), "max": max(vals), "median": statistics.median(vals)}


def _in(col, items, where, params):
    if items:
        where.append(f"{col} IN ({','.join('?' * len(items))})")
        params.extend(items)


def _cond(f, kinds=None, employee=True):
    """WHERE fragments over cells c joined to sections s."""
    f = f or {}
    where, params = [], []
    _in("s.workbook_id", f.get("workbook_ids"), where, params)
    _in("s.seq", f.get("seqs"), where, params)
    _in("s.id", f.get("section_ids"), where, params)
    if f.get("date_from"):
        where.append("s.week_start IS NOT NULL AND s.week_end >= ?")
        params.append(f["date_from"])
    if f.get("date_to"):
        where.append("s.week_start IS NOT NULL AND s.week_start <= ?")
        params.append(f["date_to"])
    if employee:
        _in("c.employee_id", f.get("employee_ids"), where, params)
    _in("c.kind", kinds if kinds is not None else f.get("kinds"), where, params)
    if f.get("value_min") is not None:
        where.append("c.value_num >= ?")
        params.append(f["value_min"])
    if f.get("value_max") is not None:
        where.append("c.value_num <= ?")
        params.append(f["value_max"])
    if f.get("row_min") is not None:
        where.append("c.row >= ?")
        params.append(f["row_min"])
    if f.get("row_max") is not None:
        where.append("c.row <= ?")
        params.append(f["row_max"])
    if f.get("text"):
        where.append("(c.value_text LIKE ? OR c.row_label LIKE ? OR s.label_raw LIKE ?)")
        params.extend([f"%{f['text']}%"] * 3)
    return where, params


BASE = ("FROM cells c JOIN sections s ON s.id=c.section_id JOIN workbooks w ON w.id=s.workbook_id "
        "LEFT JOIN employees e ON e.id=c.employee_id")


def query_entries(conn, f, limit=2000, offset=0):
    where, params = _cond(f)
    where.append("(c.value_num IS NOT NULL OR c.value_text IS NOT NULL OR c.cached_error IS NOT NULL)")
    w = " WHERE " + " AND ".join(where)
    total = conn.execute(f"SELECT COUNT(*) {BASE}{w}", params).fetchone()[0]
    rows = conn.execute(
        f"SELECT w.id AS workbook_id, s.id AS section_id, w.display_name AS workbook, s.seq AS week_no, s.label_raw AS week_label,"
        f" s.week_start, s.week_end, e.display_name AS employee, c.employee_id, c.kind, c.row_label, c.entry_index,"
        f" c.entry_date, c.value_num, c.value_text, c.cached_error, c.formula, c.row, c.col"
        f" {BASE}{w} ORDER BY w.id, s.seq, c.row, c.col LIMIT ? OFFSET ?", params + [limit, offset]).fetchall()
    vals = [r[0] for r in conn.execute(f"SELECT c.value_num {BASE}{w} AND c.value_num IS NOT NULL", params)]
    return {"total": total, "rows": [dict(r, cell=f"{r['col']}{r['row']}") for r in rows], "stats": stats(vals)}


def _seclevel(f):
    g = dict(f or {})
    g.pop("employee_ids", None)
    return g


def overview(conn, f):
    f = f or {}

    def agg(kind_sql, extra=""):
        where, params = _cond(_seclevel(f), kinds=None, employee=False)
        where = [x for x in where if "c.kind" not in x]
        where.append(kind_sql)
        return conn.execute(f"SELECT SUM(c.value_num) {BASE} WHERE " + " AND ".join(where) + extra, params).fetchone()[0]

    prod = agg("c.kind='prodn'")
    wages = agg("c.kind='wages'")
    wage_total = agg("c.kind='summary' AND lower(c.row_label)='wages'")
    days = agg("c.kind='days'")
    where, params = _cond(_seclevel(f), kinds=None, employee=False)
    where = [x for x in where if "c.kind" not in x]
    emp_n = conn.execute(f"SELECT COUNT(DISTINCT c.employee_id) {BASE} WHERE " + " AND ".join(where + [
        "c.kind='prodn' AND c.value_num IS NOT NULL AND c.value_num != 0"]), params).fetchone()[0]
    rec_n = conn.execute(f"SELECT COUNT(*) {BASE} WHERE " + " AND ".join(where + [
        "c.kind='entry' AND c.value_num IS NOT NULL"]), params).fetchone()[0]
    weekly = conn.execute(
        f"SELECT s.id, s.workbook_id, s.seq, s.label_raw, s.week_start, s.week_end,"
        f" SUM(CASE WHEN c.kind='prodn' THEN c.value_num END) AS production,"
        f" SUM(CASE WHEN c.kind='wages' THEN c.value_num END) AS employee_wages,"
        f" MAX(CASE WHEN c.kind='summary' AND lower(c.row_label)='wages' THEN c.value_num END) AS wage_total,"
        f" SUM(CASE WHEN c.kind='days' THEN c.value_num END) AS days"
        f" {BASE} WHERE " + " AND ".join(where or ["1=1"]) + " GROUP BY s.id ORDER BY s.workbook_id, s.seq", params).fetchall()
    weekly = [dict(r) for r in weekly]
    weeks_with_prod = [r for r in weekly if r["production"] is not None]
    monthly = defaultdict(lambda: {"production": 0.0, "employee_wages": 0.0, "weeks": 0})
    for r in weekly:
        key = (r["week_start"] or "Unknown")[:7]
        monthly[key]["production"] += r["production"] or 0
        monthly[key]["employee_wages"] += r["employee_wages"] or 0
        monthly[key]["weeks"] += 1
    by_emp = conn.execute(
        f"SELECT e.id, e.display_name AS employee, SUM(CASE WHEN c.kind='prodn' THEN c.value_num END) AS production,"
        f" SUM(CASE WHEN c.kind='wages' THEN c.value_num END) AS wages {BASE} WHERE "
        + " AND ".join(where + ["c.kind IN ('prodn','wages')", "c.employee_id IS NOT NULL"])
        + " GROUP BY e.id ORDER BY production DESC", params).fetchall()
    undated = conn.execute("SELECT COUNT(*) FROM sections s WHERE s.week_start IS NULL" +
                           (" AND s.workbook_id IN (%s)" % ",".join("?" * len(f["workbook_ids"])) if f.get("workbook_ids") else ""),
                           f.get("workbook_ids") or []).fetchone()[0]
    return {
        "cards": {"total_production": prod, "total_employee_wages": wages, "weekly_wage_total_as_in_excel": wage_total,
                  "weeks": len(weeks_with_prod),
                  "average_weekly_production": (prod / len(weeks_with_prod)) if prod is not None and weeks_with_prod else None,
                  "working_days": days, "active_employees": emp_n, "records": rec_n},
        "weekly": weekly,
        "monthly": [{"month": k, **v} for k, v in sorted(monthly.items())],
        "employees": [dict(r) for r in by_emp],
        "weeks_without_dates": undated,
    }


def weeks_list(conn, workbook_id):
    return [dict(r) for r in conn.execute(
        "SELECT s.id, s.seq, s.label_raw, s.week_start, s.week_end, s.date_status, s.date_note,"
        " SUM(CASE WHEN c.kind='prodn' THEN c.value_num END) AS production"
        " FROM sections s LEFT JOIN cells c ON c.section_id=s.id AND c.kind='prodn'"
        " WHERE s.workbook_id=? GROUP BY s.id ORDER BY s.seq", (workbook_id,))]


def week_grid(conn, section_id):
    s = conn.execute("SELECT * FROM sections WHERE id=?", (section_id,)).fetchone()
    if s is None:
        return None
    cols = [dict(r) for r in conn.execute(
        "SELECT sc.col, sc.header_raw, e.display_name AS employee, sc.employee_id FROM section_columns sc "
        "JOIN employees e ON e.id=sc.employee_id WHERE sc.section_id=? ORDER BY length(sc.col), sc.col", (section_id,))]
    emp_cols = {c["col"] for c in cols}
    cells = defaultdict(dict)
    extra_cols = set()
    for r in conn.execute("SELECT * FROM cells WHERE section_id=?", (section_id,)):
        cells[r["row"]][r["col"]] = r
        if r["col"] not in emp_cols:
            extra_cols.add(r["col"])
    extra = sorted(extra_cols, key=lambda c: (len(c), c))
    rows = []
    for r in conn.execute("SELECT * FROM section_rows WHERE section_id=? ORDER BY row", (section_id,)):
        out = {"row": r["row"], "kind": r["kind"], "label": r["label_raw"], "entry_index": r["entry_index"],
               "entry_date": r["entry_date"], "cells": {}}
        for col in [c["col"] for c in cols] + extra:
            c = cells[r["row"]].get(col)
            if c is None:
                continue
            editable = (c["kind"] in INPUT_KINDS and c["formula"] is None and col in emp_cols)
            out["cells"][col] = {"v": c["value_num"], "t": c["value_text"], "err": c["cached_error"],
                                 "f": c["formula"], "kind": c["kind"], "editable": editable}
        rows.append(out)
    return {"section": dict(s), "columns": cols, "extra_columns": extra, "rows": rows}


def summary(conn, f):
    f = f or {}
    where, params = _cond(f, kinds=["prodn", "wages", "days", "entry"])
    w = " WHERE " + " AND ".join(where) if where else ""
    emp = conn.execute(
        f"SELECT e.id, e.display_name AS employee,"
        f" SUM(CASE WHEN c.kind='prodn' THEN c.value_num END) AS production,"
        f" SUM(CASE WHEN c.kind='wages' THEN c.value_num END) AS wages,"
        f" SUM(CASE WHEN c.kind='days' THEN c.value_num END) AS days,"
        f" COUNT(CASE WHEN c.kind='entry' AND c.value_num IS NOT NULL THEN 1 END) AS entries,"
        f" COUNT(DISTINCT s.id) AS weeks {BASE}{w}{' AND' if w else ' WHERE'} c.employee_id IS NOT NULL"
        f" GROUP BY e.id ORDER BY e.display_name", params).fetchall()
    emp = [dict(r, production_per_day=(r["production"] / r["days"]) if r["production"] is not None and r["days"] else None) for r in emp]
    wk_where, wk_params = _cond(f, kinds=None)
    wk_where = [x for x in wk_where if "c.kind" not in x]
    wk = conn.execute(
        f"SELECT w.display_name AS workbook, s.seq AS week_no, s.label_raw AS week_label, s.week_start, s.week_end,"
        f" SUM(CASE WHEN c.kind='prodn' THEN c.value_num END) AS production,"
        f" SUM(CASE WHEN c.kind='wages' THEN c.value_num END) AS employee_wages,"
        f" MAX(CASE WHEN c.kind='summary' AND lower(c.row_label)='wages' THEN c.value_num END) AS wage_total_as_in_excel,"
        f" SUM(CASE WHEN c.kind='days' THEN c.value_num END) AS days {BASE}"
        f"{' WHERE ' + ' AND '.join(wk_where) if wk_where else ''} GROUP BY s.id ORDER BY w.id, s.seq", wk_params).fetchall()
    tot = {k: sum((r[k] or 0) for r in emp) for k in ("production", "wages", "days")}
    return {"employees": emp, "weeks": [dict(r) for r in wk], "totals": tot,
            "production_stats": stats([r["production"] for r in emp]),
            "weekly_production_stats": stats([r["production"] for r in wk])}


def employees_list(conn):
    emps = conn.execute(
        "SELECT e.id, e.norm, e.display_name, COUNT(DISTINCT sc.section_id) AS weeks,"
        " (SELECT SUM(value_num) FROM cells WHERE employee_id=e.id AND kind='prodn') AS production,"
        " (SELECT SUM(value_num) FROM cells WHERE employee_id=e.id AND kind='wages') AS wages"
        " FROM employees e JOIN section_columns sc ON sc.employee_id=e.id GROUP BY e.id ORDER BY e.display_name").fetchall()
    aliases = [dict(r) for r in conn.execute("SELECT * FROM employee_aliases ORDER BY status, alias_norm")]
    return {"employees": [dict(r) for r in emps], "aliases": aliases}


def employee_history(conn, employee_id, f=None):
    where, params = _cond(f or {}, kinds=None)
    where = [x for x in where if "c.kind" not in x and "c.employee_id" not in x]
    q = (f"SELECT s.seq, s.label_raw, s.week_start, w.display_name AS workbook,"
         f" SUM(CASE WHEN c.kind='prodn' THEN c.value_num END) AS production,"
         f" SUM(CASE WHEN c.kind='wages' THEN c.value_num END) AS wages,"
         f" SUM(CASE WHEN c.kind='days' THEN c.value_num END) AS days {BASE} WHERE c.employee_id=? "
         + ("AND " + " AND ".join(where) if where else "") + " GROUP BY s.id ORDER BY w.id, s.seq")
    return [dict(r) for r in conn.execute(q, [employee_id] + params)]


def compare_workbooks(conn, ids):
    out = []
    for wid in ids:
        o = overview(conn, {"workbook_ids": [wid]})
        w = conn.execute("SELECT id, display_name FROM workbooks WHERE id=?", (wid,)).fetchone()
        if w:
            out.append({"workbook_id": wid, "name": w["display_name"], **o["cards"]})
    return out
