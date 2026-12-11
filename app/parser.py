"""Read-only parser for weekly production workbooks.

Everything is resolved per weekly section from the workbook itself: employees from
each section's header row, row kinds from column-B labels, and which cells feed a
TOTAL from the formula range. Nothing about employee names or column positions is
hard-coded. The parser never saves the workbook and never raises on odd cells; it
records a warning and continues.
"""
import datetime
import json
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from .config import INPUT_KINDS, PROFILE_PATH

PARSER_VERSION = 3  # bump when the stored snapshot shape changes; forces a re-import on upgrade
WEEK_RE = re.compile(
    r"^\s*(\d{1,2})\.(\d{1,2})\.(\d{2,4})\s*(?:to|-)\s*(\d{1,2})\.(\d{1,2})\.(\d{2,4})\s*$", re.I)
DATE_RE = re.compile(r"^\s*(\d{1,2})\.(\d{1,2})\.(\d{2,4})\s*$")
SUM_RANGE_RE = re.compile(r"SUM\(\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)\)", re.I)


def load_profile(path=None):
    with open(path or PROFILE_PATH, encoding="utf-8") as fh:
        return json.load(fh)


def norm_name(v) -> str:
    return " ".join(str(v).split()).casefold()


def _is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _mk_date(d, m, y):
    y = int(y)
    y = y + 2000 if y < 100 else y
    try:
        return datetime.date(y, int(m), int(d))
    except ValueError:
        return None


def levenshtein(a, b):
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


@dataclass
class PCell:
    row: int
    col: str
    kind: str
    row_label: str = ""
    employee_norm: str | None = None
    employee_raw: str | None = None
    value_num: float | None = None
    value_text: str | None = None
    formula: str | None = None
    cached_error: str | None = None
    entry_date: str | None = None
    entry_index: int | None = None


@dataclass
class PSection:
    seq: int
    label_raw: str
    label_row: int
    header_row: int
    first_row: int
    last_row: int
    parsed_start: str | None = None
    parsed_end: str | None = None
    date_status: str = "ok"
    date_note: str = ""
    columns: list = field(default_factory=list)   # (col_letter, header_raw, norm)
    rows: list = field(default_factory=list)      # (row, kind, label_raw, entry_index, entry_date)
    cells: list = field(default_factory=list)
    sheet: str = ""
    count_text: str | None = None      # yarn count written in the week's label row (e.g. '30 S')
    rate_cell: str | None = None       # cell holding the rate per unit, when the week has one
    rate_value: float | None = None
    rate_linked: bool = False          # wages formulas read the rate cell
    rate_embedded: float | None = None  # constant written inside the wages formulas (not yet linked)
    wages_row: int | None = None
    prodn_row: int | None = None


@dataclass
class ParseResult:
    path: str
    sheet_name: str       # first sheet that holds weeks
    sections: list
    report: dict
    sheets: list = field(default_factory=list)   # names of every sheet that holds weeks


def load_eval_cells(path, sheet_name=None):
    """{coord: (formula|None, value)} for the evaluator; value is Excel's cached result for formulas."""
    wf = load_workbook(path)
    wv = load_workbook(path, data_only=True)
    ws = wf[sheet_name] if sheet_name else wf.worksheets[0]
    wsv = wv[ws.title]
    cells = {}
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if v is None:
                continue
            if isinstance(v, str) and v.startswith("="):
                cells[c.coordinate] = (v, wsv[c.coordinate].value)
            else:
                cells[c.coordinate] = (None, v)
    return cells


def _extra_kind(row_kind, seen):
    """Kind of a cell right of the employee columns. The weekly wage total (with its fixed amount) and the
    ratio cell are not used anywhere in the app ('aux'); the waste row's second cell is the waste percentage."""
    if seen == 0:
        return "aux" if row_kind == "wages" else "summary"
    if seen == 1 and row_kind == "waste":
        return "waste_pct"
    return "aux"


def _detect_rate(ws, sec, prof):
    """Yarn count and rate per unit live in the week's label row (count in E, 'Rate' label in F, value in G)."""
    cc = column_index_from_string(prof.get("count_col", "E"))
    lc = column_index_from_string(prof.get("rate_label_col", "F"))
    rc = column_index_from_string(prof.get("rate_col", "G"))
    cnt = ws.cell(sec.label_row, cc).value
    sec.count_text = (str(cnt).strip() or None) if cnt is not None else None
    rl, rv = ws.cell(sec.label_row, lc).value, ws.cell(sec.label_row, rc).value
    if isinstance(rl, str) and rl.strip().lower().startswith("rate"):
        sec.rate_cell = f"{get_column_letter(rc)}{sec.label_row}"
        sec.rate_value = float(rv) if _is_num(rv) else None
    sec.wages_row = next((r for (r, k, *_x) in sec.rows if k == "wages"), None)
    sec.prodn_row = next((r for (r, k, *_x) in sec.rows if k == "prodn"), None)
    forms = [c.formula for c in sec.cells if c.kind == "wages" and c.employee_norm and c.formula]
    if forms:
        if sec.rate_cell and all(re.search(rf"\*\$?{get_column_letter(rc)}\$?{sec.label_row}$", f) for f in forms):
            sec.rate_linked = True
        else:
            rates = {m.group(1) for f in forms for m in [re.match(r"^=\(?[A-Z]+\d+\)?\*(\d+(?:\.\d+)?)$", f)] if m}
            if len(rates) == 1 and all(re.match(r"^=\(?[A-Z]+\d+\)?\*\d+(?:\.\d+)?$", f) for f in forms):
                sec.rate_embedded = float(next(iter(rates)))


def _parse_sheet(ws, wsv, prof, ctx):
    max_row, max_col = ws.max_row, ws.max_column
    label_col = column_index_from_string(prof["label_col"])
    first_emp = column_index_from_string(prof["first_employee_col"])
    label_map = {syn.casefold(): key for key, syns in prof["labels"].items() for syn in syns}
    warnings = ctx["warnings"]

    def warn(code, msg, row=None):
        warnings.append({"code": code, "message": msg, "row": row, "sheet": ws.title})

    def raw_label(r):
        v = ws.cell(r, label_col).value
        return v if isinstance(v, str) else ("" if v is None else str(v))

    def key_of(r):
        return label_map.get(" ".join(raw_label(r).split()).casefold())

    week_rows = [r for r in range(1, max_row + 1) if WEEK_RE.match(raw_label(r))]
    sections, raw_names = [], ctx["raw_names"]
    for i, wr in enumerate(week_rows):
        end = (week_rows[i + 1] - 1) if i + 1 < len(week_rows) else max_row
        header = next((r for r in range(wr + 1, end + 1) if key_of(r) == "date"), None)
        if header is None:
            warn("no_header", f"Week label at row {wr} has no 'Date' header row; section skipped.", wr)
            continue
        sec = PSection(seq=len(sections) + 1, label_raw=raw_label(wr), label_row=wr,
                       header_row=header, first_row=wr, last_row=end, sheet=ws.title)
        m = WEEK_RE.match(sec.label_raw)
        d1, d2 = _mk_date(*m.groups()[:3]), _mk_date(*m.groups()[3:])
        if d1 is None or d2 is None:
            sec.date_status, sec.date_note = "invalid", "Week label is not a valid date range."
            warn("bad_week_label", f"Row {wr}: '{sec.label_raw.strip()}' is not a valid date range.", wr)
        else:
            sec.parsed_start, sec.parsed_end = d1.isoformat(), d2.isoformat()
            span = (d2 - d1).days
            if span < 0 or span > prof["max_week_span_days"]:
                sec.date_status = "warn"
                sec.date_note = f"Week spans {span} days."
                warn("week_span", f"Row {wr}: '{sec.label_raw.strip()}' spans {span} days.", wr)
        # employee columns: non-empty header cells right of the label column
        for c in range(first_emp, max_col + 1):
            hv = ws.cell(header, c).value
            if hv is not None and str(hv).strip():
                n = norm_name(hv)
                sec.columns.append((get_column_letter(c), str(hv).strip(), n))
                raw_names[n][str(hv).strip()] += 1
        sections.append(sec)

    # overlap / ordering between consecutive sections
    prev = None
    for sec in sections:
        if sec.parsed_start and prev and prev.parsed_end:
            if sec.parsed_start <= prev.parsed_end:
                sec.date_status = "warn"
                sec.date_note = (sec.date_note + " Overlaps or precedes the previous week.").strip()
                warn("week_overlap", f"Row {sec.label_row}: week overlaps or precedes the previous week.", sec.label_row)
        if sec.parsed_start:
            prev = sec

    emp_cols = lambda sec: {c: (raw, n) for c, raw, n in sec.columns}
    kind_rows = ctx["kind_rows"]
    for sec in sections:
        ecols = emp_cols(sec)
        # find the TOTAL row and the row range it sums
        total_row = next((r for r in range(sec.header_row + 1, sec.last_row + 1) if key_of(r) == "total"), None)
        ob_row = next((r for r in range(sec.header_row + 1, sec.last_row + 1) if key_of(r) == "ob"), None)
        lo, hi = (ob_row, (total_row - 1) if total_row else None)
        if total_row and sec.columns:
            f = ws[f"{sec.columns[0][0]}{total_row}"].value
            mm = SUM_RANGE_RE.search(f) if isinstance(f, str) else None
            if mm:
                lo, hi = int(mm.group(1)), int(mm.group(2))
        if total_row is None:
            warn("no_total", f"Section starting row {sec.label_row} has no TOTAL row.", sec.label_row)
        entry_idx, last_key, avg_row = 0, None, None
        for r in range(sec.header_row + 1, sec.last_row + 1):
            raw = raw_label(r)
            key = key_of(r)
            entry_date, kind = None, None
            if key in ("ob", "total", "cb", "prodn", "wages", "pc", "waste", "days", "avg_pro"):
                kind = key
                if key == "avg_pro":
                    avg_row = r
            elif DATE_RE.match(raw) and (total_row is None or r < total_row):
                dm = DATE_RE.match(raw)
                dd = _mk_date(*dm.groups())
                entry_date = dd.isoformat() if dd else None
                kind = "entry"
                if dd is None:
                    warn("bad_entry_date", f"Row {r}: '{raw}' is not a valid date.", r)
            elif not raw.strip():
                if lo is not None and hi is not None and lo <= r <= hi and total_row and r < total_row:
                    kind = "entry"
                elif total_row and avg_row is not None and r == avg_row + 1:
                    kind = "avg_wage_per_day"
                else:
                    kind = "other"
            else:
                kind = "unknown"
                warn("unknown_label", f"Row {r}: unrecognised label '{raw.strip()}'.", r)
            row_has_cells = any(ws.cell(r, c).value is not None for c in range(first_emp, max_col + 1))
            if kind == "other" and not row_has_cells:
                continue
            if kind == "avg_wage_per_day" and not row_has_cells:
                continue
            idx = None
            if kind == "entry":
                entry_idx += 1
                idx = entry_idx
            if kind != "other":
                kind_rows[kind] += 1
            if entry_date:
                ctx["dated_rows"] += 1
            sec.rows.append((r, kind, raw.strip(), idx, entry_date))
            if key:
                last_key = key
            # ---- cells ----
            summary_seen = 0
            for c in range(first_emp, max_col + 1):
                cell = ws.cell(r, c)
                v = cell.value
                col = get_column_letter(c)
                is_emp = col in ecols
                formula = v if isinstance(v, str) and v.startswith("=") else None
                if v is None and not (is_emp and kind in INPUT_KINDS):
                    continue
                pc = PCell(row=r, col=col, kind=kind, row_label=raw.strip(), entry_index=idx,
                           entry_date=entry_date)
                if is_emp:
                    pc.employee_raw, pc.employee_norm = ecols[col]
                if formula:
                    pc.formula = formula
                    cv = wsv.cell(r, c).value
                    if isinstance(cv, str) and cv.startswith("#"):
                        pc.cached_error = cv
                    elif _is_num(cv):
                        pc.value_num = float(cv)
                    elif cv is not None:
                        pc.value_text = str(cv)
                    if not is_emp:
                        pc.kind = _extra_kind(kind, summary_seen)
                        summary_seen += 1
                elif _is_num(v):
                    pc.value_num = float(v)
                    if not is_emp:
                        pc.kind = _extra_kind(kind, summary_seen)
                        summary_seen += 1
                elif isinstance(v, str):
                    pc.value_text = v.strip()
                    pc.kind = "note"
                sec.cells.append(pc)
        if total_row:
            ctx["numeric_entry_rows"] += sum(
                1 for r in range(sec.header_row + 1, total_row)
                if any(_is_num(ws.cell(r, int(column_index_from_string(c))).value) for c in ecols))
        _detect_rate(ws, sec, prof)
    return sections


def parse_workbook(path, profile=None) -> ParseResult:
    prof = profile or load_profile()
    wf = load_workbook(path)
    wv = load_workbook(path, data_only=True)
    ctx = {"warnings": [], "raw_names": defaultdict(Counter), "kind_rows": Counter(), "numeric_entry_rows": 0, "dated_rows": 0}
    sections, week_sheets = [], []
    for name in wf.sheetnames:
        if prof.get("sheet") and name != prof["sheet"]:
            continue
        secs = _parse_sheet(wf[name], wv[name], prof, ctx)
        if secs:
            sections += secs
            week_sheets.append(name)
    warnings, raw_names, kind_rows = ctx["warnings"], ctx["raw_names"], ctx["kind_rows"]
    numeric_entry_rows, dated_rows = ctx["numeric_entry_rows"], ctx["dated_rows"]
    first_sheet = week_sheets[0] if week_sheets else wf.sheetnames[0]
    # ---- report ----
    cell_kinds, n_formulas, n_errors = Counter(), 0, 0
    for sec in sections:
        for pc in sec.cells:
            cell_kinds[pc.kind] += 1
            if pc.formula:
                n_formulas += 1
            if pc.cached_error:
                n_errors += 1
    names = {n: c for n, c in ((n, sum(raw_names[n].values())) for n in raw_names)}
    ordered = sorted(names)
    suggestions = []
    for i, a in enumerate(ordered):
        for b in ordered[i + 1:]:
            if a[:1] == b[:1] and levenshtein(a, b) <= prof["alias_max_distance"]:
                canon, alias = (a, b) if (names[a], b) >= (names[b], a) else (b, a)
                suggestions.append({"alias_norm": alias, "canonical_norm": canon,
                                    "raw_variants": {n: dict(raw_names[n]) for n in (alias, canon)}})
    cb_ob = []
    for a, b in zip(sections, sections[1:]):
        if a.sheet != b.sheet:
            continue
        cbs = {pc.employee_norm: pc.value_num for pc in a.cells if pc.kind == "cb" and pc.value_num is not None}
        for pc in b.cells:
            if pc.kind == "ob" and pc.value_num is not None and pc.employee_norm in cbs:
                d = round(pc.value_num - cbs[pc.employee_norm], 6)
                if d:
                    cb_ob.append({"from_week": a.seq, "to_week": b.seq, "employee": pc.employee_norm, "diff": d})
    report = {
        "sheet": first_sheet, "sheets": [{"name": n, "weeks": sum(1 for x in sections if x.sheet == n)} for n in week_sheets],
        "sections": len(sections),
        "row_kinds": dict(kind_rows), "cell_kinds": dict(cell_kinds),
        "formulas": n_formulas, "cached_error_cells": n_errors,
        "numeric_entry_rows": numeric_entry_rows, "rows_with_own_date": dated_rows,
        "employees": {n: {"count": names[n], "raw": dict(raw_names[n])} for n in ordered},
        "employee_header_cells": sum(names.values()),
        "alias_suggestions": suggestions,
        "warnings": warnings,
        "cb_to_next_ob_differences": cb_ob,
        "unconfirmed_questions": [
            "Meaning of the 'pc' row (it feeds TOTAL).", "Meaning of 'waste' and its percentage cell.",
            "Meaning of Days, Avg pro and the unlabelled Wages / Days row.",
            "Why the wage rate is 7 instead of 9 in some weeks.",
            "Whether weeks that cross a month count toward the start month (default: start month).",
        ],
    }
    return ParseResult(path=str(path), sheet_name=first_sheet, sections=sections, report=report, sheets=week_sheets)


if __name__ == "__main__":
    import sys
    res = parse_workbook(sys.argv[1])
    print(json.dumps(res.report, indent=2, default=str))
