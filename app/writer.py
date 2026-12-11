"""Safe in-place editing of input cells by patching the workbook's XML.

Why not load/save with openpyxl? A round trip rewrites the whole package and drops
every cached formula value. Here only the edited cells (and the cached results of
formulas that depend on them) are changed inside xl/worksheets/<sheet>.xml, plus a
single `fullCalcOnLoad` attribute in xl/workbook.xml so Excel recalculates when it
next opens the file. Every other package part stays byte-identical, and the result
is verified before the original is replaced.

A cell that has no element in the file yet is created with the style of its nearest
neighbour (same row, else same column), so new entries look like the existing ones.
"""
import math
import os
import re
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from .db import file_sha256
from .formula_eval import EvalError, Sheet, Unsupported, evaluate_all
from .parser import load_eval_cells

UNSUPPORTED_PARTS = ("xl/drawings/", "xl/charts/", "xl/pivotTables/", "xl/pivotCache/", "xl/externalLinks/",
                     "xl/vbaProject.bin", "xl/embeddings/", "xl/slicers/", "xl/tables/")
CELL_RE = re.compile(r'<c r="([A-Z]+[0-9]+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
COORD_RE = re.compile(r"^([A-Z]+)([0-9]+)$")
LABEL_COL_INDEX = 2  # column B holds row labels / dates; it is never used as a style template for numbers


class WriterError(Exception):
    pass


class ReadOnlyWorkbook(WriterError):
    """The workbook has features this writer cannot guarantee to preserve."""


class StaleWorkbook(WriterError):
    """The file changed since it was last imported."""


class WorkbookLocked(WriterError):
    """The file is open elsewhere (usually Excel) and cannot be replaced right now."""


class UnsupportedEdit(WriterError):
    pass


def fmt_num(x) -> str:
    x = float(x)
    if x.is_integer() and abs(x) < 1e15:
        return str(int(x))
    return repr(x)


def _sheet_part(zf, sheet_name):
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rid = None
    for s in wb.find("m:sheets", NS):
        if sheet_name is None or s.get("name") == sheet_name:
            rid = s.get("{%s}id" % NS["r"])
            break
    if rid is None:
        raise WriterError(f"Sheet '{sheet_name}' not found.")
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    for rel in rels:
        if rel.get("Id") == rid:
            t = rel.get("Target")
            return t.lstrip("/") if t.startswith("/") else "xl/" + t
    raise WriterError("Sheet relationship not found.")


def _differs(a, b):
    if a is None and b is None:
        return False
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return not math.isclose(float(a), float(b), rel_tol=1e-9, abs_tol=1e-9)
    return a != b


def _split(coord):
    m = COORD_RE.match(coord)
    return m.group(1), int(m.group(2))


def _style_for(cells_map, coord, text=False):
    """Style id of the nearest comparable existing cell (never a formula cell)."""
    col, row = _split(coord)
    ci = column_index_from_string(col)

    def style_of(c):
        v = cells_map.get(c)
        if not v or "<f" in (v[1] or ""):
            return None
        m = re.search(r'\ss="(\d+)"', v[0])
        return m.group(1) if m else None

    if not text:
        for d in range(1, 12):
            for cj in (ci - d, ci + d):
                if cj > LABEL_COL_INDEX:
                    s = style_of(f"{get_column_letter(cj)}{row}")
                    if s:
                        return s
    for d in range(0, 40):
        for r in ({row - d, row + d} if d else {row}):
            if r >= 1:
                s = style_of(f"{col}{r}")
                if s:
                    return s
    return None


def _insert_cell(xml, coord, cell_xml):
    col, row = _split(coord)
    ci = column_index_from_string(col)
    m = re.search(rf'<row r="{row}"([^>]*?)(/>|>(.*?)</row>)', xml, re.S)
    if m is None:
        raise UnsupportedEdit(f"Row {row} does not exist in the file.")
    if m.group(2) == "/>":
        raise UnsupportedEdit(f"Row {row} has no cells in the file; add a value there in Excel first.")
    attrs, body = m.group(1), m.group(3)
    pos = len(body)
    for cm in CELL_RE.finditer(body):
        if column_index_from_string(_split(cm.group(1))[0]) > ci:
            pos = cm.start()
            break
    new_body = body[:pos] + cell_xml + body[pos:]
    sp = re.search(r'\sspans="(\d+):(\d+)"', attrs)
    if sp:
        lo, hi = int(sp.group(1)), int(sp.group(2))
        attrs = attrs.replace(sp.group(0), f' spans="{min(lo, ci)}:{max(hi, ci)}"')
    return xml[:m.start()] + f'<row r="{row}"{attrs}>{new_body}</row>' + xml[m.end():]


def plan_edits(path, sheet_name, edits):
    """Pure planning step (no disk writes). `edits`: [{"coord", "value"} | {"coord", "text"}]."""
    norm = {}
    for e in edits:
        coord = str(e["coord"]).upper()
        if not COORD_RE.match(coord):
            raise UnsupportedEdit(f"'{coord}' is not a cell address.")
        if e.get("text") is not None:
            t = str(e["text"])
            if len(t) > 40 or re.search(r"[\x00-\x1f<>&]", t):
                raise UnsupportedEdit("Text contains characters that are not allowed.")
            norm[coord] = {"text": t}
        else:
            v = e.get("value")
            if v is not None:
                v = float(v)
                if not math.isfinite(v):
                    raise UnsupportedEdit("Value must be a finite number.")
            norm[coord] = {"value": v}
    if not norm:
        raise UnsupportedEdit("Nothing to change.")

    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        bad = [n for n in names if n.startswith(UNSUPPORTED_PARTS)]
        if bad:
            raise ReadOnlyWorkbook(f"Workbook contains features that cannot be preserved safely ({bad[0]}). It is read-only.")
        sheet_part = _sheet_part(zf, sheet_name)
        sheet_xml = zf.read(sheet_part).decode("utf-8")
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
    if "<sheetProtection" in sheet_xml or "<workbookProtection" in wb_xml:
        raise ReadOnlyWorkbook("Workbook or sheet protection is enabled. It is read-only.")

    cell_map = {m.group(1): (m.group(2), m.group(3) or "") for m in CELL_RE.finditer(sheet_xml)}
    old_values = {}
    for coord, e in norm.items():
        if coord not in cell_map:
            old_values[coord] = None
            continue
        attrs, body = cell_map[coord]
        if "<f" in body:
            raise UnsupportedEdit(f"{coord} contains a formula and cannot be edited here.")
        tm = re.search(r'\st="([^"]*)"', attrs)
        t = tm.group(1) if tm else None
        vm = re.search(r"<v>(.*?)</v>", body)
        if "text" in e:
            if t is None and vm:
                raise UnsupportedEdit(f"{coord} holds a number, not a text label.")
            if t not in (None, "s", "inlineStr", "str"):
                raise UnsupportedEdit(f"{coord} cannot hold a text label.")
            old_values[coord] = None
        else:
            if t not in (None, "n"):
                raise UnsupportedEdit(f"{coord} does not hold a number.")
            old_values[coord] = float(vm.group(1)) if vm else None

    # recompute every formula with the new inputs to learn which cached results change
    orig = load_eval_cells(path, sheet_name)
    cells = dict(orig)
    for coord, e in norm.items():
        if "text" in e:
            cells[coord] = (None, e["text"])
        elif e["value"] is None:
            cells.pop(coord, None)
        else:
            cells[coord] = (None, e["value"])
    results = evaluate_all(cells)
    changes, unsupported = {}, 0
    for c, (tag, val) in results.items():
        cached = orig[c][1]
        if tag == "unsupported":
            unsupported += 1
        elif tag == "err":
            if cached != val:
                changes[c] = ("e", val)
        elif isinstance(val, str):
            if cached != val:
                changes[c] = ("str", val)
        elif _differs(val, cached if not isinstance(cached, str) else None):
            changes[c] = ("n", val)

    def edit_xml(coord, e, attrs):
        a = re.sub(r'\st="[^"]*"', "", attrs)
        if "text" in e:
            return f'<c r="{coord}"{a} t="inlineStr"><is><t>{escape(e["text"])}</t></is></c>'
        if e["value"] is None:
            return f'<c r="{coord}"{a}/>'
        return f'<c r="{coord}"{a}><v>{fmt_num(e["value"])}</v></c>'

    def repl(m):
        c = m.group(1)
        if c in norm:
            return edit_xml(c, norm[c], m.group(2))
        if c in changes:
            kind, val = changes[c]
            a = re.sub(r'\st="[^"]*"', "", m.group(2))
            fm = re.match(r"\s*(<f\b[^>]*/>|<f\b[^>]*>.*?</f>)", m.group(3) or "", re.S)
            f_part = fm.group(1) if fm else ""
            if kind == "e":
                return f'<c r="{c}"{a} t="e">{f_part}<v>{val}</v></c>'
            if kind == "str":
                return f'<c r="{c}"{a} t="str">{f_part}<v>{escape(val)}</v></c>'
            return f'<c r="{c}"{a}>{f_part}<v>{fmt_num(val)}</v></c>'
        return m.group(0)

    new_sheet = CELL_RE.sub(repl, sheet_xml)
    inserted = {}
    for coord, e in norm.items():
        if coord in cell_map:
            continue
        if "value" in e and e["value"] is None:
            continue  # clearing a cell that does not exist: nothing to do
        sid = _style_for(cell_map, coord, text=("text" in e))
        attrs = f' s="{sid}"' if sid else ""
        new_sheet = _insert_cell(new_sheet, coord, edit_xml(coord, e, attrs))
        inserted[coord] = sid

    def calc_repl(m):
        a = m.group(1)
        return m.group(0) if "fullCalcOnLoad" in a else f'<calcPr{a} fullCalcOnLoad="1"{m.group(2)}>'
    if "<calcPr" in wb_xml:
        new_wb = re.sub(r"<calcPr\b([^>]*?)(/?)>", calc_repl, wb_xml, count=1)
    else:
        new_wb = wb_xml.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')
    return {"sheet_part": sheet_part, "new_sheet": new_sheet, "new_wb": new_wb, "changes": changes,
            "old_values": old_values, "unsupported_formulas": unsupported, "targets": set(norm), "inserted": inserted}


def _write_zip(src, dest, replacements, drop=(), add=None):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dest, "w") as zout:
        for info in zin.infolist():
            if info.filename in drop:
                continue
            data = replacements.get(info.filename, None)
            data = zin.read(info.filename) if data is None else data.encode("utf-8")
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = info.compress_type
            zi.external_attr = info.external_attr
            zout.writestr(zi, data)
        for name, data in (add or {}).items():
            zi = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
            zi.compress_type = zipfile.ZIP_DEFLATED
            zout.writestr(zi, data.encode("utf-8"))


def verify(orig_path, new_path, plan, sheet_name):
    """Returns a list of problems (empty = verified)."""
    problems = []
    spans = lambda s: re.sub(r' spans="[^"]*"', "", s)
    try:
        with zipfile.ZipFile(orig_path) as a, zipfile.ZipFile(new_path) as b:
            if a.namelist() != b.namelist():
                problems.append("Package part list changed.")
            for n in a.namelist():
                if n in (plan["sheet_part"], "xl/workbook.xml"):
                    continue
                if a.read(n) != b.read(n):
                    problems.append(f"Part {n} changed unexpectedly.")
            if a.read("xl/workbook.xml").decode().replace(' fullCalcOnLoad="1"', "") != \
               b.read("xl/workbook.xml").decode().replace(' fullCalcOnLoad="1"', ""):
                problems.append("workbook.xml changed beyond fullCalcOnLoad.")
            sa, sb = a.read(plan["sheet_part"]).decode(), b.read(plan["sheet_part"]).decode()
    except Exception as exc:
        return [f"Could not compare packages: {exc}"]
    if spans(CELL_RE.sub("", sa)) != spans(CELL_RE.sub("", sb)):
        problems.append("Sheet XML outside cells changed.")
    ca = {m.group(1): m.group(0) for m in CELL_RE.finditer(sa)}
    cb = {m.group(1): m.group(0) for m in CELL_RE.finditer(sb)}
    if not set(ca) <= set(cb) or set(cb) - set(ca) != set(plan["inserted"]):
        problems.append("Set of cells changed unexpectedly.")
    allowed = set(plan["changes"]) | set(plan["targets"])
    diff = {c for c in ca if ca[c] != cb.get(c)}
    if not diff <= allowed:
        problems.append(f"Unexpected cell changes: {sorted(diff - allowed)[:5]}")
    for coord, sid in plan["inserted"].items():
        if (sid and f' s="{sid}"' not in cb.get(coord, "")) or (not sid and ' s="' in cb.get(coord, "")):
            problems.append(f"Inserted cell {coord} did not get the expected style.")
    try:
        wa, wb_ = load_workbook(orig_path), load_workbook(new_path)
        sa_, sb_ = wa[sheet_name] if sheet_name else wa.worksheets[0], wb_[sheet_name] if sheet_name else wb_.worksheets[0]
        for row in sa_.iter_rows():
            for c in row:
                if c.coordinate in plan["inserted"]:
                    continue  # created on purpose; its style is checked against the template above
                d = sb_[c.coordinate]
                if c._style != d._style:
                    problems.append(f"Style changed at {c.coordinate}")
                    break
                if isinstance(c.value, str) and c.value.startswith("=") and c.value != d.value:
                    problems.append(f"Formula changed at {c.coordinate}")
                    break
        if sa_.dimensions != sb_.dimensions and not plan["inserted"]:
            problems.append("Worksheet dimensions changed.")
        for k, dim in sa_.row_dimensions.items():
            if dim.height != sb_.row_dimensions[k].height:
                problems.append(f"Row height changed at {k}")
                break
        for k, dim in sa_.column_dimensions.items():
            if dim.width != sb_.column_dimensions[k].width:
                problems.append(f"Column width changed at {k}")
                break
    except Exception as exc:
        problems.append(f"Workbook does not reopen cleanly: {exc}")
        return problems
    try:
        cells = load_eval_cells(new_path, sheet_name)
        for c, (tag, val) in evaluate_all(cells).items():
            cached = cells[c][1]
            if tag == "ok" and not isinstance(val, str) and _differs(val, cached):
                problems.append(f"Cached value at {c} is inconsistent")
                break
            if tag == "err" and cached != val:
                problems.append(f"Cached error at {c} is inconsistent")
                break
    except Exception as exc:
        problems.append(f"Consistency check failed: {exc}")
    return problems


def _probe_writable(path):
    """Cheap early check: a workbook held open by Excel on Windows refuses write access."""
    try:
        with open(path, "r+b"):
            pass
    except PermissionError:
        raise WorkbookLocked("The workbook is open in Excel and cannot be written right now.")


def edit_cells(path, sheet_name, edits, expected_sha, backup_cb=None, discard_backup_cb=None):
    """Apply a batch of edits atomically: hash check, lock probe, plan, write temp, verify, backup, atomic replace."""
    path = Path(path)
    if file_sha256(path) != expected_sha:
        raise StaleWorkbook("The workbook changed in Excel since it was last read.")
    _probe_writable(path)
    plan = plan_edits(path, sheet_name, edits)
    tmp = path.with_name(f".{path.stem}.edit-tmp{path.suffix}")
    try:
        _write_zip(path, tmp, {plan["sheet_part"]: plan["new_sheet"], "xl/workbook.xml": plan["new_wb"]})
        problems = verify(path, tmp, plan, sheet_name)
        if problems:
            raise WriterError("Verification failed; the workbook was not changed: " + "; ".join(problems[:3]))
        new_sha = file_sha256(tmp)
        backup = backup_cb() if backup_cb else None
        try:
            if file_sha256(path) != expected_sha:  # re-check right before replacing
                raise StaleWorkbook("The workbook changed in Excel while the edit was being prepared.")
            try:
                os.replace(tmp, path)
            except PermissionError:
                raise WorkbookLocked("The workbook is open in Excel and cannot be written right now.")
        except WriterError:
            if backup and discard_backup_cb:
                discard_backup_cb(backup)  # nothing was written, so this backup is not needed
            raise
        if file_sha256(path) != new_sha:
            raise WriterError("Post-write check failed.")
    finally:
        tmp.unlink(missing_ok=True)
    return {"old_values": plan["old_values"], "dependents_updated": len(plan["changes"]),
            "cells_written": len(plan["targets"]), "cells_created": len(plan["inserted"]),
            "unsupported_formulas": plan["unsupported_formulas"], "new_sha": new_sha, "backup": backup}


def edit_cell(path, sheet_name, coord, value, expected_sha, backup_cb=None):
    """Single numeric edit (kept for callers that edit one cell)."""
    r = edit_cells(path, sheet_name, [{"coord": coord, "value": value}], expected_sha, backup_cb)
    r["old_value"] = r["old_values"].get(coord.upper())
    r["new_value"] = value
    return r


# --------------------------------------------------------------------------------------------
# Appending a new weekly section
# --------------------------------------------------------------------------------------------
ROW_RE = re.compile(r'<row r="(\d+)"([^>]*?)(?:/>|>(.*?)</row>)', re.S)
CONTENT_RE = re.compile(r"<v>|<f\b|<is>")
LABEL_RE = re.compile(r"^\d{1,2}\.\d{1,2}\.\d{2} to \d{1,2}\.\d{1,2}\.\d{2}$")
CALC_OVERRIDE_RE = re.compile(r"<Override\b[^>]*calcChain[^>]*/>")
CALC_REL_RE = re.compile(r"<Relationship\b[^>]*calcChain[^>]*/>")


def _xml_rows(xml):
    return {int(m.group(1)): (m.group(2), m.group(3)) for m in ROW_RE.finditer(xml)}


def _last_content(rows, lo, hi):
    best = None
    for r in range(lo, hi + 1):
        body = rows.get(r, (None, None))[1]
        if body and CONTENT_RE.search(body):
            best = r
    return best


def _with_full_calc(wb_xml):
    def calc_repl(m):
        a = m.group(1)
        return m.group(0) if "fullCalcOnLoad" in a else f'<calcPr{a} fullCalcOnLoad="1"{m.group(2)}>'
    if "<calcPr" in wb_xml:
        return re.sub(r"<calcPr\b([^>]*?)(/?)>", calc_repl, wb_xml, count=1)
    return wb_xml.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')


def _profile_cols():
    from openpyxl.utils import get_column_letter as L
    from .parser import load_profile
    prof = load_profile()
    return (column_index_from_string(prof.get("count_col", "E")), column_index_from_string(prof.get("rate_label_col", "F")),
            column_index_from_string(prof.get("rate_col", "G")), L)


def _clone_block(rows, orig, tmpl, label, dst_label_row, gap_src, gap_dst_start, base_cells, link_rate=True):
    """Clone the week `tmpl` (a parser section) so that it starts at `dst_label_row` of a sheet.

    Row attributes, styles, labels and formulas are copied and re-pointed at the new rows. Input cells and notes are
    left empty. The two cells the app does not use (weekly wage total with its fixed amount, and the ratio cell) are
    not copied. When the week prices wages with a constant inside the formulas, the new week gets visible Count and
    Rate cells in its label row and its wages formulas read the rate cell, so the rate can be edited per week."""
    from openpyxl.formula.translate import Translator
    from .config import INPUT_KINDS

    cc, lc, rc, L = _profile_cols()
    delta = dst_label_row - tmpl.label_row
    last_tmpl = _last_content(rows, tmpl.label_row, max(rows))
    blank = {(c.row, c.col) for c in tmpl.cells if (c.employee_norm and c.kind in INPUT_KINDS) or c.kind == "note"}
    aux = {(c.row, c.col) for c in tmpl.cells if c.kind == "aux"}
    date_rows = {r for (r, _k, _l, _i, d) in tmpl.rows if d}
    wages_cols = {c.col for c in tmpl.cells if c.kind == "wages" and c.employee_norm}
    link = bool(link_rate and not tmpl.rate_linked and tmpl.rate_embedded is not None)
    new_formulas, new_consts, pairs = {}, {}, []

    def label_extras(cells, dst):
        """Insert the Count / Rate cells into the label row (kept in column order)."""
        by = {}
        for c in cells:
            m = re.match(r'<c r="([A-Z]+)', c)
            by[column_index_from_string(m.group(1))] = c
        count = tmpl.count_text
        cnt_xml = (f'<c r="{L(cc)}{dst}"><v>{count}</v></c>' if count and re.fullmatch(r"\d+(\.\d+)?", count)
                   else f'<c r="{L(cc)}{dst}" t="inlineStr"><is><t>{escape(count)}</t></is></c>' if count else None)
        by[cc - 1] = f'<c r="{L(cc - 1)}{dst}" t="inlineStr"><is><t>Count</t></is></c>'
        if cnt_xml:
            by[cc] = cnt_xml
        by[lc] = f'<c r="{L(lc)}{dst}" t="inlineStr"><is><t>Rate / unit</t></is></c>'
        by[rc] = f'<c r="{L(rc)}{dst}"><v>{fmt_num(tmpl.rate_embedded)}</v></c>'
        return [by[k] for k in sorted(by)]

    def clone_row(src, dst, is_block):
        attrs, body = rows[src]
        if body is None:
            return f'<row r="{dst}"{attrs}/>'
        cells = []
        for m in CELL_RE.finditer(body):
            coord, a, b = m.group(1), m.group(2), m.group(3)
            col = _split(coord)[0]
            nc = f"{col}{dst}"
            pairs.append((coord, nc))
            tm = re.search(r'\st="([^"]*)"', a)
            t = tm.group(1) if tm else None
            a_nt = re.sub(r'\st="[^"]*"', "", a)
            if is_block and src == tmpl.label_row and col == "B":
                cells.append(f'<c r="{nc}"{a_nt} t="inlineStr"><is><t>{escape(label)}</t></is></c>')
            elif is_block and (src, col) in aux:
                cells.append(f'<c r="{nc}"{a_nt}/>')
            elif is_block and b and "<f" in b:
                nf = Translator(orig[coord][0], origin=coord).translate_formula(nc)
                if link and src == tmpl.wages_row and col in wages_cols:
                    nf = re.sub(r"\*\d+(?:\.\d+)?$", f"*${L(rc)}{dst_label_row}", nf)
                new_formulas[nc] = nf
                cells.append(("F", nc, a_nt))
            elif is_block and ((src, col) in blank or (col == "B" and src in date_rows)):
                cells.append(f'<c r="{nc}"{a_nt}/>')
            elif b is None:
                cells.append(f'<c r="{nc}"{a}/>')
            else:
                cells.append(f'<c r="{nc}"{a}>{b}</c>')
                if t is None:
                    vm = re.search(r"<v>(.*?)</v>", b)
                    if vm:
                        new_consts[nc] = float(vm.group(1))
                elif t == "s":
                    new_consts[nc] = "x"      # text label (only so formulas that touch it behave as in Excel)
        if is_block and link and src == tmpl.label_row:
            cells = label_extras(cells, dst)
            new_consts[f"{L(rc)}{dst}"] = float(tmpl.rate_embedded)
        return (f'<row r="{dst}"{attrs}>', cells, "</row>")

    parts = []
    for src in gap_src:
        if src in rows:
            parts.append(clone_row(src, gap_dst_start + (src - gap_src[0]), False))
    for src in range(tmpl.label_row, last_tmpl + 1):
        if src in rows:
            parts.append(clone_row(src, src + delta, True))
    new_last = last_tmpl + delta

    cells_all = dict(base_cells)
    for nc, f in new_formulas.items():
        cells_all[nc] = (f, None)
    for nc, v in new_consts.items():
        cells_all[nc] = (None, v)
    sheet = Sheet(cells_all)
    results = {}
    for nc in new_formulas:
        try:
            results[nc] = ("ok", sheet.get(nc))
        except EvalError as e:
            results[nc] = ("err", e.code)
        except Unsupported:
            results[nc] = ("unsupported", None)

    def fcell(nc, a_nt):
        f = new_formulas[nc][1:] if new_formulas[nc].startswith("=") else new_formulas[nc]
        fx, (tag, val) = f"<f>{escape(f)}</f>", results[nc]
        if tag == "err":
            return f'<c r="{nc}"{a_nt} t="e">{fx}<v>{val}</v></c>'
        if tag == "ok":
            if isinstance(val, str):
                return f'<c r="{nc}"{a_nt} t="str">{fx}<v>{escape(val)}</v></c>'
            return f'<c r="{nc}"{a_nt}>{fx}<v>{fmt_num(val)}</v></c>'
        return f'<c r="{nc}"{a_nt}>{fx}</c>'

    out = []
    for part in parts:
        if isinstance(part, str):
            out.append(part)
        else:
            head, cells, tail = part
            out.append(head + "".join(fcell(c[1], c[2]) if isinstance(c, tuple) else c for c in cells) + tail)
    return {"rows_xml": "".join(out), "new_last": new_last, "formulas": len(new_formulas), "pairs": pairs,
            "unsupported": sum(1 for v in results.values() if v[0] == "unsupported"), "linked": link,
            "last_tmpl": last_tmpl}


def plan_append_week(path, sheet_name, label):
    """Plan a new, empty weekly section appended below the last one of a sheet, cloned from the latest week
    (row attributes, styles, labels and formulas), so it has exactly the same format. Nothing existing moves."""
    from .parser import parse_workbook

    label = " ".join(str(label).split())
    if not LABEL_RE.match(label):
        raise UnsupportedEdit("The week label must look like 14.11.26 to 20.11.26.")
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        bad = [n for n in names if n.startswith(UNSUPPORTED_PARTS)]
        if bad:
            raise ReadOnlyWorkbook(f"Workbook contains features that cannot be preserved safely ({bad[0]}). It is read-only.")
        sheet_part = _sheet_part(zf, sheet_name)
        sheet_xml = zf.read(sheet_part).decode("utf-8")
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        ct_xml = zf.read("[Content_Types].xml").decode("utf-8")
        rels_xml = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    if "<sheetProtection" in sheet_xml or "<workbookProtection" in wb_xml:
        raise ReadOnlyWorkbook("Workbook or sheet protection is enabled. It is read-only.")
    for tag in ("<mergeCell", "<conditionalFormatting", "<dataValidation", "<tableParts"):
        if tag in sheet_xml:
            raise ReadOnlyWorkbook("This workbook uses merged cells, conditional formatting or validation, which a new week "
                                   "cannot copy safely. Add the week in Excel.")

    parsed = parse_workbook(path)
    secs = [x for x in parsed.sections if x.sheet == (sheet_name or parsed.sheet_name)]
    if not secs:
        raise UnsupportedEdit("This sheet has no weeks to copy the layout from.")
    tmpl = secs[-1]
    rows = _xml_rows(sheet_xml)
    last_tmpl = _last_content(rows, tmpl.label_row, max(rows))
    if last_tmpl is None:
        raise UnsupportedEdit("Could not read the layout of the latest week.")
    # Spacing between weeks varies in real workbooks (1 to 10 blank rows). Use the most common gap among the
    # last 8 weeks and clone the styled spacer rows (if any) from the latest week pair that had exactly that gap.
    pair_gaps = []
    for a_, b_ in zip(secs, secs[1:]):
        lp = _last_content(rows, a_.label_row, b_.label_row - 1)
        if lp is not None:
            pair_gaps.append(list(range(lp + 1, b_.label_row)))
    if pair_gaps:
        size = Counter(len(g) for g in pair_gaps[-8:]).most_common(1)[0][0]
        gap_src = next(g for g in reversed(pair_gaps) if len(g) == size)
    else:
        gap_src = [last_tmpl + 1, last_tmpl + 2]
    xml_last = max(rows)
    new_start = xml_last + 1 + len(gap_src)
    orig = load_eval_cells(path, sheet_name)
    blk = _clone_block(rows, orig, tmpl, label, new_start, gap_src if pair_gaps else [], xml_last + 1, orig)
    rows_xml, new_last = blk["rows_xml"], blk["new_last"]
    new_sheet = sheet_xml.replace("</sheetData>", rows_xml + "</sheetData>", 1)
    dm = re.search(r'<dimension ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>', new_sheet)
    if dm:
        new_sheet = new_sheet.replace(
            dm.group(0), f'<dimension ref="{dm.group(1)}{dm.group(2)}:{dm.group(3)}{max(int(dm.group(4)), new_last)}"/>', 1)

    drop, new_ct, new_rels = [], ct_xml, rels_xml
    if "xl/calcChain.xml" in names:   # Excel rebuilds this index itself; a stale one would trigger a repair prompt
        drop.append("xl/calcChain.xml")
        new_ct, new_rels = CALC_OVERRIDE_RE.sub("", ct_xml), CALC_REL_RE.sub("", rels_xml)
    return {"sheet_part": sheet_part, "new_sheet": new_sheet, "new_wb": _with_full_calc(wb_xml), "new_ct": new_ct,
            "new_rels": new_rels, "drop": drop, "rows_xml": rows_xml, "label": label, "pairs": blk["pairs"],
            "first_row": new_start, "last_row": new_last, "formulas": blk["formulas"], "unsupported": blk["unsupported"],
            "tmpl_kinds": [k for (_r, k, *_x) in tmpl.rows], "tmpl_cols": [(c, h) for c, h, _n in tmpl.columns],
            "tmpl_seq": tmpl.seq, "old_sections": len(parsed.sections), "old_formulas": parsed.report["formulas"],
            "sheet": tmpl.sheet, "linked": blk["linked"]}


def verify_append(orig_path, new_path, plan, sheet_name):
    """Returns a list of problems (empty = verified)."""
    from .config import INPUT_KINDS
    from .parser import parse_workbook
    problems = []
    try:
        with zipfile.ZipFile(orig_path) as a, zipfile.ZipFile(new_path) as b:
            expect = [n for n in a.namelist() if n not in plan["drop"]]
            if b.namelist() != expect:
                problems.append("Package part list is not as expected.")
            special = {plan["sheet_part"], "xl/workbook.xml", "[Content_Types].xml", "xl/_rels/workbook.xml.rels"}
            for n in expect:
                if n not in special and a.read(n) != b.read(n):
                    problems.append(f"Part {n} changed unexpectedly.")
            if a.read("xl/workbook.xml").decode().replace(' fullCalcOnLoad="1"', "") != \
               b.read("xl/workbook.xml").decode().replace(' fullCalcOnLoad="1"', ""):
                problems.append("workbook.xml changed beyond fullCalcOnLoad.")
            if CALC_OVERRIDE_RE.sub("", a.read("[Content_Types].xml").decode()) != b.read("[Content_Types].xml").decode():
                problems.append("[Content_Types].xml changed unexpectedly.")
            if CALC_REL_RE.sub("", a.read("xl/_rels/workbook.xml.rels").decode()) != b.read("xl/_rels/workbook.xml.rels").decode():
                problems.append("workbook.xml.rels changed unexpectedly.")
            for part in special:
                ET.fromstring(b.read(part))      # every touched XML part must be well-formed
            sa, sb = a.read(plan["sheet_part"]).decode(), b.read(plan["sheet_part"]).decode()
    except Exception as exc:
        return [f"Could not compare packages: {exc}"]
    dim = re.compile(r'<dimension ref="[^"]*"/>')
    if dim.sub("", sb.replace(plan["rows_xml"], "", 1)) != dim.sub("", sa):
        problems.append("Existing rows changed.")
    try:
        wa, wb_ = load_workbook(orig_path), load_workbook(new_path)
        sa_, sb_ = wa[sheet_name] if sheet_name else wa.worksheets[0], wb_[sheet_name] if sheet_name else wb_.worksheets[0]
        if sb_.max_row != plan["last_row"]:
            problems.append("Worksheet does not end where expected.")
        for row in sa_.iter_rows():
            for c in row:
                d = sb_[c.coordinate]
                if c._style != d._style or c.value != d.value:
                    problems.append(f"Existing cell {c.coordinate} changed")
                    break
            else:
                continue
            break
        for src, dst in plan["pairs"]:
            if sa_[src]._style != sb_[dst]._style:
                problems.append(f"New cell {dst} does not have the format of {src}")
                break
        for k, dim_ in sa_.row_dimensions.items():
            if dim_.height != sb_.row_dimensions[k].height:
                problems.append(f"Row height changed at {k}")
                break
    except Exception as exc:
        problems.append(f"Workbook does not reopen cleanly: {exc}")
        return problems
    try:
        res = parse_workbook(new_path)
        new = [x for x in res.sections if x.sheet == plan["sheet"]][-1]
        if len(res.sections) != plan["old_sections"] + 1:
            problems.append("The new week was not recognised as one extra section.")
        elif new.label_raw.strip() != plan["label"]:
            problems.append("The new week has the wrong date label.")
        elif [k for (_r, k, *_x) in new.rows] != plan["tmpl_kinds"]:
            problems.append("The new week does not have the same rows as the week it was copied from.")
        elif [(c, h) for c, h, _n in new.columns] != plan["tmpl_cols"]:
            problems.append("The new week does not have the same employee columns.")
        elif any(c.value_num is not None or c.value_text for c in new.cells if c.employee_norm and c.kind in INPUT_KINDS):
            problems.append("The new week is not empty.")
        elif res.report["formulas"] != plan["old_formulas"] + plan["formulas"]:
            problems.append("Unexpected number of formulas.")
        cells = load_eval_cells(new_path, sheet_name)
        for c, (tag, val) in evaluate_all(cells).items():
            cached = cells[c][1]
            if tag == "ok" and not isinstance(val, str) and _differs(val, cached):
                problems.append(f"Cached value at {c} is inconsistent")
                break
            if tag == "err" and cached != val:
                problems.append(f"Cached error at {c} is inconsistent")
                break
    except Exception as exc:
        problems.append(f"Consistency check failed: {exc}")
    return problems


def append_week(path, sheet_name, label, expected_sha, backup_cb=None, discard_backup_cb=None):
    """Append an empty week below the last one: hash check, lock probe, plan, write temp, verify, backup, atomic replace."""
    path = Path(path)
    if file_sha256(path) != expected_sha:
        raise StaleWorkbook("The workbook changed in Excel since it was last read.")
    _probe_writable(path)
    plan = plan_append_week(path, sheet_name, label)
    tmp = path.with_name(f".{path.stem}.week-tmp{path.suffix}")
    try:
        _write_zip(path, tmp, {plan["sheet_part"]: plan["new_sheet"], "xl/workbook.xml": plan["new_wb"],
                               "[Content_Types].xml": plan["new_ct"], "xl/_rels/workbook.xml.rels": plan["new_rels"]}, drop=plan["drop"])
        problems = verify_append(path, tmp, plan, sheet_name)
        if problems:
            raise WriterError("Verification failed; the workbook was not changed: " + "; ".join(problems[:3]))
        new_sha = file_sha256(tmp)
        backup = backup_cb() if backup_cb else None
        try:
            if file_sha256(path) != expected_sha:
                raise StaleWorkbook("The workbook changed in Excel while the new week was being prepared.")
            try:
                os.replace(tmp, path)
            except PermissionError:
                raise WorkbookLocked("The workbook is open in Excel and cannot be written right now.")
        except WriterError:
            if backup and discard_backup_cb:
                discard_backup_cb(backup)
            raise
        if file_sha256(path) != new_sha:
            raise WriterError("Post-write check failed.")
    finally:
        tmp.unlink(missing_ok=True)
    return {"label": plan["label"], "first_row": plan["first_row"], "last_row": plan["last_row"],
            "formulas_created": plan["formulas"], "unsupported_formulas": plan["unsupported"],
            "copied_from_week": plan["tmpl_seq"], "new_sha": new_sha, "backup": backup}
