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
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from .db import file_sha256
from .formula_eval import evaluate_all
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


def _write_zip(src, dest, replacements):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dest, "w") as zout:
        for info in zin.infolist():
            data = replacements.get(info.filename, None)
            data = zin.read(info.filename) if data is None else data.encode("utf-8")
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = info.compress_type
            zi.external_attr = info.external_attr
            zout.writestr(zi, data)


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
