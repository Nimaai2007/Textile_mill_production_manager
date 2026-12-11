"""Structural changes to a weekly workbook, made by patching the XML so nothing else in the file is touched:

* set_week_rate  - give a week a visible Count and Rate cell and link its wages formulas to the rate
* roster_change  - add or remove one employee column inside the latest week of a sheet
* add_sheet      - create a new year sheet (same sheet settings, first empty week cloned from the latest week)

Every operation: hash check, lock probe, plan, write a temp file, verify it independently, take a backup, then
atomically replace the original. If anything fails the workbook is left exactly as it was."""
import math
import os
import re
import uuid
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string as CI, get_column_letter as L

from . import writer as W
from .config import INPUT_KINDS
from .db import file_sha256
from .formula_eval import evaluate_all
from .parser import load_eval_cells, norm_name, parse_workbook
from .writer import (CELL_RE, ROW_RE, ReadOnlyWorkbook, StaleWorkbook, UnsupportedEdit, WorkbookLocked, WriterError,
                     _differs, _insert_cell, _last_content, _sheet_part, _split, _with_full_calc, _xml_rows, fmt_num)

REF_RE = re.compile(r"(?<![A-Za-z0-9_.$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![A-Za-z0-9_(])")
BAD_TEXT = re.compile(r"[\x00-\x1f<>&\"]")


# ------------------------------------------------------------------------------------------- package helpers
def _open_package(path, sheet_name):
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        bad = [n for n in names if n.startswith(W.UNSUPPORTED_PARTS)]
        if bad:
            raise ReadOnlyWorkbook(f"Workbook contains features that cannot be preserved safely ({bad[0]}). It is read-only.")
        part = _sheet_part(zf, sheet_name)
        pkg = {"names": names, "sheet_part": part, "sheet": zf.read(part).decode("utf-8"),
               "wb": zf.read("xl/workbook.xml").decode("utf-8"), "ct": zf.read("[Content_Types].xml").decode("utf-8"),
               "rels": zf.read("xl/_rels/workbook.xml.rels").decode("utf-8"),
               "app": zf.read("docProps/app.xml").decode("utf-8") if "docProps/app.xml" in names else None}
    if "<sheetProtection" in pkg["sheet"] or "<workbookProtection" in pkg["wb"]:
        raise ReadOnlyWorkbook("Workbook or sheet protection is enabled. It is read-only.")
    for tag in ("<mergeCell", "<conditionalFormatting", "<dataValidation", "<tableParts"):
        if tag in pkg["sheet"]:
            raise ReadOnlyWorkbook("This sheet uses merged cells, conditional formatting or validation, which this change "
                                   "cannot preserve safely. Make the change in Excel.")
    return pkg


def _si_for(xml, coords):
    """Shared-formula group ids used by the given cells."""
    out = set()
    for m in CELL_RE.finditer(xml):
        if m.group(1) in coords:
            sm = re.search(r'<f\b[^>]*\bt="shared"[^>]*\bsi="(\d+)"|<f\b[^>]*\bsi="(\d+)"[^>]*\bt="shared"', m.group(3) or "")
            if sm:
                out.add(sm.group(1) or sm.group(2))
    return out


def _unshare(xml, si_set, formulas):
    """Replace every cell of the given shared-formula groups by an explicit formula (identical meaning)."""
    if not si_set:
        return xml

    def repl(m):
        coord, attrs, body = m.group(1), m.group(2), m.group(3) or ""
        fm = re.match(r"\s*(<f\b[^>]*?(?:/>|>.*?</f>))", body, re.S)
        if not fm or 't="shared"' not in fm.group(1):
            return m.group(0)
        sim = re.search(r'\bsi="(\d+)"', fm.group(1))
        if not sim or sim.group(1) not in si_set:
            return m.group(0)
        f = formulas[coord][0]
        return f'<c r="{coord}"{attrs}><f>{escape(f[1:])}</f>{body[fm.end():]}</c>'
    return CELL_RE.sub(repl, xml)


def _apply_changes(xml, changes):
    def repl(m):
        c = m.group(1)
        if c not in changes:
            return m.group(0)
        kind, val = changes[c]
        a = re.sub(r'\st="[^"]*"', "", m.group(2))
        fm = re.match(r"\s*(<f\b[^>]*/>|<f\b[^>]*>.*?</f>)", m.group(3) or "", re.S)
        f_part = fm.group(1) if fm else ""
        if kind == "e":
            return f'<c r="{c}"{a} t="e">{f_part}<v>{val}</v></c>'
        if kind == "str":
            return f'<c r="{c}"{a} t="str">{f_part}<v>{escape(val)}</v></c>'
        return f'<c r="{c}"{a}>{f_part}<v>{fmt_num(val)}</v></c>'
    return CELL_RE.sub(repl, xml)


def _refresh_cached(path, sheet_name, sheet_part, sheet_xml, repl, drop=(), add=None):
    """Recompute every formula of the sheet with the new structure and store the results as cached values."""
    path = Path(path)
    tmp = path.with_name(f".{path.stem}.calc-tmp{path.suffix}")
    try:
        r = dict(repl)
        r[sheet_part] = sheet_xml
        W._write_zip(path, tmp, r, drop=drop, add=add)
        cells = load_eval_cells(tmp, sheet_name)
    finally:
        tmp.unlink(missing_ok=True)
    changes = {}
    for c, (tag, val) in evaluate_all(cells).items():
        cached = cells[c][1]
        if tag == "unsupported":
            continue
        if tag == "err":
            if cached != val:
                changes[c] = ("e", val)
        elif isinstance(val, str):
            if cached != val:
                changes[c] = ("str", val)
        elif _differs(val, cached if not isinstance(cached, str) else None):
            changes[c] = ("n", val)
    return _apply_changes(sheet_xml, changes), len(changes)


def _has_content(xml, coord):
    m = re.search(rf'<c r="{coord}"([^>]*?)(?:/>|>(.*?)</c>)', xml, re.S)
    return bool(m and m.group(2) and re.search(r"<v>|<is>|<f", m.group(2)))


def _set_cell(xml, coord, text=None, number=None):
    m = re.search(rf'<c r="{coord}"([^>]*?)(?:/>|>(.*?)</c>)', xml, re.S)
    if m and m.group(2) and "<f" in m.group(2):
        raise UnsupportedEdit(f"{coord} contains a formula and cannot be changed here.")
    if text is not None:
        mk = lambda a: f'<c r="{coord}"{a} t="inlineStr"><is><t>{escape(text)}</t></is></c>'
    elif number is not None:
        mk = lambda a: f'<c r="{coord}"{a}><v>{fmt_num(number)}</v></c>'
    else:
        mk = lambda a: f'<c r="{coord}"{a}/>'
    if m:
        return xml[:m.start()] + mk(re.sub(r'\st="[^"]*"', "", m.group(1))) + xml[m.end():]
    if text is None and number is None:
        return xml
    return _insert_cell(xml, coord, mk(""))


def _replace_formula(xml, coord, new_formula):
    def repl(m):
        if m.group(1) != coord:
            return m.group(0)
        a = re.sub(r'\st="[^"]*"', "", m.group(2))
        return f'<c r="{coord}"{a}><f>{escape(new_formula)}</f></c>'
    return CELL_RE.sub(repl, xml)


def _semantic_compare(orig_path, new_path, sheet_name, skip_rows=(), allowed_formula=(), allowed_value=()):
    """Cells outside the allowed set must have identical values, formulas and styles (encoding may differ)."""
    problems = []
    wa, wb_ = load_workbook(orig_path), load_workbook(new_path)
    a, b = wa[sheet_name], wb_[sheet_name]
    for row in a.iter_rows():
        for c in row:
            if c.row in skip_rows:
                continue
            d = b[c.coordinate]
            if c._style != d._style and c.coordinate not in allowed_value:
                problems.append(f"Style changed at {c.coordinate}")
                return problems
            isf = isinstance(c.value, str) and c.value.startswith("=")
            if isf:
                if c.value != d.value and c.coordinate not in allowed_formula:
                    problems.append(f"Formula changed at {c.coordinate}")
                    return problems
            elif c.value != d.value and c.coordinate not in allowed_value:
                problems.append(f"Value changed at {c.coordinate}")
                return problems
    for k, dim in a.row_dimensions.items():
        if dim.height != b.row_dimensions[k].height:
            return problems + [f"Row height changed at {k}"]
    return problems


def _parity(path, sheet_names):
    for name in sheet_names:
        cells = load_eval_cells(path, name)
        for c, (tag, val) in evaluate_all(cells).items():
            cached = cells[c][1]
            if tag == "ok" and not isinstance(val, str) and _differs(val, cached):
                return [f"Cached value at {name}!{c} is inconsistent"]
            if tag == "err" and cached != val:
                return [f"Cached error at {name}!{c} is inconsistent"]
    return []


def _package_problems(orig_path, new_path, plan, special):
    """Every package part except the expected ones must be byte-identical; touched XML must be well-formed."""
    problems = []
    with zipfile.ZipFile(orig_path) as a, zipfile.ZipFile(new_path) as b:
        expect = [n for n in a.namelist() if n not in plan["drop"]] + list((plan.get("add") or {}))
        if b.namelist() != expect:
            problems.append("Package part list is not as expected.")
        for n in a.namelist():
            if n not in plan["drop"] and n not in special and a.read(n) != b.read(n):
                problems.append(f"Part {n} changed unexpectedly.")
        for n in list(special) + list(plan.get("add") or {}):
            if n in b.namelist():
                try:
                    ET.fromstring(b.read(n))
                except ET.ParseError as exc:
                    problems.append(f"{n} is not well-formed XML: {exc}")
        if a.read("xl/workbook.xml").decode().replace(' fullCalcOnLoad="1"', "") != \
           b.read("xl/workbook.xml").decode().replace(' fullCalcOnLoad="1"', "") and "xl/workbook.xml" not in plan.get("wb_may_change", ()):
            problems.append("workbook.xml changed beyond fullCalcOnLoad.")
        if "calcChain" in b.read("[Content_Types].xml").decode() and "xl/calcChain.xml" not in b.namelist():
            problems.append("[Content_Types].xml still lists the removed calcChain.")
    return problems


def _run(path, sheet_name, expected_sha, planner, verifier, backup_cb, discard_backup_cb, tag):
    path = Path(path)
    if file_sha256(path) != expected_sha:
        raise StaleWorkbook("The workbook changed in Excel since it was last read.")
    W._probe_writable(path)
    plan = planner(path)
    tmp = path.with_name(f".{path.stem}.{tag}-tmp{path.suffix}")
    repl = {plan["sheet_part"]: plan["new_sheet"], "xl/workbook.xml": plan["new_wb"]}
    for key, part in (("new_ct", "[Content_Types].xml"), ("new_rels", "xl/_rels/workbook.xml.rels"), ("new_app", "docProps/app.xml")):
        if plan.get(key) is not None:
            repl[part] = plan[key]
    if plan.get("new_sheet") is None:
        repl.pop(plan["sheet_part"], None)          # the existing sheet is not rewritten at all
    try:
        W._write_zip(path, tmp, repl, drop=plan["drop"], add=plan.get("add"))
        problems = verifier(path, tmp, plan)
        if problems:
            raise WriterError("Verification failed; the workbook was not changed: " + "; ".join(problems[:3]))
        new_sha = file_sha256(tmp)
        backup = backup_cb() if backup_cb else None
        try:
            if file_sha256(path) != expected_sha:
                raise StaleWorkbook("The workbook changed in Excel while the change was being prepared.")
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
    return {**plan.get("info", {}), "new_sha": new_sha, "backup": backup}


def _find_section(parsed, sheet_name, label_row):
    sheet = sheet_name or parsed.sheet_name
    secs = [s for s in parsed.sections if s.sheet == sheet]
    sec = next((s for s in secs if s.label_row == label_row), None)
    if sec is None:
        raise UnsupportedEdit("That week was not found in the workbook.")
    return sec, secs


# ------------------------------------------------------------------------------------------- count & rate
def plan_set_rate(path, sheet_name, label_row, count, rate):
    pkg = _open_package(path, sheet_name)
    parsed = parse_workbook(path)
    sec, _secs = _find_section(parsed, sheet_name, label_row)
    if not (sec.rate_linked or sec.rate_embedded is not None):
        raise UnsupportedEdit("The wages formulas in this week are not in the standard 'PRODN x rate' form, so the rate "
                              "cannot be linked here. Change them in Excel.")
    if rate is None or not isinstance(rate, (int, float)) or isinstance(rate, bool) or not math.isfinite(rate) or not 0 <= rate < 1e6:
        raise UnsupportedEdit("Enter the rate per unit as a number.")
    keep_count = count is None                      # None = leave the count cell as it is; "" = clear it
    count = None if keep_count else (str(count).strip() or None)
    if count and (len(count) > 20 or BAD_TEXT.search(count)):
        raise UnsupportedEdit("The yarn count can be up to 20 characters (letters, numbers, spaces).")
    cc, lc, rc, _L = W._profile_cols()
    orig = load_eval_cells(path, sheet_name)
    x = pkg["sheet"]
    wages = [(c.row, c.col) for c in sec.cells if c.kind == "wages" and c.employee_norm and c.formula]
    if not sec.rate_linked:
        x = _unshare(x, _si_for(x, {f"{col}{row}" for row, col in wages}), orig)
        for row, col in wages:
            coord = f"{col}{row}"
            m = re.match(r"^=(\(?[A-Z]+\d+\)?)\*\d+(?:\.\d+)?$", orig[coord][0])
            x = _replace_formula(x, coord, f"{m.group(1)}*${L(rc)}{label_row}")
    lab = lambda col: f"{L(col)}{label_row}"
    if not _has_content(x, lab(cc - 1)):
        x = _set_cell(x, lab(cc - 1), text="Count")
    if not _has_content(x, lab(lc)):
        x = _set_cell(x, lab(lc), text="Rate / unit")
    if keep_count:
        pass
    elif count is None:
        x = _set_cell(x, lab(cc))
    elif re.fullmatch(r"\d+(\.\d+)?", count):
        x = _set_cell(x, lab(cc), number=float(count))
    else:
        x = _set_cell(x, lab(cc), text=count)
    x = _set_cell(x, lab(rc), number=float(rate))
    repl = {"xl/workbook.xml": _with_full_calc(pkg["wb"])}
    x, n = _refresh_cached(path, sheet_name, pkg["sheet_part"], x, repl)
    return {"sheet_part": pkg["sheet_part"], "new_sheet": x, "new_wb": repl["xl/workbook.xml"], "drop": [],
            "label_row": label_row, "count": count, "keep_count": keep_count, "rate": float(rate), "sheet": sec.sheet,
            "allowed_formula": {f"{col}{row}" for row, col in wages},
            "allowed_value": {lab(k) for k in (cc - 1, cc, lc, rc)}, "refreshed": n,
            "info": {"cells_refreshed": n, "linked_now": not sec.rate_linked}}


def verify_set_rate(orig_path, new_path, plan):
    problems = _package_problems(orig_path, new_path, plan, {plan["sheet_part"], "xl/workbook.xml"})
    try:
        problems += _semantic_compare(orig_path, new_path, plan["sheet"], allowed_formula=plan["allowed_formula"],
                                      allowed_value=plan["allowed_value"])
        res = parse_workbook(new_path)
        sec = next((s for s in res.sections if s.sheet == plan["sheet"] and s.label_row == plan["label_row"]), None)
        if sec is None:
            problems.append("The week disappeared.")
        else:
            if not sec.rate_linked or sec.rate_value is None or not math.isclose(sec.rate_value, plan["rate"], rel_tol=1e-9, abs_tol=1e-9):
                problems.append("The rate is not linked to the wages formulas as expected.")
            want = str(float(plan["count"])).rstrip("0").rstrip(".") if plan["count"] and re.fullmatch(r"\d+(\.\d+)?", plan["count"]) else plan["count"]
            if not plan["keep_count"] and (sec.count_text or None) != want:
                problems.append("The yarn count was not stored as expected.")
        problems += _parity(new_path, res.sheets)
    except Exception as exc:
        problems.append(f"Consistency check failed: {exc}")
    return problems


def set_week_rate(path, sheet_name, label_row, count, rate, expected_sha, backup_cb=None, discard_backup_cb=None):
    return _run(path, sheet_name, expected_sha, lambda p: plan_set_rate(p, sheet_name, label_row, count, rate),
                verify_set_rate, backup_cb, discard_backup_cb, "rate")


# ------------------------------------------------------------------------------------------- employees
def _make_remap(op, hdr, last_idx, k=None):
    p = last_idx + 1

    def smap(i):
        if op == "add":
            return i + 1 if i >= p else i
        if i == k:
            return None
        return i - 1 if i > k else i

    def rmap(i1, i2):
        if op == "add":
            return smap(i1), (p if (i1 < i2 and i2 == last_idx) else smap(i2))
        if i1 == k and i2 == k:
            return None, None
        return (k if i1 == k else smap(i1)), ((k - 1) if i2 == k else smap(i2))

    def remap(f):
        def sub(m):
            d1, c1, d2, r1, d3, c2, d4, r2 = m.groups()
            if c2 is None:
                if int(r1) < hdr:
                    return m.group(0)
                n = smap(CI(c1))
                if n is None:
                    raise UnsupportedEdit("A formula refers to the removed employee's column.")
                return f"{d1}{L(n)}{d2}{r1}"
            if int(r1) < hdr and int(r2) < hdr:
                return m.group(0)
            n1, n2 = rmap(CI(c1), CI(c2))
            if n1 is None or n2 is None or n1 > n2:
                raise UnsupportedEdit("A formula would end up with an empty range.")
            return f"{d1}{L(n1)}{d2}{r1}:{d3}{L(n2)}{d4}{r2}"
        return REF_RE.sub(sub, f)
    return smap, remap


def plan_roster(path, sheet_name, label_row, op, name=None, col=None):
    if op not in ("add", "remove"):
        raise UnsupportedEdit("Unknown employee change.")
    pkg = _open_package(path, sheet_name)
    parsed = parse_workbook(path)
    sec, secs = _find_section(parsed, sheet_name, label_row)
    if sec is not secs[-1]:
        raise UnsupportedEdit("Employees can only be added or removed in the latest week of a sheet; earlier weeks keep their history.")
    emp = [(c, h) for c, h, _n in sec.columns]
    idx = [CI(c) for c, _h in emp]
    if not idx or idx != list(range(idx[0], idx[0] + len(idx))):
        raise UnsupportedEdit("This week's employee columns are not side by side, so they cannot be changed here.")
    first_idx, last_idx = idx[0], idx[-1]
    p, hdr = last_idx + 1, sec.header_row
    rows = _xml_rows(pkg["sheet"])
    hi = _last_content(rows, hdr, sec.last_row)
    if hi is None:
        raise UnsupportedEdit("Could not read this week's layout.")
    k = None
    if op == "add":
        name = " ".join(str(name or "").split())
        if not name or len(name) > 30 or BAD_TEXT.search(name):
            raise UnsupportedEdit("Enter a name of up to 30 characters.")
        if norm_name(name) in {norm_name(h) for _c, h in emp}:
            raise UnsupportedEdit(f"{name} is already in this week.")
        if len(emp) >= 12:
            raise UnsupportedEdit("A week can have up to 12 employees.")
        if p + 2 > 16384:
            raise UnsupportedEdit("No room for another column.")
    else:
        if not re.fullmatch(r"[A-Z]{1,3}", str(col or "").upper()):
            raise UnsupportedEdit("Choose which employee to remove.")
        k = CI(str(col).upper())
        if k not in idx:
            raise UnsupportedEdit("That column is not an employee column of this week.")
        if len(emp) == 1:
            raise UnsupportedEdit("A week needs at least one employee.")
    orig = load_eval_cells(path, sheet_name)
    for coord, (f, _v) in orig.items():          # formulas must stay inside their own week
        if not f:
            continue
        r0 = _split(coord)[1]
        inside = hdr <= r0 <= hi
        for m in REF_RE.finditer(f):
            for r in (int(m.group(4)), int(m.group(8)) if m.group(8) else None):
                if r is None:
                    continue
                if inside and not (hdr <= r <= hi or r == label_row):
                    raise UnsupportedEdit("This week's formulas refer to other weeks, so its columns cannot be changed here.")
                if not inside and hdr <= r <= hi:
                    raise UnsupportedEdit("Another part of the sheet refers to this week's cells, so its columns cannot be changed here.")
    smap, remap = _make_remap(op, hdr, last_idx, k)
    block = [r for r in range(hdr, hi + 1) if r in rows]
    si = _si_for(pkg["sheet"], {c for c in orig if hdr <= _split(c)[1] <= hi and orig[c][0]})
    x = _unshare(pkg["sheet"], si, orig)
    rows_x = _xml_rows(x)
    inputs = {(c.row, c.col) for c in sec.cells if c.employee_norm and c.kind in INPUT_KINDS}
    prev_col = L(last_idx)
    new_rows, f_delta, max_idx = {}, 0, 0
    for r in block:
        attrs, body = rows_x[r]
        if body is None:
            continue
        cells = {}
        for m in CELL_RE.finditer(body):
            coord, a, b = m.group(1), m.group(2), m.group(3)
            ci = CI(_split(coord)[0])
            if ci < first_idx:
                cells[ci] = m.group(0)
                continue
            ni = smap(ci)
            isf = bool(b and "<f" in b)
            if ni is None:
                f_delta -= 1 if isf else 0
                continue
            nc = f"{L(ni)}{r}"
            if isf:
                tm = re.search(r'\st="([^"]*)"', a)
                vm = re.search(r"<v>(.*?)</v>", b)
                a_nt = re.sub(r'\st="[^"]*"', "", a)
                t_attr = (' t="%s"' % tm.group(1)) if tm else ""
                new_f = escape(remap(orig[coord][0])[1:])
                cells[ni] = f'<c r="{nc}"{a_nt}{t_attr}><f>{new_f}</f>' + (f"<v>{vm.group(1)}</v>" if vm else "") + "</c>"
            else:
                cells[ni] = re.sub(rf'^<c r="{coord}"', f'<c r="{nc}"', m.group(0), count=1)
        if op == "add":
            pm = next((m for m in CELL_RE.finditer(body) if m.group(1) == f"{prev_col}{r}"), None)
            if pm:
                a, b = pm.group(2), pm.group(3)
                a_nt = re.sub(r'\st="[^"]*"', "", a)
                nc = f"{L(p)}{r}"
                if r == hdr:
                    cells[p] = f'<c r="{nc}"{a_nt} t="inlineStr"><is><t>{escape(name)}</t></is></c>'
                elif b and "<f" in b:
                    nf = Translator(orig[pm.group(1)][0], origin=pm.group(1)).translate_formula(nc)
                    f_delta += 1
                    cells[p] = f'<c r="{nc}"{a_nt}><f>{escape(nf[1:])}</f></c>'
                elif (r, prev_col) in inputs or not (b and re.search(r"<v>|<is>", b)):
                    cells[p] = f'<c r="{nc}"{a_nt}/>'
        if cells:
            max_idx = max(max_idx, max(cells))
            sp = f' spans="{min(cells)}:{max(cells)}"'
            attrs = re.sub(r' spans="[^"]*"', sp, attrs) if "spans=" in attrs else attrs
        new_rows[r] = f'<row r="{r}"{attrs}>' + "".join(cells[i] for i in sorted(cells)) + "</row>"
    x = ROW_RE.sub(lambda m: new_rows.get(int(m.group(1)), m.group(0)), x)
    dm = re.search(r'<dimension ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>', x)
    if dm and CI(dm.group(3)) < max_idx:
        x = x.replace(dm.group(0), f'<dimension ref="{dm.group(1)}{dm.group(2)}:{L(max_idx)}{dm.group(4)}"/>', 1)
    drop, new_ct, new_rels = [], pkg["ct"], pkg["rels"]
    if "xl/calcChain.xml" in pkg["names"]:
        drop.append("xl/calcChain.xml")
        new_ct, new_rels = W.CALC_OVERRIDE_RE.sub("", pkg["ct"]), W.CALC_REL_RE.sub("", pkg["rels"])
    repl = {"xl/workbook.xml": _with_full_calc(pkg["wb"]), "[Content_Types].xml": new_ct, "xl/_rels/workbook.xml.rels": new_rels}
    x, n = _refresh_cached(path, sheet_name, pkg["sheet_part"], x, repl, drop=drop)
    if op == "add":
        expect = [(c, h) for c, h in emp] + [(L(p), name)]
    else:
        expect = [(L(smap(CI(c))), h) for c, h in emp if CI(c) != k]
    old_inputs = {(c.kind, c.entry_index, c.employee_norm): c.value_num for c in sec.cells if c.employee_norm and c.kind in INPUT_KINDS}
    old_summary = {c.row_label.lower(): c.value_num for c in sec.cells if c.kind == "summary"}
    return {"sheet_part": pkg["sheet_part"], "new_sheet": x, "new_wb": repl["xl/workbook.xml"], "new_ct": new_ct,
            "new_rels": new_rels, "drop": drop, "op": op, "sheet": sec.sheet, "label_row": label_row, "hdr": hdr, "hi": hi,
            "expect": expect, "kinds": [kk for (_r, kk, *_x) in sec.rows], "f_delta": f_delta, "old_formulas": parsed.report["formulas"],
            "old_inputs": old_inputs, "old_summary": old_summary, "name": name, "removed": norm_name(dict(emp)[col]) if op == "remove" else None,
            "old_notes": sorted(c.value_text for c in sec.cells if c.kind == "note"), "old_warnings": len(parsed.report["warnings"]),
            "info": {"cells_refreshed": n, "op": op}}


def verify_roster(orig_path, new_path, plan):
    problems = _package_problems(orig_path, new_path, plan, {plan["sheet_part"], "xl/workbook.xml", "[Content_Types].xml", "xl/_rels/workbook.xml.rels"})
    try:
        problems += _semantic_compare(orig_path, new_path, plan["sheet"], skip_rows=set(range(plan["hdr"], plan["hi"] + 1)))
        res = parse_workbook(new_path)
        sec = next((s for s in res.sections if s.sheet == plan["sheet"] and s.label_row == plan["label_row"]), None)
        if sec is None:
            return problems + ["The week disappeared."]
        if [(c, h) for c, h, _n in sec.columns] != plan["expect"]:
            problems.append("The employee columns are not as expected.")
        if [kk for (_r, kk, *_x) in sec.rows] != plan["kinds"]:
            problems.append("The rows of the week changed.")
        if res.report["formulas"] != plan["old_formulas"] + plan["f_delta"]:
            problems.append("Unexpected number of formulas.")
        if len(res.report["warnings"]) != plan["old_warnings"]:
            problems.append("The change introduced new parse warnings.")
        new_inputs = {(c.kind, c.entry_index, c.employee_norm): c.value_num for c in sec.cells if c.employee_norm and c.kind in INPUT_KINDS}
        for key, v in plan["old_inputs"].items():
            if key[2] == plan["removed"]:
                continue
            if new_inputs.get(key, "missing") != v:
                problems.append(f"An entered value changed ({key[0]}).")
                break
        if plan["op"] == "add":
            fresh = norm_name(plan["name"])
            if any(v is not None for key, v in new_inputs.items() if key[2] == fresh):
                problems.append("The new employee's column is not empty.")
            new_summary = {c.row_label.lower(): c.value_num for c in sec.cells if c.kind == "summary"}
            for key, v in plan["old_summary"].items():
                if v is not None and (new_summary.get(key) is None or not math.isclose(new_summary[key], v, rel_tol=1e-9, abs_tol=1e-9)):
                    problems.append(f"The week's total for '{key}' changed when adding an empty column.")
                    break
        if sorted(c.value_text for c in sec.cells if c.kind == "note") != plan["old_notes"]:
            problems.append("A note was lost or changed.")
        problems += _parity(new_path, res.sheets)
    except Exception as exc:
        problems.append(f"Consistency check failed: {exc}")
    return problems


def roster_change(path, sheet_name, label_row, op, name, col, expected_sha, backup_cb=None, discard_backup_cb=None):
    return _run(path, sheet_name, expected_sha, lambda p: plan_roster(p, sheet_name, label_row, op, name, col),
                verify_roster, backup_cb, discard_backup_cb, "roster")


# ------------------------------------------------------------------------------------------- year sheets
def _sheet_names(wb_xml):
    return re.findall(r'<sheet\b[^>]*\bname="([^"]*)"', wb_xml)


def plan_add_sheet(path, new_name, template_sheet, label):
    from .writer import LABEL_RE
    new_name = " ".join(str(new_name or "").split())
    if not new_name or len(new_name) > 31 or re.search(r"[\[\]:*?/\\<>&\"']", new_name):
        raise UnsupportedEdit("A sheet name has up to 31 characters and cannot contain  [ ] : * ? / \\ ' \" < > &.")
    label = " ".join(str(label).split())
    if not LABEL_RE.match(label):
        raise UnsupportedEdit("The first week's label must look like 14.11.26 to 20.11.26.")
    pkg = _open_package(path, template_sheet)
    existing = [n.replace("&amp;", "&") for n in _sheet_names(pkg["wb"])]
    if new_name.casefold() in {n.casefold() for n in existing}:
        raise UnsupportedEdit(f"A sheet named '{new_name}' already exists.")
    parsed = parse_workbook(path)
    secs = [s for s in parsed.sections if s.sheet == (template_sheet or parsed.sheet_name)]
    if not secs:
        raise UnsupportedEdit("The template sheet has no weeks to copy.")
    tmpl, first = secs[-1], secs[0].label_row
    rows, orig = _xml_rows(pkg["sheet"]), load_eval_cells(path, template_sheet)
    blk = W._clone_block(rows, orig, tmpl, label, first, [], 0, {})
    x = pkg["sheet"]
    head, tail = x[:x.index("<sheetData>")], x[x.index("</sheetData>") + len("</sheetData>"):]
    if any(t in tail for t in ("<drawing", "<legacyDrawing", "<hyperlinks", "<picture")):
        raise ReadOnlyWorkbook("This sheet has drawings or hyperlinks, which a new sheet cannot copy safely.")
    dm = re.search(r'<dimension ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>', head)
    if dm:
        head = head.replace(dm.group(0), f'<dimension ref="{dm.group(1)}{first}:{dm.group(3)}{blk["new_last"]}"/>', 1)
    head = re.sub(r' tabSelected="1"', "", head)
    head = re.sub(r' topLeftCell="[^"]*"', "", head)
    head = re.sub(r"<selection\b[^>]*/>", f'<selection activeCell="B{first}" sqref="B{first}"/>', head)
    head = re.sub(r'xr:uid="\{[^}]*\}"', "xr:uid=\"{%s}\"" % str(uuid.uuid4()).upper(), head)
    tail = re.sub(r'(<pageSetup\b[^>]*?)\sr:id="[^"]*"', r"\1", tail)
    new_sheet = head + "<sheetData>" + blk["rows_xml"] + "</sheetData>" + tail
    nums = [int(m.group(1)) for n in pkg["names"] for m in [re.match(r"xl/worksheets/sheet(\d+)\.xml$", n)] if m]
    part = f"xl/worksheets/sheet{max(nums, default=0) + 1}.xml"
    sid = max([int(v) for v in re.findall(r'<sheet\b[^>]*\bsheetId="(\d+)"', pkg["wb"])] or [0]) + 1
    rel_ids = [int(v) for v in re.findall(r'Id="rId(\d+)"', pkg["rels"])]
    rid = "rId%d" % (max(rel_ids or [0]) + 1)
    wb = pkg["wb"].replace("</sheets>", f'<sheet name="{escape(new_name)}" sheetId="{sid}" r:id="{rid}"/></sheets>', 1)
    rels = pkg["rels"].replace("</Relationships>",
        f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="{part[3:]}"/></Relationships>', 1)
    ct = pkg["ct"].replace("</Types>", f'<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>', 1)
    drop = []
    if "xl/calcChain.xml" in pkg["names"]:
        drop.append("xl/calcChain.xml")
        ct, rels = W.CALC_OVERRIDE_RE.sub("", ct), W.CALC_REL_RE.sub("", rels)
    app = pkg["app"]
    if app and "<vt:lpstr>Worksheets</vt:lpstr>" in app and "Named Ranges" not in app:
        app2 = re.sub(r"(<vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>)(\d+)(</vt:i4>)", lambda m: f"{m.group(1)}{int(m.group(2)) + 1}{m.group(3)}", app)
        app2 = re.sub(r'(<TitlesOfParts><vt:vector size=")(\d+)(" baseType="lpstr">)(.*?)(</vt:vector>)',
                      lambda m: f'{m.group(1)}{int(m.group(2)) + 1}{m.group(3)}{m.group(4)}<vt:lpstr>{escape(new_name)}</vt:lpstr>{m.group(5)}', app2, flags=re.S)
        app = app2
    return {"sheet_part": pkg["sheet_part"], "new_sheet": None, "new_wb": _with_full_calc(wb), "new_ct": ct, "new_rels": rels,
            "new_app": app, "drop": drop, "add": {part: new_sheet}, "wb_may_change": ("xl/workbook.xml",), "name": new_name,
            "label": label, "template_sheet": template_sheet, "new_part": part, "old_sheets": parsed.sheets,
            "old_sections": len(parsed.sections), "old_formulas": parsed.report["formulas"], "formulas": blk["formulas"],
            "tmpl_kinds": [k for (_r, k, *_x) in tmpl.rows], "tmpl_cols": [(c, h) for c, h, _n in tmpl.columns],
            "linked": blk["linked"], "tmpl_seq": tmpl.seq, "info": {"part": part, "formulas_created": blk["formulas"], "copied_from_week": tmpl.seq}}


def verify_add_sheet(orig_path, new_path, plan):
    problems = _package_problems(orig_path, new_path, plan, {"xl/workbook.xml", "[Content_Types].xml", "xl/_rels/workbook.xml.rels", "docProps/app.xml"})
    try:
        with zipfile.ZipFile(orig_path) as a, zipfile.ZipFile(new_path) as b:
            if a.read(plan["sheet_part"]) != b.read(plan["sheet_part"]):
                problems.append("The existing sheet changed.")
            wb_new = b.read("xl/workbook.xml").decode()
            if _sheet_names(wb_new)[-1] != escape(plan["name"]):
                problems.append("The new sheet is not listed in the workbook.")
        wa, wb_ = load_workbook(orig_path), load_workbook(new_path)
        if wb_.sheetnames != wa.sheetnames + [plan["name"]]:
            problems.append("The sheet list is not as expected.")
        for ws in wa.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    d = wb_[ws.title][c.coordinate]
                    if c.value != d.value or c._style != d._style:
                        problems.append(f"Existing cell {ws.title}!{c.coordinate} changed")
                        return problems
        res = parse_workbook(new_path)
        mine = [s for s in res.sections if s.sheet == plan["name"]]
        if len(mine) != 1 or len(res.sections) != plan["old_sections"] + 1:
            problems.append("The new sheet does not hold exactly one new week.")
        else:
            s = mine[0]
            if s.label_raw.strip() != plan["label"]:
                problems.append("The first week has the wrong date label.")
            if [k for (_r, k, *_x) in s.rows] != plan["tmpl_kinds"]:
                problems.append("The new sheet's week does not have the same rows as the week it was copied from.")
            if [(c, h) for c, h, _n in s.columns] != plan["tmpl_cols"]:
                problems.append("The new sheet's week does not have the same employee columns.")
            if any(c.value_num is not None or c.value_text for c in s.cells if c.employee_norm and c.kind in INPUT_KINDS):
                problems.append("The new week is not empty.")
            if res.report["formulas"] != plan["old_formulas"] + plan["formulas"]:
                problems.append("Unexpected number of formulas.")
        problems += _parity(new_path, res.sheets)
    except Exception as exc:
        problems.append(f"Consistency check failed: {exc}")
    return problems


def add_sheet(path, template_sheet, new_name, label, expected_sha, backup_cb=None, discard_backup_cb=None):
    return _run(path, template_sheet, expected_sha, lambda p: plan_add_sheet(p, new_name, template_sheet, label),
                verify_add_sheet, backup_cb, discard_backup_cb, "sheet")
