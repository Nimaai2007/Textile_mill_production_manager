"""Rate/count linking, employee columns, year sheets, hidden cells and waste percent (writer level)."""
import re
import shutil
import zipfile

import pytest
from openpyxl import load_workbook

from app import structure as S, writer as W
from app.db import file_sha256
from app.parser import load_eval_cells, parse_workbook

from .conftest import FIXTURE


def last(p):
    return parse_workbook(p).sections[-1]


def sha(p):
    return file_sha256(p)


# ------------------------------------------------------------------------------------ hidden cells & waste %
def test_struck_out_cells_are_hidden_and_waste_percent_is_labelled():
    res = parse_workbook(FIXTURE)
    kinds = {(c.row_label.lower(), c.kind) for s in res.sections for c in s.cells if not c.employee_norm and c.kind != "note"}
    assert ("wages", "aux") in kinds and ("wages", "summary") not in kinds       # weekly wage total (with fixed amount): hidden
    assert ("prodn", "aux") in kinds and ("prodn", "ratio") not in kinds          # ratio cell: hidden
    assert ("waste", "waste_pct") in kinds and ("waste", "summary") in kinds
    w26 = res.sections[25]
    pct = next(c for c in w26.cells if c.kind == "waste_pct")
    waste = next(c for c in w26.cells if c.row_label.lower() == "waste" and c.kind == "summary")
    prodn = next(c for c in w26.cells if c.row_label.lower() == "prodn" and c.kind == "summary")
    assert pct.value_num == pytest.approx(waste.value_num / prodn.value_num * 100) and round(pct.value_num, 2) == 1.98


def test_hidden_cells_never_reach_the_grid_the_search_or_the_exports(registered):
    from app import analytics
    svc, wid, _ = registered
    c = svc.conn()
    sid = c.execute("SELECT id FROM sections WHERE seq=26").fetchone()["id"]
    g = analytics.week_grid(c, sid)
    assert all(cell["kind"] != "aux" for r in g["rows"] for cell in r["cells"].values())
    assert not [r for r in g["rows"] if r["kind"] == "wages" for cell in r["cells"].values() if cell["kind"] == "summary"]
    assert not [r for r in analytics.query_entries(c, {"kinds": ["aux"]}, limit=5)["rows"]]
    s = analytics.summary(c, {"workbook_ids": [wid]})
    w = next(x for x in s["weeks"] if x["week_no"] == 26)
    assert round(w["waste_pct"], 2) == 1.98 and "wage_total_as_in_excel" not in w          # Waste / Production x 100
    assert g["is_latest"] is False and g["rate"]["value"] == 9 and g["rate"]["linked"] is False


# ------------------------------------------------------------------------------------ rate & count
def test_set_rate_links_wages_to_a_visible_cell_and_rescales(wb_path):
    before = last(wb_path)
    W_old = {c.col: c.value_num for c in before.cells if c.kind == "wages" and c.employee_norm}
    info = S.set_week_rate(wb_path, "Sheet1", before.label_row, "40 S", 11.5, sha(wb_path), backup_cb=lambda: {"id": 1})
    after = last(wb_path)
    assert after.rate_linked and after.rate_value == 11.5 and after.count_text == "40 S" and info["linked_now"]
    prodn_row = after.prodn_row
    for c in after.cells:
        if c.kind == "wages" and c.employee_norm and c.formula:
            assert c.formula == f"={c.col}{prodn_row}*$G{after.label_row}"
            if W_old[c.col]:
                assert c.value_num == pytest.approx(W_old[c.col] * 11.5 / 9)
    ws = load_workbook(wb_path).active
    assert [ws[f"{col}{after.label_row}"].value for col in "DEFG"] == ["Count", "40 S", "Rate / unit", 11.5]


def test_second_rate_edit_changes_values_only_and_count_is_kept_unless_cleared(wb_path):
    s = last(wb_path)
    S.set_week_rate(wb_path, "Sheet1", s.label_row, "40 S", 11.5, sha(wb_path))
    r = S.set_week_rate(wb_path, "Sheet1", s.label_row, None, 10, sha(wb_path))
    assert r["linked_now"] is False and (last(wb_path).count_text, last(wb_path).rate_value) == ("40 S", 10.0)
    S.set_week_rate(wb_path, "Sheet1", s.label_row, "", 10, sha(wb_path))
    assert last(wb_path).count_text is None
    S.set_week_rate(wb_path, "Sheet1", s.label_row, "30", 10, sha(wb_path))
    assert load_workbook(wb_path).active[f"E{s.label_row}"].value == 30          # numeric counts are stored as numbers


def test_existing_count_written_in_the_label_row_is_respected(wb_path):
    w19 = parse_workbook(wb_path).sections[18]
    assert w19.count_text == "30 S" and w19.rate_embedded == 7
    S.set_week_rate(wb_path, "Sheet1", w19.label_row, None, 8, sha(wb_path))
    n = parse_workbook(wb_path).sections[18]
    assert n.count_text == "30 S" and n.rate_value == 8 and n.rate_linked


def test_rate_change_touches_nothing_else(wb_path, tmp_path):
    orig = tmp_path / "orig.xlsx"
    shutil.copy2(wb_path, orig)
    S.set_week_rate(wb_path, "Sheet1", last(wb_path).label_row, "40 S", 11.5, sha(wb_path))
    with zipfile.ZipFile(orig) as a, zipfile.ZipFile(wb_path) as b:
        assert a.namelist() == b.namelist()                                       # calcChain stays: no formula was added or removed
        for n in a.namelist():
            if n not in ("xl/worksheets/sheet1.xml", "xl/workbook.xml"):
                assert a.read(n) == b.read(n), n
    a, b = load_workbook(orig).active, load_workbook(wb_path).active
    changed = [c.coordinate for row in a.iter_rows() for c in row if c.value != b[c.coordinate].value]
    lr = last(wb_path).label_row
    assert {x for x in changed if not re.match(rf"[CDEFG]{last(wb_path).wages_row}$", x)} <= {f"{c}{lr}" for c in "DEFG"}
    new_cells = {f"{c}{lr}" for c in "DEFG"}        # created with the default style (openpyxl reports a missing cell's style as None)
    assert all(c._style == b[c.coordinate]._style for row in a.iter_rows() for c in row if c.coordinate not in new_cells)


@pytest.mark.parametrize("rate,count", [(-1, None), (1e9, None), (float("nan"), None), ("9", None), (None, None), (9, "<b>"), (9, "x" * 21)])
def test_bad_rate_or_count_rejected(wb_path, rate, count):
    h = sha(wb_path)
    with pytest.raises(W.UnsupportedEdit):
        S.set_week_rate(wb_path, "Sheet1", last(wb_path).label_row, count, rate, h)
    assert sha(wb_path) == h


def test_nonstandard_wages_formulas_are_not_rewritten(wb_path, tmp_path):
    odd = tmp_path / "odd.xlsx"
    wb = load_workbook(wb_path)
    s = last(wb_path)
    wb.active[f"C{s.wages_row}"] = f"=C{s.prodn_row}*9+1"
    wb.save(odd)
    with pytest.raises(W.UnsupportedEdit, match="standard"):
        S.set_week_rate(odd, "Sheet1", s.label_row, None, 10, sha(odd))


def test_locked_workbook_leaves_no_files_or_backup(wb_path, monkeypatch):
    h, made = sha(wb_path), []
    monkeypatch.setattr(W.os, "replace", lambda *a, **k: (_ for _ in ()).throw(PermissionError("locked")))
    with pytest.raises(W.WorkbookLocked):
        S.set_week_rate(wb_path, "Sheet1", last(wb_path).label_row, None, 10, h, backup_cb=lambda: made.append(1) or {"id": 1},
                        discard_backup_cb=lambda r: made.append("discarded"))
    monkeypatch.undo()
    assert sha(wb_path) == h and made == [1, "discarded"] and len(list(wb_path.parent.iterdir())) == 1


def test_new_weeks_get_visible_linked_count_and_rate(wb_path):
    W.append_week(wb_path, "Sheet1", "14.11.26 to 20.11.26", sha(wb_path))
    n = last(wb_path)
    assert n.rate_linked and n.rate_value == 9 and n.rate_cell == f"G{n.label_row}"
    S.set_week_rate(wb_path, "Sheet1", n.label_row, "40 S", 7.5, sha(wb_path))
    W.append_week.__name__                                                                    # (week 55 filled, then a week 56 inherits 55's rate)
    first_entry = [r for (r, k, *_x) in n.rows if k == "entry"][0]
    W.edit_cells(wb_path, "Sheet1", [{"coord": f"C{first_entry}", "value": 5}], sha(wb_path))
    W.append_week(wb_path, "Sheet1", "21.11.26 to 27.11.26", sha(wb_path))
    n2 = last(wb_path)
    assert (n2.rate_value, n2.count_text, n2.rate_linked) == (7.5, "40 S", True)


# ------------------------------------------------------------------------------------ employees
def emp(sec):
    return [h for _c, h, _n in sec.columns]


def totals(sec):
    return {c.row_label.lower(): round(c.value_num, 6) for c in sec.cells if c.kind == "summary" and c.value_num is not None}


def test_add_employee_creates_a_formatted_column_and_keeps_every_total(wb_path):
    before = last(wb_path)
    r0 = parse_workbook(wb_path).report
    S.roster_change(wb_path, "Sheet1", before.label_row, "add", "Meena", None, sha(wb_path), backup_cb=lambda: {"id": 1})
    res = parse_workbook(wb_path)
    after = res.sections[-1]
    assert emp(after) == emp(before) + ["Meena"] and res.report["formulas"] == r0["formulas"] + 5
    assert totals(after) == totals(before)                                                     # empty column changes no total
    assert sorted({c.col for c in before.cells if c.kind == "summary"}) == ["H"] and sorted({c.col for c in after.cells if c.kind == "summary"}) == ["I"]
    assert next(c.formula for c in after.cells if c.kind == "summary" and c.row_label.lower() == "total").endswith(":H%d)" % next(c.row for c in after.cells if c.kind == "total"))
    ws = load_workbook(wb_path).active
    for r in range(after.header_row, after.header_row + 6):                                    # same formatting as the neighbouring column
        assert ws[f"H{r}"]._style == ws[f"G{r}"]._style
    assert ws[f"H{after.header_row}"].value == "Meena"


def test_new_employee_column_works_like_any_other_and_feeds_the_totals(wb_path):
    s = last(wb_path)
    S.roster_change(wb_path, "Sheet1", s.label_row, "add", "Meena", None, sha(wb_path))
    n = last(wb_path)
    ent = [r for (r, k, *_x) in n.rows if k == "entry"][:2]
    W.edit_cells(wb_path, "Sheet1", [{"coord": f"H{ent[0]}", "value": 12}, {"coord": f"H{ent[1]}", "value": 8.5}], sha(wb_path))
    n2 = last(wb_path)
    assert next(c.value_num for c in n2.cells if c.kind == "total" and c.col == "H") == 20.5
    assert totals(n2)["total"] == pytest.approx(totals(n)["total"] + 20.5)


def test_remove_employee_shifts_columns_and_shrinks_the_sums(wb_path):
    s = last(wb_path)
    jothi = next(c for c, h, _n in s.columns if h.lower() == "jothi")
    keep = {(c.kind, c.entry_index, c.employee_norm): c.value_num for c in s.cells if c.employee_norm and c.employee_norm != "jothi"
            and c.kind in ("ob", "entry", "pc", "waste", "cb", "days")}
    S.roster_change(wb_path, "Sheet1", s.label_row, "remove", None, jothi, sha(wb_path))
    res = parse_workbook(wb_path)
    n = res.sections[-1]
    assert "jothi" not in [x.lower() for x in emp(n)] and len(emp(n)) == len(emp(s)) - 1 and res.report["formulas"] == 1640 - 5
    assert {(c.kind, c.entry_index, c.employee_norm): c.value_num for c in n.cells if c.employee_norm and c.kind in ("ob", "entry", "pc", "waste", "cb", "days")} == keep
    summ = next(c.formula for c in n.cells if c.kind == "summary" and c.row_label.lower() == "total")
    assert summ.endswith("F%d)" % next(c.row for c in n.cells if c.kind == "total"))           # SUM(C:G) -> SUM(C:F)


@pytest.mark.parametrize("which", [0, 2, 4])
def test_removing_the_first_middle_or_last_employee_keeps_formulas_valid(wb_path, which):
    s = last(wb_path)
    col = s.columns[which][0]
    S.roster_change(wb_path, "Sheet1", s.label_row, "remove", None, col, sha(wb_path))      # verify() inside checks cached-value parity
    n = last(wb_path)
    assert len(emp(n)) == 4 and [c for c, _h, _n in n.columns] == ["C", "D", "E", "F"]
    assert sum(1 for c in n.cells if c.formula) < sum(1 for c in s.cells if c.formula)


def test_remove_then_add_back_round_trip(wb_path):
    s = last(wb_path)
    S.roster_change(wb_path, "Sheet1", s.label_row, "remove", None, "G", sha(wb_path))
    S.roster_change(wb_path, "Sheet1", s.label_row, "add", "Girija", None, sha(wb_path))
    n = last(wb_path)
    assert emp(n) == emp(s)[:4] + ["Girija"] and parse_workbook(wb_path).report["formulas"] == 1640


@pytest.mark.parametrize("name", ["Meena", "  meena ", "MEENA"])
def test_duplicate_names_are_refused_even_with_different_case_or_spacing(wb_path, name):
    S.roster_change(wb_path, "Sheet1", last(wb_path).label_row, "add", "Meena", None, sha(wb_path))
    h = sha(wb_path)
    with pytest.raises(W.UnsupportedEdit, match="already in this week"):
        S.roster_change(wb_path, "Sheet1", last(wb_path).label_row, "add", name, None, h)
    assert sha(wb_path) == h


@pytest.mark.parametrize("name", ["", "   ", "x" * 31, "a<b", "a&b", 'say "hi"'])
def test_bad_names_refused(wb_path, name):
    with pytest.raises(W.UnsupportedEdit):
        S.roster_change(wb_path, "Sheet1", last(wb_path).label_row, "add", name, None, sha(wb_path))


def test_only_the_latest_week_of_a_sheet_can_change_employees(wb_path):
    old = parse_workbook(wb_path).sections[10]
    with pytest.raises(W.UnsupportedEdit, match="latest week"):
        S.roster_change(wb_path, "Sheet1", old.label_row, "add", "Zed", None, sha(wb_path))


def test_cannot_remove_the_only_employee_or_a_non_employee_column(wb_path):
    s = last(wb_path)
    for bad in (None, "", "Z", "B", "H"):
        with pytest.raises(W.UnsupportedEdit):
            S.roster_change(wb_path, "Sheet1", s.label_row, "remove", None, bad, sha(wb_path))
    for c in ["G", "F", "E", "D"]:
        S.roster_change(wb_path, "Sheet1", s.label_row, "remove", None, c, sha(wb_path))
    with pytest.raises(W.UnsupportedEdit, match="at least one"):
        S.roster_change(wb_path, "Sheet1", s.label_row, "remove", None, "C", sha(wb_path))


def test_formulas_that_reach_into_other_weeks_block_column_changes(wb_path, tmp_path):
    odd = tmp_path / "odd.xlsx"
    wb = load_workbook(wb_path)
    s = last(wb_path)
    wb.active[f"C{s.wages_row}"] = f"=C{s.prodn_row}*9+C100"
    wb.save(odd)
    with pytest.raises(W.UnsupportedEdit, match="other weeks"):
        S.roster_change(odd, "Sheet1", s.label_row, "add", "Meena", None, sha(odd))


def test_column_change_touches_only_that_week(wb_path, tmp_path):
    orig = tmp_path / "orig.xlsx"
    shutil.copy2(wb_path, orig)
    s = last(wb_path)
    S.roster_change(wb_path, "Sheet1", s.label_row, "add", "Meena", None, sha(wb_path))
    a, b = load_workbook(orig).active, load_workbook(wb_path).active
    for row in a.iter_rows(max_row=s.header_row - 1):
        for c in row:
            assert c.value == b[c.coordinate].value and c._style == b[c.coordinate]._style
    with zipfile.ZipFile(orig) as za, zipfile.ZipFile(wb_path) as zb:
        assert "xl/calcChain.xml" not in zb.namelist()
        assert all(za.read(n) == zb.read(n) for n in za.namelist() if n not in ("xl/worksheets/sheet1.xml", "xl/workbook.xml", "[Content_Types].xml", "xl/_rels/workbook.xml.rels", "xl/calcChain.xml"))
    assert last(wb_path).rate_embedded == 9                                                  # wages for Meena use the same rate as the others


def test_new_employee_inherits_a_linked_rate(wb_path):
    s = last(wb_path)
    S.set_week_rate(wb_path, "Sheet1", s.label_row, "40 S", 12, sha(wb_path))
    S.roster_change(wb_path, "Sheet1", s.label_row, "add", "Meena", None, sha(wb_path))
    n = last(wb_path)
    assert next(c.formula for c in n.cells if c.kind == "wages" and c.col == "H") == f"=H{n.prodn_row}*$G{n.label_row}" and n.rate_linked


# ------------------------------------------------------------------------------------ year sheets
def test_new_year_sheet_has_the_same_settings_and_one_empty_week(wb_path):
    info = S.add_sheet(wb_path, "Sheet1", "2027", "3.1.27 to 9.1.27", sha(wb_path), backup_cb=lambda: {"id": 1})
    wb = load_workbook(wb_path)
    assert wb.sheetnames == ["Sheet1", "2027"]
    res = parse_workbook(wb_path)
    new = [s for s in res.sections if s.sheet == "2027"]
    assert len(new) == 1 and new[0].label_raw == "3.1.27 to 9.1.27" and new[0].label_row == res.sections[0].label_row
    assert emp(new[0]) == emp(res.sections[53]) and new[0].rate_linked and new[0].rate_value == 9
    assert not [c for c in new[0].cells if c.employee_norm and c.kind in ("ob", "entry", "pc", "waste", "cb", "days") and c.value_num is not None]
    assert wb["2027"].column_dimensions["C"].width == wb["Sheet1"].column_dimensions["C"].width
    assert res.report["sections"] == 55 and [s["name"] for s in res.report["sheets"]] == ["Sheet1", "2027"]


def test_creating_a_sheet_leaves_the_existing_sheet_byte_identical_and_package_consistent(wb_path, tmp_path):
    orig = tmp_path / "orig.xlsx"
    shutil.copy2(wb_path, orig)
    S.add_sheet(wb_path, "Sheet1", "2027", "3.1.27 to 9.1.27", sha(wb_path))
    with zipfile.ZipFile(orig) as a, zipfile.ZipFile(wb_path) as b:
        assert a.read("xl/worksheets/sheet1.xml") == b.read("xl/worksheets/sheet1.xml")
        assert "xl/worksheets/sheet2.xml" in b.namelist() and "xl/calcChain.xml" not in b.namelist()
        ct, rels, wbx = b.read("[Content_Types].xml").decode(), b.read("xl/_rels/workbook.xml.rels").decode(), b.read("xl/workbook.xml").decode()
        assert "/xl/worksheets/sheet2.xml" in ct and "sheet2.xml" in rels and 'name="2027"' in wbx and "calcChain" not in ct + rels
        sheet2 = b.read("xl/worksheets/sheet2.xml").decode()
        assert 'tabSelected="1"' not in sheet2 and 'r:id=' not in re.search(r"<pageSetup[^>]*>", sheet2).group(0)
        assert "2027" in b.read("docProps/app.xml").decode()
        assert all(a.read(n) == b.read(n) for n in a.namelist() if n in ("xl/styles.xml", "xl/sharedStrings.xml", "xl/theme/theme1.xml"))


def test_new_year_sheet_accepts_entries_weeks_and_a_second_new_sheet(wb_path):
    S.add_sheet(wb_path, "Sheet1", "2027", "3.1.27 to 9.1.27", sha(wb_path))
    n = [s for s in parse_workbook(wb_path).sections if s.sheet == "2027"][0]
    ent = [r for (r, k, *_x) in n.rows if k == "entry"][0]
    W.edit_cells(wb_path, "2027", [{"coord": f"C{ent}", "value": 33}], sha(wb_path))
    assert load_eval_cells(wb_path, "2027")[f"C{ent}"][1] == 33 and load_eval_cells(wb_path, "Sheet1")[f"C{ent}"][1] == 40.18 if ent == 10 else True
    W.append_week(wb_path, "2027", "10.1.27 to 16.1.27", sha(wb_path))
    S.add_sheet(wb_path, "2027", "2028", "2.1.28 to 8.1.28", sha(wb_path))
    res = parse_workbook(wb_path)
    assert [s["name"] for s in res.report["sheets"]] == ["Sheet1", "2027", "2028"] and res.report["sections"] == 57
    assert res.report["formulas"] >= 1640 + 2 * 30 - 2


@pytest.mark.parametrize("name", ["sheet1", "SHEET1", "a" * 32, "bad:name", "a/b", "[x]", "q?", "x*y", "o'brien", "", "   "])
def test_bad_or_duplicate_sheet_names_are_refused(wb_path, name):
    h = sha(wb_path)
    with pytest.raises(W.UnsupportedEdit):
        S.add_sheet(wb_path, "Sheet1", name, "3.1.27 to 9.1.27", h)
    assert sha(wb_path) == h


def test_sheet_creation_failure_paths_leave_the_file_alone(wb_path, monkeypatch):
    h = sha(wb_path)
    with pytest.raises(W.UnsupportedEdit):
        S.add_sheet(wb_path, "Sheet1", "2027", "next week", h)
    monkeypatch.setattr(S, "verify_add_sheet", lambda *a, **k: ["simulated problem"])
    with pytest.raises(W.WriterError, match="not changed"):
        S.add_sheet(wb_path, "Sheet1", "2027", "3.1.27 to 9.1.27", h)
    assert sha(wb_path) == h and [p.name for p in wb_path.parent.iterdir()] == [wb_path.name]
    with pytest.raises(W.StaleWorkbook):
        S.add_sheet(wb_path, "Sheet1", "2027", "3.1.27 to 9.1.27", "0" * 64)
