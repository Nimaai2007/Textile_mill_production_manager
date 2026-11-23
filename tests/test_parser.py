"""Golden tests for the reference workbook. Every number was verified against the real file."""
from app.parser import parse_workbook

from .conftest import FIXTURE


def test_reference_workbook_counts():
    r = parse_workbook(FIXTURE).report
    k = r["row_kinds"]
    assert r["sections"] == 54
    assert (k["ob"], k["total"], k["cb"], k["prodn"], k["wages"]) == (54, 54, 54, 54, 54)
    assert (k["pc"], k["days"], k["avg_pro"], k["waste"]) == (53, 48, 48, 42)
    assert r["formulas"] == 1640
    assert r["cached_error_cells"] == 67
    assert r["numeric_entry_rows"] == 544
    assert r["rows_with_own_date"] == 3
    assert r["employee_header_cells"] == 269


def test_employees_are_read_per_section_not_fixed_columns():
    res = parse_workbook(FIXTURE)
    s1, s2 = res.sections[0], res.sections[1]
    assert [c[1] for c in s1.columns] == ["Asseena", "Jothi", "Leela", "pechi"]
    assert [c[1] for c in s2.columns] == ["leela", "pechi", "aseena", "jothi", "Girija"]


def test_alias_suggestion_is_suggested_never_merged():
    r = parse_workbook(FIXTURE).report
    assert r["alias_suggestions"][0]["alias_norm"] == "asseena"
    assert r["alias_suggestions"][0]["canonical_norm"] == "aseena"
    assert "asseena" in r["employees"] and "aseena" in r["employees"]


def test_only_three_rows_have_their_own_date_and_all_are_in_week_one():
    res = parse_workbook(FIXTURE)
    dated = [(s.seq, d) for s in res.sections for (_r, _k, _l, _i, d) in s.rows if d]
    assert dated == [(1, "2025-11-03"), (1, "2025-11-04"), (1, "2025-11-05")]


def test_week_label_warnings_for_known_bad_labels():
    r = parse_workbook(FIXTURE).report
    rows = sorted((w["code"], w["row"]) for w in r["warnings"])
    assert rows == [("week_overlap", 1519), ("week_span", 785), ("week_span", 1519)]


def test_total_range_includes_ob_and_pc_rows():
    res = parse_workbook(FIXTURE)
    s2 = res.sections[1]
    total = next(c for c in s2.cells if c.kind == "total" and c.employee_norm == "leela")
    assert total.formula == "=SUM(C28:C41)"
    kinds = {r: k for (r, k, *_rest) in s2.rows}
    assert kinds[28] == "ob" and kinds[39] == "pc"


def test_text_notes_kept_as_notes_not_numbers():
    res = parse_workbook(FIXTURE)
    notes = {(c.row, c.col): c.value_text for s in res.sections for c in s.cells if c.kind == "note"}
    assert notes[(31, "H")] == "11.12 - 40 mins"
    assert notes[(39, "H")] == "14.12 - 240 mins"
    assert all(c.value_num is None for s in res.sections for c in s.cells if c.kind == "note")


def test_cb_to_next_ob_differences_are_reported_not_corrected():
    r = parse_workbook(FIXTURE).report
    first = [d for d in r["cb_to_next_ob_differences"] if d["from_week"] == 1]
    assert first and all(abs(d["diff"] - 0.2) < 1e-9 for d in first)
