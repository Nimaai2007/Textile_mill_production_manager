"""Write-back: only the target cell and dependent cached values may change."""
import os
import re
import shutil
import zipfile

import pytest

from app import writer
from app.db import file_sha256
from app.parser import load_eval_cells


def edit(path, coord, value, **kw):
    return writer.edit_cell(path, "Sheet1", coord, value, file_sha256(path), **kw)


def test_edit_updates_cell_and_dependent_cached_values(wb_path):
    before = load_eval_cells(wb_path)
    info = edit(wb_path, "C10", 50)
    after = load_eval_cells(wb_path)
    assert after["C10"][1] == 50
    assert after["C20"][1] == pytest.approx(before["C20"][1] + 50 - 40.18)
    assert after["C23"][1] == pytest.approx((after["C20"][1] - before["C21"][1]) * 9)
    assert info["dependents_updated"] >= 3 and info["unsupported_formulas"] == 0


def test_fidelity_every_other_part_is_byte_identical(wb_path, tmp_path):
    orig = tmp_path / "orig.xlsx"
    shutil.copy2(wb_path, orig)
    edit(wb_path, "D12", 77.5)
    with zipfile.ZipFile(orig) as a, zipfile.ZipFile(wb_path) as b:
        assert a.namelist() == b.namelist()
        assert any("printerSettings" in n for n in b.namelist())
        for n in a.namelist():
            if n not in ("xl/worksheets/sheet1.xml", "xl/workbook.xml"):
                assert a.read(n) == b.read(n), n
        wa, wb_ = a.read("xl/workbook.xml").decode(), b.read("xl/workbook.xml").decode()
        assert wb_.replace(' fullCalcOnLoad="1"', "") == wa and 'fullCalcOnLoad="1"' in wb_
        sa, sb = a.read("xl/worksheets/sheet1.xml").decode(), b.read("xl/worksheets/sheet1.xml").decode()
    cell = re.compile(r'<c r="([A-Z]+\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)
    assert cell.sub("<c/>", sa) == cell.sub("<c/>", sb)
    ca = {m.group(1): m.group(0) for m in cell.finditer(sa)}
    cb = {m.group(1): m.group(0) for m in cell.finditer(sb)}
    changed = {k for k in ca if ca[k] != cb[k]}
    assert "D12" in changed and len(changed) <= 8
    for k in changed:  # style ids never change
        assert re.search(r' s="(\d+)"', ca[k]).group(1) == re.search(r' s="(\d+)"', cb[k]).group(1)


def test_formulas_styles_and_dimensions_unchanged(wb_path, tmp_path):
    from openpyxl import load_workbook
    orig = tmp_path / "orig.xlsx"
    shutil.copy2(wb_path, orig)
    edit(wb_path, "C10", 12)
    a, b = load_workbook(orig).active, load_workbook(wb_path).active
    assert a.dimensions == b.dimensions
    nform = 0
    for row in a.iter_rows():
        for c in row:
            d = b[c.coordinate]
            assert c._style == d._style
            if isinstance(c.value, str) and c.value.startswith("="):
                nform += 1
                assert c.value == d.value
    assert nform == 1640


def test_clear_cell(wb_path):
    info = edit(wb_path, "C10", None)
    assert info["old_value"] == pytest.approx(40.18)
    assert load_eval_cells(wb_path).get("C10", (None, None))[1] is None


@pytest.mark.parametrize("coord", ["C20", "B10", "A1", "H31"])
def test_non_input_cells_are_refused(wb_path, coord):
    sha = file_sha256(wb_path)
    with pytest.raises(writer.UnsupportedEdit):
        edit(wb_path, coord, 1)
    assert file_sha256(wb_path) == sha


def test_stale_workbook_is_refused(wb_path):
    with pytest.raises(writer.StaleWorkbook):
        writer.edit_cell(wb_path, "Sheet1", "C10", 1, "0" * 64)


def test_failed_verification_leaves_original_untouched(wb_path, monkeypatch):
    sha = file_sha256(wb_path)
    monkeypatch.setattr(writer, "verify", lambda *a, **k: ["simulated corruption"])
    with pytest.raises(writer.WriterError, match="not changed"):
        edit(wb_path, "C10", 1)
    assert file_sha256(wb_path) == sha
    assert [p.name for p in wb_path.parent.iterdir()] == [wb_path.name]


def test_locked_file_raises_locked_and_cleans_up(wb_path, monkeypatch):
    sha = file_sha256(wb_path)

    def boom(*a, **k):
        raise PermissionError("locked by Excel")
    monkeypatch.setattr(os, "replace", boom)
    with pytest.raises(writer.WorkbookLocked):
        edit(wb_path, "C10", 1)
    monkeypatch.undo()
    assert file_sha256(wb_path) == sha and len(list(wb_path.parent.iterdir())) == 1


def test_unsupported_features_make_workbook_read_only(wb_path, tmp_path):
    bad = tmp_path / "chart.xlsx"
    with zipfile.ZipFile(wb_path) as a, zipfile.ZipFile(bad, "w") as b:
        for i in a.infolist():
            b.writestr(i, a.read(i.filename))
        b.writestr("xl/charts/chart1.xml", "<x/>")
    with pytest.raises(writer.ReadOnlyWorkbook):
        writer.edit_cell(bad, "Sheet1", "C10", 1, file_sha256(bad))
