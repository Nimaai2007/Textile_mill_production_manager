"""'Add Entry': append a new empty week below the last one, cloned from it. Plus export-folder handling."""
import re
import shutil
import zipfile

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from app import analytics, writer
from app.db import file_sha256
from app.main import create_app
from app.parser import load_eval_cells, parse_workbook
from app.service import ServiceError

from .conftest import FIXTURE, external_edit

LABEL = "14.11.26 to 20.11.26"


def add(path, label=LABEL, **kw):
    return writer.append_week(path, "Sheet1", label, file_sha256(path), **kw)


# ----------------------------------------------------------------------------- writer level
def test_new_week_is_an_exact_structural_copy_of_the_latest_week_and_empty(wb_path):
    before = parse_workbook(wb_path)
    info = add(wb_path)
    after = parse_workbook(wb_path)
    tmpl, new = after.sections[-2], after.sections[-1]
    assert len(after.sections) == 55 and new.label_raw == LABEL and new.parsed_start == "2026-11-14" and new.date_status == "ok"
    assert [k for (_r, k, *_x) in new.rows] == [k for (_r, k, *_x) in tmpl.rows]
    assert [(c, h) for c, h, _n in new.columns] == [(c, h) for c, h, _n in tmpl.columns]        # same employees, same order
    assert not [c for c in new.cells if c.employee_norm and c.kind in ("ob", "entry", "pc", "waste", "cb", "days") and (c.value_num is not None or c.value_text)]
    assert not [c for c in new.cells if c.kind == "note"]                                          # week-specific notes are not copied
    aux_formulas = [c for c in tmpl.cells if c.kind == "aux" and c.formula]
    assert aux_formulas and not [c for c in new.cells if c.kind == "aux" and c.formula]          # the struck-out cells are not copied
    assert after.report["formulas"] == before.report["formulas"] + info["formulas_created"]
    assert info["formulas_created"] == len([c for c in tmpl.cells if c.formula]) - len(aux_formulas)
    assert info["copied_from_week"] == 54 and info["unsupported_formulas"] == 0


def test_new_week_formulas_point_at_the_new_rows_not_the_old_ones(wb_path):
    add(wb_path)
    res = parse_workbook(wb_path)
    tmpl, new = res.sections[-2], res.sections[-1]
    d = new.label_row - tmpl.label_row
    f_t = {(c.row, c.col): c.formula for c in tmpl.cells if c.formula}
    f_n = {(c.row, c.col): c.formula for c in new.cells if c.formula}
    assert len(f_n) == len(f_t) - 2
    total_t = next(c for c in tmpl.cells if c.kind == "total" and c.col == "C")
    total_n = next(c for c in new.cells if c.kind == "total" and c.col == "C")
    lo, hi = map(int, re.search(r"SUM\(C(\d+):C(\d+)\)", total_t.formula).groups())
    assert total_n.formula == f"=SUM(C{lo + d}:C{hi + d})"


def test_existing_workbook_content_is_untouched(wb_path, tmp_path):
    orig = tmp_path / "orig.xlsx"
    shutil.copy2(wb_path, orig)
    add(wb_path)
    a, b = load_workbook(orig).active, load_workbook(wb_path).active
    for row in a.iter_rows():
        for c in row:
            d = b[c.coordinate]
            assert c.value == d.value and c._style == d._style, c.coordinate
    assert b.max_row == 1571
    with zipfile.ZipFile(orig) as za, zipfile.ZipFile(wb_path) as zb:
        for n in za.namelist():
            if n in ("xl/worksheets/sheet1.xml", "xl/workbook.xml", "[Content_Types].xml", "xl/_rels/workbook.xml.rels", "xl/calcChain.xml"):
                continue
            assert za.read(n) == zb.read(n), n                                     # sharedStrings, styles, printer settings, ...
        old, new = za.read("xl/worksheets/sheet1.xml").decode(), zb.read("xl/worksheets/sheet1.xml").decode()
    assert old.split("</sheetData>")[0].replace('ref="B6:I1543"', 'ref="B6:I1571"') in new      # all old rows byte-identical


def test_calc_chain_is_removed_consistently_so_excel_does_not_ask_to_repair(wb_path):
    add(wb_path)
    with zipfile.ZipFile(wb_path) as z:
        assert "xl/calcChain.xml" not in z.namelist()
        assert b"calcChain" not in z.read("[Content_Types].xml") and b"calcChain" not in z.read("xl/_rels/workbook.xml.rels")
        assert b'fullCalcOnLoad="1"' in z.read("xl/workbook.xml")


def test_row_formatting_attributes_are_cloned(wb_path):
    add(wb_path)
    xml = zipfile.ZipFile(wb_path).read("xl/worksheets/sheet1.xml").decode()
    rows = writer._xml_rows(xml)
    res = parse_workbook(wb_path)
    tmpl, new = res.sections[-2], res.sections[-1]
    d = new.label_row - tmpl.label_row
    for r in range(tmpl.label_row, tmpl.label_row + 12):
        if r in rows:
            assert rows[r][0] == rows[r + d][0], r             # spans, heights, thickTop/thickBot borders


def test_empty_week_shows_the_same_cached_results_excel_would(wb_path):
    add(wb_path)
    new = parse_workbook(wb_path).sections[-1]
    prodn = [c.value_num for c in new.cells if c.kind == "prodn"]
    assert prodn and all(v == 0 for v in prodn)
    errs = [c for c in new.cells if c.cached_error]
    assert errs and all(c.cached_error == "#DIV/0!" for c in errs)       # Avg pro = PRODN / Days with Days blank, as in Excel


def test_new_week_can_be_filled_and_another_week_added_after_it(wb_path):
    add(wb_path)
    new = parse_workbook(wb_path).sections[-1]
    entry = [r for (r, k, *_x) in new.rows if k == "entry"][:2]
    writer.edit_cells(wb_path, "Sheet1", [{"coord": f"C{entry[0]}", "value": 40}, {"coord": f"C{entry[1]}", "value": 52.5}], file_sha256(wb_path))
    total = next(c.row for c in new.cells if c.kind == "total")
    assert load_eval_cells(wb_path)[f"C{total}"][1] == 92.5
    add(wb_path, "21.11.26 to 27.11.26")
    res = parse_workbook(wb_path)
    assert len(res.sections) == 56 and res.sections[-1].label_raw == "21.11.26 to 27.11.26"
    assert load_eval_cells(wb_path)[f"C{total}"][1] == 92.5                 # week 55 survived untouched


@pytest.mark.parametrize("label", ["next week", "14.11.2026 to 20.11.2026", "14.11.26-20.11.26", "<b>14.11.26</b>", ""])
def test_bad_labels_are_rejected(wb_path, label):
    sha = file_sha256(wb_path)
    with pytest.raises(writer.UnsupportedEdit):
        add(wb_path, label)
    assert file_sha256(wb_path) == sha


def test_failed_verification_leaves_everything_untouched(wb_path, monkeypatch):
    sha = file_sha256(wb_path)
    monkeypatch.setattr(writer, "verify_append", lambda *a, **k: ["simulated problem"])
    with pytest.raises(writer.WriterError, match="not changed"):
        add(wb_path)
    assert file_sha256(wb_path) == sha and [p.name for p in wb_path.parent.iterdir()] == [wb_path.name]


def test_locked_workbook_raises_locked_without_leaving_files(wb_path, monkeypatch):
    sha = file_sha256(wb_path)
    monkeypatch.setattr(writer.os, "replace", lambda *a, **k: (_ for _ in ()).throw(PermissionError("locked")))
    with pytest.raises(writer.WorkbookLocked):
        add(wb_path)
    monkeypatch.undo()
    assert file_sha256(wb_path) == sha and len(list(wb_path.parent.iterdir())) == 1


def test_stale_workbook_is_refused(wb_path):
    with pytest.raises(writer.StaleWorkbook):
        writer.append_week(wb_path, "Sheet1", LABEL, "0" * 64)


def test_workbooks_with_merged_cells_are_not_appended_to(wb_path, tmp_path):
    bad = tmp_path / "merged.xlsx"
    with zipfile.ZipFile(wb_path) as a, zipfile.ZipFile(bad, "w") as b:
        for i in a.infolist():
            data = a.read(i.filename)
            if i.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(b"</sheetData>", b'</sheetData><mergeCells count="1"><mergeCell ref="B1:C1"/></mergeCells>', 1)
            b.writestr(i, data)
    with pytest.raises(writer.ReadOnlyWorkbook):
        writer.append_week(bad, "Sheet1", LABEL, file_sha256(bad))


# ----------------------------------------------------------------------------- service level
def test_suggestion_is_the_seven_days_after_the_latest_week(registered):
    svc, wid, _ = registered
    s = svc.suggest_week(wid)
    assert (s["last_seq"], s["start"], s["end"], s["last_is_empty"]) == (54, "2026-11-14", "2026-11-20", False)


def test_add_week_end_to_end(registered):
    svc, wid, path = registered
    r = svc.add_week(wid, "2026-11-14", "2026-11-20")
    assert r["seq"] == 55 and r["label"] == LABEL and r["formulas_created"] == 30
    assert parse_workbook(path).sections[-1].label_raw == LABEL
    c = svc.conn()
    assert c.execute("SELECT COUNT(*) FROM sections").fetchone()[0] == 55
    assert c.execute("SELECT reason FROM backups").fetchone()["reason"].startswith("before adding week")
    assert c.execute("SELECT status FROM edit_history").fetchone()["status"] == "week added"
    g = analytics.week_grid(c, r["section_id"])
    assert all(cell["editable"] for row in g["rows"] if row["kind"] in ("ob", "entry", "pc", "waste", "cb", "days") for col, cell in row["cells"].items()
               if col in {x["col"] for x in g["columns"]})
    assert svc.status()["workbooks"][0]["status"] in ("updated", "warning")


def test_new_week_accepts_entries_through_the_normal_save_path_with_live_preview(registered):
    svc, wid, path = registered
    r = svc.add_week(wid, "2026-11-14", "2026-11-20")
    c = svc.conn()
    ent = [x["row"] for x in c.execute("SELECT row FROM section_rows WHERE section_id=? AND kind='entry' ORDER BY row", (r["section_id"],))][:2]
    total = c.execute("SELECT row FROM section_rows WHERE section_id=? AND kind='total'", (r["section_id"],)).fetchone()["row"]
    prev = {x["coord"]: x for x in svc.preview(wid, [{"row": ent[0], "col": "D", "value": 45.5}])}
    assert prev[f"D{total}"]["v"] == pytest.approx(45.5)
    out = svc.edit_cells(wid, [{"row": ent[0], "col": "D", "value": 45.5}, {"row": ent[1], "col": "D", "value": 10}])
    assert out["verified"] and load_workbook(path, data_only=True).active[f"D{total}"].value == pytest.approx(55.5)


def test_cannot_add_a_second_week_while_the_latest_is_empty(registered):
    svc, wid, _ = registered
    week = svc.add_week(wid, "2026-11-14", "2026-11-20")
    assert svc.suggest_week(wid)["last_is_empty"] is True
    with pytest.raises(ServiceError) as e:
        svc.add_week(wid, "2026-11-21", "2026-11-27")
    assert e.value.status == 409 and "still empty" in str(e.value)
    first_entry = svc.conn().execute("SELECT MIN(row) AS r FROM section_rows WHERE section_id=? AND kind='entry'", (week["section_id"],)).fetchone()["r"]
    svc.edit_cells(wid, [{"row": first_entry, "col": "C", "value": 5}])
    assert svc.suggest_week(wid)["last_is_empty"] is False
    assert svc.add_week(wid, "2026-11-21", "2026-11-27")["seq"] == 56


@pytest.mark.parametrize("start,end,status", [
    ("2026-11-13", "2026-11-19", 400),     # starts on the last week's end date
    ("2026-10-01", "2026-10-07", 400),     # before the last week
    ("2026-11-20", "2026-11-14", 400),     # ends before it starts
    ("2026-11-14", "2026-11-30", 400),     # longer than a week
    ("nonsense", "2026-11-20", 400),
])
def test_invalid_dates_are_rejected_and_nothing_changes(registered, start, end, status):
    svc, wid, path = registered
    sha = file_sha256(path)
    with pytest.raises(ServiceError) as e:
        svc.add_week(wid, start, end)
    assert e.value.status == status and file_sha256(path) == sha


def test_queued_edits_block_adding_a_week(registered, monkeypatch):
    svc, wid, path = registered
    monkeypatch.setattr(writer.os, "replace", lambda *a, **k: (_ for _ in ()).throw(PermissionError("locked")))
    svc.edit_cells(wid, [{"row": 10, "col": "C", "value": 5}])
    monkeypatch.undo()
    with pytest.raises(ServiceError, match="waiting for Excel"):
        svc.add_week(wid, "2026-11-14", "2026-11-20")


def test_locked_excel_gives_a_clear_message_and_no_leftovers(registered, monkeypatch):
    svc, wid, path = registered
    sha = file_sha256(path)
    monkeypatch.setattr(writer.os, "replace", lambda *a, **k: (_ for _ in ()).throw(PermissionError("locked")))
    with pytest.raises(ServiceError, match="workbook open"):
        svc.add_week(wid, "2026-11-14", "2026-11-20")
    monkeypatch.undo()
    assert file_sha256(path) == sha and svc.conn().execute("SELECT COUNT(*) FROM backups").fetchone()[0] == 0


def test_excel_changed_first_means_refresh_and_no_week(registered):
    svc, wid, path = registered
    external_edit(path, "C10", 77)
    with pytest.raises(ServiceError, match="changed in Excel"):
        svc.add_week(wid, "2026-11-14", "2026-11-20")
    assert len(parse_workbook(path).sections) == 54
    assert svc.conn().execute("SELECT value_num FROM cells WHERE row=10 AND col='C'").fetchone()[0] == 77


# ----------------------------------------------------------------------------- export folder (the reported crash)
def test_export_folder_that_is_a_file_gives_a_clear_error_instead_of_crashing(registered, tmp_path):
    svc, wid, path = registered
    c = svc.conn()
    with c:
        c.execute("INSERT OR REPLACE INTO settings VALUES('export_dir', ?)", ('"' + str(path).replace("\\", "\\\\") + '"',))   # the saved bad value
    for kind in ("filtered", "summary", "workbook"):
        with pytest.raises(ServiceError) as e:
            svc.export(kind, {"workbook_ids": [wid]}, wid)
        assert e.value.status == 400 and "set to a file" in str(e.value) and "Settings" in str(e.value)


def test_settings_reject_a_file_as_export_folder_and_accept_real_folders(registered, tmp_path):
    svc, wid, path = registered
    with pytest.raises(ServiceError, match="file, not a folder"):
        svc.save_settings({"export_dir": str(path)})
    assert svc.conn().execute("SELECT 1 FROM settings WHERE key='export_dir'").fetchone() is None     # nothing bad was saved
    good = tmp_path / "My Exports" / "2026"
    assert svc.save_settings({"export_dir": f'"{good}"'})["export_dir"] == str(good)                      # quotes stripped, folder created
    out = svc.export("summary", {"workbook_ids": [wid]}, wid)
    assert str(good) in out["path"] and good.is_dir()
    with pytest.raises(ServiceError):
        svc.save_settings({"sync_interval_sec": 0})
    assert svc.save_settings({"export_dir": ""})["export_dir"] == ""


def test_api_reports_these_problems_as_readable_json(tmp_path, wb_path):
    app = create_app(tmp_path / "data", start_monitor=False)
    with TestClient(app, raise_server_exceptions=False) as c:
        wid = c.post("/api/workbooks", json={"path": str(wb_path)}).json()["id"]
        bad = c.put("/api/settings", json={"export_dir": str(wb_path)})
        assert bad.status_code == 400 and "file, not a folder" in bad.json()["detail"]
        s = c.get(f"/api/new-week?workbook_id={wid}").json()
        assert s["start"] == "2026-11-14"
        r = c.post("/api/new-week", json={"workbook_id": wid, "week_start": s["start"], "week_end": s["end"]})
        assert r.status_code == 200 and r.json()["seq"] == 55
        again = c.post("/api/new-week", json={"workbook_id": wid, "week_start": "2026-11-21", "week_end": "2026-11-27"})
        assert again.status_code == 409 and "still empty" in again.json()["detail"]
        app.state.service.export = lambda *a, **k: (_ for _ in ()).throw(RuntimeError("boom"))
        crash = c.post("/api/export/filtered", json={"filters": {}, "workbook_id": wid})
        assert crash.status_code == 500 and "Unexpected error" in crash.json()["detail"]
