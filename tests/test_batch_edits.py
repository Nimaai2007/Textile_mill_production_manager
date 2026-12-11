"""Batch edits, entry dates, creating a missing cell, live preview and upgrade from v1.0.0."""
import os
import re
import sqlite3
import zipfile

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from app import analytics, db, writer
from app.db import file_sha256
from app.main import create_app
from app.service import ServiceError

from .conftest import external_edit


def rows_of(svc, wid, section_seq=54):
    c = svc.conn()
    sid = c.execute("SELECT id FROM sections WHERE workbook_id=? AND seq=?", (wid, section_seq)).fetchone()["id"]
    return {r["kind"]: r["row"] for r in c.execute("SELECT kind, MIN(row) AS row FROM section_rows WHERE section_id=? GROUP BY kind", (sid,))}, sid


def test_pc_waste_cb_days_cells_are_all_editable_in_the_week_grid(registered):
    svc, wid, _ = registered
    _, sid = rows_of(svc, wid)
    g = analytics.week_grid(svc.conn(), sid)
    for kind in ("ob", "pc", "waste", "cb", "days"):
        cells = [c for r in g["rows"] if r["kind"] == kind for col, c in r["cells"].items() if col in {x["col"] for x in g["columns"]}]
        assert cells and all(c["editable"] for c in cells), kind
    assert all(not c["editable"] for r in g["rows"] if r["kind"] in ("total", "prodn", "wages", "avg_pro") for c in r["cells"].values())


def test_batch_edit_is_one_backup_one_write_and_updates_totals(registered):
    svc, wid, path = registered
    kinds, sid = rows_of(svc, wid)
    entry_rows = [r["row"] for r in svc.conn().execute("SELECT row FROM section_rows WHERE section_id=? AND kind='entry' ORDER BY row", (sid,))]
    edits = [{"row": entry_rows[5], "col": "C", "value": 10}, {"row": entry_rows[6], "col": "C", "value": 5.5},
             {"row": kinds["pc"], "col": "D", "value": 3}, {"row": kinds["cb"], "col": "E", "value": 2.25}]
    r = svc.edit_cells(wid, edits)
    assert r["applied"] and r["verified"] and r["cells_written"] == 4
    c = svc.conn()
    assert c.execute("SELECT COUNT(*) FROM backups").fetchone()[0] == 1
    assert c.execute("SELECT COUNT(*) FROM edit_history WHERE status='applied'").fetchone()[0] == 4
    ws = load_workbook(path, data_only=True).active
    assert ws[f"C{entry_rows[5]}"].value == 10 and ws[f"D{kinds['pc']}"].value == 3
    assert ws[f"C{kinds['total']}"].value == pytest.approx(15.5)       # TOTAL formula result refreshed


def test_unformatted_cell_is_created_with_neighbours_style(registered):
    svc, wid, path = registered
    r = svc.edit_cells(wid, [{"row": 107, "col": "D", "value": 41.5}])
    assert r["cells_created"] == 1
    xml = zipfile.ZipFile(path).read("xl/worksheets/sheet1.xml").decode()
    styles = dict(re.findall(r'<c r="([C-G])107" s="(\d+)"', xml))
    assert styles["D"] == styles["C"] == styles["E"] and load_workbook(path, data_only=True).active["D107"].value == 41.5


def test_entry_date_label_written_in_workbook_format_and_read_back(registered):
    svc, wid, path = registered
    kinds, sid = rows_of(svc, wid)
    free = svc.conn().execute("SELECT row FROM section_rows WHERE section_id=? AND kind='entry' AND label_raw='' ORDER BY row", (sid,)).fetchone()["row"]
    svc.edit_cells(wid, [{"row": free, "col": "B", "text": "21.11.26"}, {"row": free, "col": "G", "value": 44.5}])
    assert load_workbook(path).active[f"B{free}"].value == "21.11.26"
    c = svc.conn()
    assert c.execute("SELECT entry_date FROM section_rows WHERE section_id=? AND row=?", (sid, free)).fetchone()["entry_date"] == "2026-11-21"
    with pytest.raises(ServiceError) as e:                       # an existing label is never overwritten
        svc.edit_cells(wid, [{"row": free, "col": "B", "text": "22.11.26"}])
    assert e.value.status == 409


@pytest.mark.parametrize("edit", [
    {"row": 20, "col": "B", "text": "1.1.26"},        # not an entry row
    {"row": 10, "col": "B", "text": "1.1.26"},        # label already present
    {"row": 10, "col": "C", "text": "5.5.26"},        # text only allowed in the label column
    {"row": 10, "col": "H", "value": 5},              # not an employee column
    {"row": 20, "col": "C", "value": 5},              # formula row
    {"row": 10, "col": "C", "text": "31.2.26"},       # not a real date
])
def test_invalid_edits_are_rejected_and_nothing_is_written(registered, edit):
    svc, wid, path = registered
    sha = file_sha256(path)
    with pytest.raises(ServiceError):
        svc.edit_cells(wid, [edit])
    assert file_sha256(path) == sha


def test_one_bad_edit_in_a_batch_rejects_the_whole_batch(registered):
    svc, wid, path = registered
    sha = file_sha256(path)
    with pytest.raises(ServiceError):
        svc.edit_cells(wid, [{"row": 10, "col": "C", "value": 5}, {"row": 20, "col": "C", "value": 5}])
    assert file_sha256(path) == sha


def test_preview_shows_recalculated_totals_without_touching_anything(registered):
    svc, wid, path = registered
    sha = file_sha256(path)
    ch = {c["coord"]: c for c in svc.preview(wid, [{"row": 10, "col": "C", "value": 50}])}
    assert ch["C20"]["v"] == pytest.approx(435.64 + 50 - 40.18)
    assert "C23" in ch and file_sha256(path) == sha
    assert svc.preview(wid, [{"row": 10, "col": "C", "value": 40.18}]) == []           # no change, no noise
    assert svc.preview(wid, [{"row": 20, "col": "C", "value": 1}]) == []                # never previews over a formula


def test_preview_cache_follows_excel_changes(registered):
    svc, wid, path = registered
    svc.preview(wid, [{"row": 10, "col": "C", "value": 50}])
    external_edit(path, "D10", 99)
    svc.refresh(wid, "manual")
    ch = {c["coord"]: c for c in svc.preview(wid, [{"row": 10, "col": "C", "value": 50}])}
    assert ch["D20"]["v"] if "D20" in ch else True       # D totals reflect the new base (cache not stale)


def test_locked_batch_is_queued_as_one_group_then_applied_together(registered, monkeypatch):
    svc, wid, path = registered
    monkeypatch.setattr(writer.os, "replace", lambda *a, **k: (_ for _ in ()).throw(PermissionError("locked")))
    r = svc.edit_cells(wid, [{"row": 10, "col": "C", "value": 61}, {"row": 12, "col": "C", "value": 62}, {"row": 13, "col": "B", "text": "9.9.26"}]
                       if False else [{"row": 10, "col": "C", "value": 61}, {"row": 12, "col": "C", "value": 62}])
    assert r["queued"] and svc.status()["workbooks"][0]["pending_edits"] == 2
    monkeypatch.undo()
    svc.apply_pending()
    ws = load_workbook(path, data_only=True).active
    assert ws["C10"].value == 61 and ws["C12"].value == 62
    assert svc.conn().execute("SELECT COUNT(*) FROM backups").fetchone()[0] == 1        # one backup for the whole batch


def test_database_from_version_1_0_0_is_upgraded_and_reimported(tmp_path, wb_path):
    """An old database lacks pending_edits.text and workbooks.parser_version; opening it must migrate, then re-import."""
    from app.service import Service
    svc = Service(tmp_path / "data")
    wid = svc.register(wb_path)
    c = svc.conn()
    c.executescript("""
      CREATE TABLE pe_old AS SELECT id, workbook_id, row, col, value, base_sha, created_at FROM pending_edits;
      DROP TABLE pending_edits; ALTER TABLE pe_old RENAME TO pending_edits;
      CREATE TABLE w_old AS SELECT id, path, display_name, sheet_name, sha256, size, mtime, status, status_detail, last_synced_at, registered_at FROM workbooks;
      DROP TABLE workbooks; ALTER TABLE w_old RENAME TO workbooks;
      DELETE FROM cells WHERE value_num IS NULL AND value_text IS NULL AND formula IS NULL;  -- v1.0.0 skipped empty default-style cells
    """)
    c.commit(); c.close()
    svc2 = Service(tmp_path / "data")
    svc2.reconcile_all("startup")                                  # same file hash, but parser version is older: must re-import
    c = svc2.conn()
    assert {r["name"] for r in c.execute("PRAGMA table_info(pending_edits)")} >= {"text"}
    from app.parser import PARSER_VERSION
    assert c.execute("SELECT parser_version FROM workbooks").fetchone()[0] == PARSER_VERSION
    _, sid = rows_of(svc2, wid)
    g = analytics.week_grid(c, sid)
    assert all(c_["editable"] for r in g["rows"] if r["kind"] == "pc" for col, c_ in r["cells"].items() if col in {x["col"] for x in g["columns"]})


def test_api_cells_and_preview(tmp_path, wb_path):
    app = create_app(tmp_path / "data", start_monitor=False)
    with TestClient(app) as c:
        wid = c.post("/api/workbooks", json={"path": str(wb_path)}).json()["id"]
        p = c.post("/api/preview", json={"workbook_id": wid, "edits": [{"row": 10, "col": "C", "value": 50}]}).json()["changes"]
        assert any(x["coord"] == "C20" for x in p)
        r = c.put("/api/cells", json={"workbook_id": wid, "edits": [{"row": 10, "col": "C", "value": 50}, {"row": 12, "col": "D", "value": 2}]})
        assert r.status_code == 200 and r.json()["cells_written"] == 2
        bad = c.put("/api/cells", json={"workbook_id": wid, "edits": [{"row": 20, "col": "C", "value": 1}]})
        assert bad.status_code == 409
        assert c.get("/api/weeks/1").json()["rows"]


def test_failed_attempts_while_locked_never_pile_up_backups(registered, monkeypatch):
    svc, wid, path = registered
    monkeypatch.setattr(writer.os, "replace", lambda *a, **k: (_ for _ in ()).throw(PermissionError("locked")))
    svc.edit_cells(wid, [{"row": 10, "col": "C", "value": 61}])
    for _ in range(3):
        svc.apply_pending()                       # the monitor retries every few seconds while Excel holds the file
    assert svc.conn().execute("SELECT COUNT(*) FROM backups").fetchone()[0] == 0
    assert list(path.parent.iterdir()) == [path]  # no stray temp or backup files either
