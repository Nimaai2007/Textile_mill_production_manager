"""Synchronisation, conflict rules, queueing, backups and registration behaviour."""
import os

import pytest
from openpyxl import load_workbook

from app import writer
from app.db import file_sha256
from app.service import ServiceError
from app.sync import Monitor

from .conftest import external_edit


def cell(svc, wid, row, col):
    c = svc.conn()
    try:
        r = c.execute("SELECT * FROM cells WHERE workbook_id=? AND row=? AND col=?", (wid, row, col)).fetchone()
        return r["value_num"] if r else None
    finally:
        c.close()


def history_sources(svc, wid):
    c = svc.conn()
    try:
        return [r["source"] for r in c.execute("SELECT source FROM sync_history WHERE workbook_id=? ORDER BY id", (wid,))]
    finally:
        c.close()


def test_import_is_idempotent(registered):
    svc, wid, _ = registered
    c = svc.conn()
    from app import db
    r = db.import_workbook(c, wid, force=True)
    assert r["cells_changed"] == r["cells_added"] == r["cells_removed"] == 0
    assert db.import_workbook(c, wid) == {"changed": False, "sha256": db.import_workbook(c, wid)["sha256"]}


def test_edit_in_app_writes_excel_makes_backup_and_history(registered):
    svc, wid, path = registered
    r = svc.edit_cell(wid, 10, "C", 61.25)
    assert r["applied"] and r["verified"] and not r["queued"]
    assert load_workbook(path, data_only=True).active["C10"].value == 61.25
    assert cell(svc, wid, 10, "C") == 61.25
    c = svc.conn()
    assert c.execute("SELECT status FROM edit_history").fetchone()["status"] == "applied"
    assert c.execute("SELECT reason FROM backups").fetchone()["reason"] == "before edit C10"


def test_formula_cells_and_labels_cannot_be_edited_from_the_app(registered):
    svc, wid, path = registered
    sha = file_sha256(path)
    for row, col in [(20, "C"), (22, "C"), (23, "C")]:
        with pytest.raises(ServiceError) as e:
            svc.edit_cell(wid, row, col, 5)
        assert e.value.status == 409
    assert file_sha256(path) == sha


def test_excel_wins_when_it_changed_before_an_app_edit(registered):
    svc, wid, path = registered
    external_edit(path, "C10", 99.5)
    with pytest.raises(ServiceError) as e:
        svc.edit_cell(wid, 10, "C", 12)
    assert e.value.status == 409 and "changed in Excel" in str(e.value)
    assert cell(svc, wid, 10, "C") == 99.5                      # DB refreshed to Excel's value
    assert load_workbook(path, data_only=True).active["C10"].value == 99.5   # app edit was not applied
    c = svc.conn()
    assert c.execute("SELECT status FROM edit_history").fetchone()["status"] == "discarded"


def test_locked_workbook_queues_edit_then_applies_when_released(registered, monkeypatch):
    svc, wid, path = registered

    def locked(*a, **k):
        raise PermissionError("open in Excel")
    monkeypatch.setattr(writer.os, "replace", locked)
    r = svc.edit_cell(wid, 10, "C", 70)
    assert r["queued"] is True
    assert svc.status()["workbooks"][0]["status"] == "pending"
    assert load_workbook(path, data_only=True).active["C10"].value == 40.18   # untouched while locked
    monkeypatch.undo()
    svc.apply_pending()
    assert load_workbook(path, data_only=True).active["C10"].value == 70
    assert svc.status()["workbooks"][0]["pending_edits"] == 0


def test_queued_edit_is_discarded_if_excel_changed_meanwhile(registered, monkeypatch):
    svc, wid, path = registered
    monkeypatch.setattr(writer.os, "replace", lambda *a, **k: (_ for _ in ()).throw(PermissionError("locked")))
    assert svc.edit_cell(wid, 10, "C", 70)["queued"]
    monkeypatch.undo()
    external_edit(path, "C10", 88)
    svc.apply_pending()
    assert load_workbook(path, data_only=True).active["C10"].value == 88      # Excel's change kept
    assert cell(svc, wid, 10, "C") == 88
    c = svc.conn()
    assert "discarded" in [r["status"] for r in c.execute("SELECT status FROM edit_history")]


def test_monitor_detects_external_save_after_debounce(registered):
    svc, wid, path = registered
    mon = Monitor(svc)
    mon.tick()
    external_edit(path, "C10", 55.5)
    mon.tick()                                   # change seen, waiting for the save to settle
    assert svc.status()["workbooks"][0]["status"] == "syncing"
    assert cell(svc, wid, 10, "C") == 40.18
    mon.tick()                                   # stable now: re-imported
    assert cell(svc, wid, 10, "C") == 55.5
    assert history_sources(svc, wid).count("external") == 1


def test_apps_own_writes_are_not_reimported_as_external(registered):
    svc, wid, path = registered
    mon = Monitor(svc)
    mon.tick()
    svc.edit_cell(wid, 10, "C", 61)
    for _ in range(4):
        mon.tick()
    assert "external" not in history_sources(svc, wid)
    assert svc.status()["workbooks"][0]["status"] in ("updated", "warning")


def test_startup_reconcile_picks_up_changes_made_while_app_was_closed(registered):
    svc, wid, path = registered
    external_edit(path, "D10", 123.0)
    out = svc.reconcile_all("startup")
    assert out and cell(svc, wid, 10, "D") == 123.0
    assert history_sources(svc, wid)[-1] == "startup"


def test_missing_file_keeps_registration_and_last_data(registered):
    svc, wid, path = registered
    path.unlink()
    svc.reconcile_all("startup")
    st = svc.status()["workbooks"][0]
    assert st["status"] == "error" and cell(svc, wid, 10, "C") == 40.18


def test_unreadable_file_does_not_wipe_existing_data(registered):
    svc, wid, path = registered
    path.write_bytes(b"not a workbook")
    with pytest.raises(ServiceError):
        svc.refresh(wid, "manual")
    assert cell(svc, wid, 10, "C") == 40.18
    assert svc.status()["workbooks"][0]["status"] == "error"


def test_removing_a_registration_never_deletes_the_excel_file(registered):
    svc, wid, path = registered
    svc.remove(wid)
    assert path.exists() and svc.status()["workbooks"] == []


def test_two_workbooks_are_independent(svc, wb_path, tmp_path):
    import shutil
    other = tmp_path / "work" / "Production 2026.xlsx"
    shutil.copy2(wb_path, other)
    a, b = svc.register(wb_path), svc.register(other)
    svc.edit_cell(a, 10, "C", 70)
    assert cell(svc, a, 10, "C") == 70 and cell(svc, b, 10, "C") == 40.18


def test_alias_confirmation_merges_employees_and_never_touches_excel(registered):
    svc, wid, path = registered
    from app import analytics, db
    sha = file_sha256(path)
    c = svc.conn()
    assert len(analytics.employees_list(c)["employees"]) == 6
    db.set_alias(c, "asseena", "aseena", "confirmed")
    svc.refresh(wid, "manual")
    emps = analytics.employees_list(svc.conn())["employees"]
    assert len(emps) == 5 and file_sha256(path) == sha


def test_backup_restore_returns_file_and_data_to_previous_state(registered):
    svc, wid, path = registered
    original = file_sha256(path)
    svc.edit_cell(wid, 10, "C", 61)
    assert file_sha256(path) != original
    c = svc.conn()
    bid = c.execute("SELECT id FROM backups ORDER BY id LIMIT 1").fetchone()["id"]
    svc.restore_backup(bid)
    assert file_sha256(path) == original and cell(svc, wid, 10, "C") == 40.18
    assert c.execute("SELECT COUNT(*) FROM backups WHERE reason='before restore'").fetchone()[0] == 1


def test_corrupted_backup_is_refused(registered):
    svc, wid, path = registered
    svc.edit_cell(wid, 10, "C", 61)
    c = svc.conn()
    b = c.execute("SELECT * FROM backups ORDER BY id LIMIT 1").fetchone()
    open(b["path"], "ab").write(b"corrupt")
    before = file_sha256(path)
    with pytest.raises(ServiceError):
        svc.restore_backup(b["id"])
    assert file_sha256(path) == before


def test_excel_lock_file_is_reported_as_open_in_excel(registered):
    svc, wid, path = registered
    (path.parent / ("~$" + path.name)).write_bytes(b"x")
    assert svc.status()["workbooks"][0]["excel_open"] is True
