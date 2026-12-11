"""Service and API level: employees (add / rename / remove, similar-name check), rate, year sheets, sheet-aware edits."""
import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from app import analytics
from app.db import file_sha256
from app.main import create_app
from app.parser import load_eval_cells, parse_workbook
from app.service import ServiceError


def latest(svc, sheet="Sheet1"):
    c = svc.conn()
    return c.execute("SELECT * FROM sections WHERE sheet=? ORDER BY seq DESC LIMIT 1", (sheet,)).fetchone()


def names(svc, section_id):
    return [r["header_raw"] for r in svc.conn().execute("SELECT header_raw FROM section_columns WHERE section_id=? ORDER BY col", (section_id,))]


# ------------------------------------------------------------------------------------------ employees
def test_add_employee_end_to_end_with_history_backup_and_reimport(registered):
    svc, wid, path = registered
    sec = latest(svc)
    assert svc.add_employee(wid, sec["id"], "Meena")["ok"]
    sec = latest(svc)
    assert names(svc, sec["id"])[-1] == "Meena" and len(names(svc, sec["id"])) == 6
    c = svc.conn()
    assert c.execute("SELECT status FROM edit_history WHERE status='employee added'").fetchone()
    assert c.execute("SELECT reason FROM backups").fetchone()["reason"].startswith("before adding Meena")
    assert c.execute("SELECT COUNT(*) FROM employees WHERE norm='meena'").fetchone()[0] == 1
    g = analytics.week_grid(c, sec["id"])
    assert [x["employee"] for x in g["columns"]][-1] == "Meena" and g["is_latest"]
    assert all(cell["editable"] for r in g["rows"] if r["kind"] == "entry" for col, cell in r["cells"].items() if col == "H")


def test_similar_name_asks_for_confirmation_and_force_adds_it(registered):
    svc, wid, path = registered
    sec = latest(svc)
    sha = file_sha256(path)
    with pytest.raises(ServiceError) as e:
        svc.add_employee(wid, sec["id"], "Leelaa")
    assert e.value.status == 409 and e.value.extra["code"] == "similar" and "Leela" in e.value.extra["similar"]
    assert file_sha256(path) == sha
    svc.add_employee(wid, sec["id"], "Leelaa", force=True)
    assert "Leelaa" in names(svc, latest(svc)["id"])


@pytest.mark.parametrize("name", ["leela", "LEELA", " Leela "])
def test_exact_duplicates_are_refused_outright(registered, name):
    svc, wid, _ = registered
    with pytest.raises(ServiceError, match="already in this week") as e:
        svc.add_employee(wid, latest(svc)["id"], name, force=True)
    assert e.value.status == 409


def test_a_name_from_earlier_weeks_is_the_same_person_not_a_warning(registered):
    svc, wid, _ = registered
    sec = latest(svc)
    svc.remove_employee(wid, sec["id"], "E")                      # remove Aseena from the latest week...
    svc.add_employee(wid, latest(svc)["id"], "Aseena")            # ...and add her back: exact match with history, no similar-name prompt
    assert svc.conn().execute("SELECT COUNT(*) FROM employees WHERE norm='aseena'").fetchone()[0] == 1


def test_remove_employee_only_in_the_latest_week_and_keeps_history(registered):
    svc, wid, path = registered
    sec = latest(svc)
    before = analytics.summary(svc.conn(), {"workbook_ids": [wid]})["totals"]["production"]
    svc.remove_employee(wid, sec["id"], "D")                      # Pechi
    after_sec = latest(svc)
    assert "Pechi" not in names(svc, after_sec["id"]) and len(names(svc, after_sec["id"])) == 4
    older = svc.conn().execute("SELECT id FROM sections WHERE seq=53").fetchone()["id"]
    assert "pechi" in [n.lower() for n in names(svc, older)]
    with pytest.raises(ServiceError) as e:
        svc.remove_employee(wid, older, "C")
    assert e.value.status == 409 and "latest week" in str(e.value)
    after = analytics.summary(svc.conn(), {"workbook_ids": [wid]})["totals"]["production"]
    assert after <= before                                         # only this week's removed column is gone


def test_rename_in_all_weeks_keeps_one_employee_across_history(registered):
    svc, wid, path = registered
    sec = latest(svc)
    before = analytics.employees_list(svc.conn())["employees"]
    leela_prod = next(e["production"] for e in before if e["norm"] == "leela")
    r = svc.rename_employee(wid, sec["id"], "C", "Leelavathi", all_weeks=True)
    assert r["changed"] == 54
    heads = {c.value for ws in [load_workbook(path).active] for row in ws.iter_rows() for c in row if isinstance(c.value, str) and "eela" in c.value}
    assert heads == {"Leelavathi"}
    emps = {e["norm"]: e for e in analytics.employees_list(svc.conn())["employees"]}
    assert "leela" not in emps and emps["leelavathi"]["production"] == pytest.approx(leela_prod) and emps["leelavathi"]["weeks"] == 54


def test_rename_this_week_only(registered):
    svc, wid, path = registered
    sec = latest(svc)
    assert svc.rename_employee(wid, sec["id"], "C", "Leelavathi", all_weeks=False)["changed"] == 1
    emps = {e["norm"] for e in analytics.employees_list(svc.conn())["employees"]}
    assert {"leela", "leelavathi"} <= emps


@pytest.mark.parametrize("new,status", [("Pechi", 409), ("  pechi", 409), ("", 400), ("x" * 31, 400), ("a<b", 400)])
def test_rename_validation(registered, new, status):
    svc, wid, path = registered
    sha = file_sha256(path)
    with pytest.raises(ServiceError) as e:
        svc.rename_employee(wid, latest(svc)["id"], "C", new)
    assert e.value.status == status and file_sha256(path) == sha


def test_employee_changes_are_blocked_by_queued_edits_and_locked_files(registered, monkeypatch):
    from app import writer
    svc, wid, path = registered
    sec = latest(svc)
    sha = file_sha256(path)
    monkeypatch.setattr(writer.os, "replace", lambda *a, **k: (_ for _ in ()).throw(PermissionError("locked")))
    with pytest.raises(ServiceError, match="Excel has this workbook open"):
        svc.add_employee(wid, sec["id"], "Meena")
    assert file_sha256(path) == sha and svc.conn().execute("SELECT COUNT(*) FROM backups").fetchone()[0] == 0
    svc.edit_cells(wid, [{"row": 10, "col": "C", "value": 5}])       # queued
    monkeypatch.undo()
    with pytest.raises(ServiceError, match="waiting for Excel"):
        svc.add_employee(wid, sec["id"], "Meena")


# ------------------------------------------------------------------------------------------ rate
def test_set_week_rate_updates_wages_everywhere(registered):
    svc, wid, path = registered
    sec = latest(svc)
    before = analytics.summary(svc.conn(), {"workbook_ids": [wid], "seqs": [54]})["totals"]["wages"]
    assert svc.set_week_rate(wid, sec["id"], 10, "40 S")["linked_now"] is True
    g = analytics.week_grid(svc.conn(), latest(svc)["id"])
    assert g["rate"] == {"count": "40 S", "value": 10.0, "linked": True, "editable": True}
    after = analytics.summary(svc.conn(), {"workbook_ids": [wid], "seqs": [54]})["totals"]["wages"]
    assert after == pytest.approx(before * 10 / 9)
    assert svc.set_week_rate(wid, sec["id"], 11)["linked_now"] is False
    assert latest(svc)["count_text"] == "40 S"                               # not provided = unchanged


def test_rate_preview_for_unlinked_and_linked_weeks_writes_nothing(registered):
    svc, wid, path = registered
    sec = latest(svc)
    sha = file_sha256(path)
    wages_cell = svc.conn().execute("SELECT col, row FROM cells WHERE section_id=? AND kind='wages' AND value_num>0 LIMIT 1", (sec["id"],)).fetchone()
    old = load_eval_cells(path)[f"{wages_cell['col']}{wages_cell['row']}"][1]
    ch = {c["coord"]: c for c in svc.preview(wid, [], None, {"section_id": sec["id"], "value": 18})}
    assert ch[f"{wages_cell['col']}{wages_cell['row']}"]["v"] == pytest.approx(old * 2)       # embedded constant: previewed as if linked
    svc.set_week_rate(wid, sec["id"], 9)
    sha2 = file_sha256(path)
    ch = {c["coord"]: c for c in svc.preview(wid, [], None, {"section_id": latest(svc)["id"], "value": 18})}
    assert ch[f"{wages_cell['col']}{wages_cell['row']}"]["v"] == pytest.approx(old * 2) and file_sha256(path) == sha2 != sha


def test_rate_needs_a_standard_wages_formula(registered):
    svc, wid, path = registered
    odd = svc.conn().execute("SELECT id FROM sections WHERE seq=26").fetchone()
    assert svc.set_week_rate(wid, odd["id"], 8)["ok"]                       # old weeks work too (rate 9 -> 8)
    with pytest.raises(ServiceError):
        svc.set_week_rate(wid, odd["id"], -3)


# ------------------------------------------------------------------------------------------ year sheets
def test_suggestions_for_a_new_year_sheet(registered):
    svc, wid, _ = registered
    s = svc.suggest_sheet(wid)
    assert (s["name"], s["template_sheet"], s["start"], s["end"]) == ("2027", "Sheet1", "2026-11-14", "2026-11-20")


def test_add_year_sheet_end_to_end(registered):
    svc, wid, path = registered
    r = svc.add_sheet(wid, "2027", "2027-01-03", "2027-01-09")
    assert r["sheet"] == "2027" and r["label"] == "3.1.27 to 9.1.27"
    assert [s["name"] for s in svc.sheets(wid)] == ["Sheet1", "2027"]
    assert load_workbook(path).sheetnames == ["Sheet1", "2027"]
    c = svc.conn()
    assert len(analytics.weeks_list(c, wid, "2027")) == 1 and len(analytics.weeks_list(c, wid, "Sheet1")) == 54
    assert analytics.week_grid(c, r["section_id"])["is_latest"] and analytics.week_grid(c, latest(svc)["id"])["is_latest"]
    assert svc.suggest_sheet(wid)["name"] == "2028" and svc.suggest_sheet(wid)["template_sheet"] == "2027"
    assert c.execute("SELECT status FROM edit_history WHERE status='sheet added'").fetchone()


def test_edits_in_a_year_sheet_never_touch_the_same_row_of_another_sheet(registered):
    svc, wid, path = registered
    svc.add_sheet(wid, "2027", "2027-01-03", "2027-01-09")
    c = svc.conn()
    ent = c.execute("SELECT MIN(sr.row) AS r FROM section_rows sr JOIN sections s ON s.id=sr.section_id WHERE s.sheet='2027' AND sr.kind='entry'").fetchone()["r"]
    assert ent == 10                                                         # the same row number exists in Sheet1 (40.18)
    r = svc.edit_cells(wid, [{"row": ent, "col": "C", "value": 33}], sheet="2027")
    assert r["verified"]
    assert load_eval_cells(path, "2027")[f"C{ent}"][1] == 33 and load_eval_cells(path, "Sheet1")[f"C{ent}"][1] == 40.18
    prev = {x["coord"]: x for x in svc.preview(wid, [{"row": ent, "col": "D", "value": 7}], "2027")}
    assert any(k.startswith("D") for k in prev)
    with pytest.raises(ServiceError, match="no sheet named"):
        svc.edit_cells(wid, [{"row": 10, "col": "C", "value": 1}], sheet="Nope")


def test_weeks_in_a_year_sheet_follow_the_same_rules(registered):
    svc, wid, path = registered
    svc.add_sheet(wid, "2027", "2027-01-03", "2027-01-09")
    with pytest.raises(ServiceError, match="still empty"):
        svc.add_week(wid, "2027-01-10", "2027-01-16", sheet="2027")
    svc.edit_cells(wid, [{"row": 10, "col": "C", "value": 5}], sheet="2027")
    assert svc.add_week(wid, "2027-01-10", "2027-01-16", sheet="2027")["seq"] == 2
    assert svc.suggest_week(wid, "Sheet1")["start"] == "2026-11-14"        # Sheet1 is untouched
    assert len(parse_workbook(path).sections) == 56


@pytest.mark.parametrize("name,start,end,status", [
    ("2027", "2026-11-10", "2026-11-16", 400),     # starts before the latest week ends
    ("2027", "2027-01-09", "2027-01-03", 400),
    ("Sheet1", "2027-01-03", "2027-01-09", 409),   # duplicate name
    ("bad:name", "2027-01-03", "2027-01-09", 409),
    ("2027", "nope", "2027-01-09", 400),
])
def test_year_sheet_validation(registered, name, start, end, status):
    svc, wid, path = registered
    sha = file_sha256(path)
    with pytest.raises(ServiceError) as e:
        svc.add_sheet(wid, name, start, end)
    assert e.value.status == status and file_sha256(path) == sha


def test_queued_edit_in_a_year_sheet_is_applied_to_that_sheet(registered, monkeypatch):
    from app import writer
    svc, wid, path = registered
    svc.add_sheet(wid, "2027", "2027-01-03", "2027-01-09")
    monkeypatch.setattr(writer.os, "replace", lambda *a, **k: (_ for _ in ()).throw(PermissionError("locked")))
    assert svc.edit_cells(wid, [{"row": 10, "col": "C", "value": 9}], sheet="2027")["queued"]
    monkeypatch.undo()
    svc.apply_pending()
    assert load_eval_cells(path, "2027")["C10"][1] == 9 and load_eval_cells(path, "Sheet1")["C10"][1] == 40.18


def test_export_and_search_know_about_sheets(registered):
    svc, wid, path = registered
    svc.add_sheet(wid, "2027", "2027-01-03", "2027-01-09")
    ob = svc.conn().execute("SELECT MIN(sr.row) AS r FROM section_rows sr JOIN sections s ON s.id=sr.section_id WHERE s.sheet='2027' AND sr.kind='ob'").fetchone()["r"]
    svc.edit_cells(wid, [{"row": ob, "col": "C", "value": 4}], sheet="2027")
    c = svc.conn()
    assert {r["sheet"] for r in analytics.query_entries(c, {"kinds": ["ob"]}, limit=10000)["rows"]} == {"Sheet1", "2027"}
    only = analytics.query_entries(c, {"sheets": ["2027"], "kinds": ["ob"]}, limit=10000)["rows"]
    assert only and {r["sheet"] for r in only} == {"2027"}
    out = svc.export("filtered", {"workbook_ids": [wid], "kinds": ["ob"]}, wid)
    ws = load_workbook(out["path"])["Entries"]
    assert [c.value for c in ws[1]][:3] == ["Workbook", "Sheet", "Week no."]


# ------------------------------------------------------------------------------------------ API
def test_api_flow_for_employees_rate_and_sheets(tmp_path, wb_path):
    app = create_app(tmp_path / "data", start_monitor=False)
    with TestClient(app, raise_server_exceptions=False) as c:
        wid = c.post("/api/workbooks", json={"path": str(wb_path)}).json()["id"]
        sec = c.get(f"/api/weeks?workbook_id={wid}").json()[-1]
        g = c.get(f"/api/weeks/{sec['id']}").json()
        assert g["is_latest"] and g["rate"]["linked"] is False and g["rate"]["value"] == 9
        sim = c.post("/api/week-employee", json={"workbook_id": wid, "section_id": sec["id"], "name": "Leelaa"})
        assert sim.status_code == 409 and sim.json()["code"] == "similar" and "Leela" in sim.json()["similar"]
        assert c.post("/api/week-employee", json={"workbook_id": wid, "section_id": sec["id"], "name": "Meena"}).status_code == 200
        assert c.post("/api/week-employee/rename", json={"workbook_id": wid, "section_id": sec["id"], "col": "H", "name": "Meenakshi", "all_weeks": False}).json()["changed"] == 1
        assert c.post("/api/week-employee/remove", json={"workbook_id": wid, "section_id": sec["id"], "col": "H"}).status_code == 200
        assert c.put("/api/week-rate", json={"workbook_id": wid, "section_id": sec["id"], "rate": 10.5, "count": "40 S"}).status_code == 200
        pv = c.post("/api/preview", json={"workbook_id": wid, "edits": [], "rate": {"section_id": sec["id"], "value": 20}}).json()["changes"]
        assert pv
        bad = c.put("/api/week-rate", json={"workbook_id": wid, "section_id": sec["id"], "rate": -1})
        assert bad.status_code == 409 and "number" in bad.json()["detail"]
        s = c.get(f"/api/sheets/suggest?workbook_id={wid}").json()
        r = c.post("/api/sheets", json={"workbook_id": wid, "name": s["name"], "week_start": "2027-01-03", "week_end": "2027-01-09"})
        assert r.status_code == 200 and [x["name"] for x in c.get(f"/api/sheets?workbook_id={wid}").json()] == ["Sheet1", "2027"]
        put = c.put("/api/cells", json={"workbook_id": wid, "sheet": "2027", "edits": [{"row": 10, "col": "C", "value": 2}]})
        assert put.status_code == 200
        assert len(c.get(f"/api/weeks?workbook_id={wid}&sheet=2027").json()) == 1
