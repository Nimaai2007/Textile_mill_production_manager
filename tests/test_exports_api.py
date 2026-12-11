import shutil
from pathlib import Path

import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from app.db import file_sha256
from app.main import create_app


def test_filtered_export_contains_only_matching_rows_and_never_touches_source(registered):
    svc, wid, path = registered
    sha = file_sha256(path)
    r = svc.export("filtered", {"workbook_ids": [wid], "kinds": ["prodn"], "value_min": 400}, wid)
    wb = load_workbook(r["path"])
    assert wb.sheetnames == ["Weeks", "Entries", "Summary", "Filters"]
    rows = list(wb["Entries"].iter_rows(min_row=2, values_only=True))
    assert rows and all(row[7] == "prodn" and row[11] >= 400 for row in rows)
    assert file_sha256(path) == sha and Path(r["path"]).parent != path.parent
    filters = [tuple(x) for x in wb["Filters"].iter_rows(values_only=True)]
    assert any(k == "value_min" for k, _ in filters)


def test_export_applies_employee_and_date_filters(registered):
    svc, wid, _ = registered
    c = svc.conn()
    jothi = c.execute("SELECT id FROM employees WHERE norm='jothi'").fetchone()["id"]
    r = svc.export("filtered", {"employee_ids": [jothi], "kinds": ["prodn"], "date_from": "2025-11-01", "date_to": "2025-11-30"}, wid)
    rows = list(load_workbook(r["path"])["Entries"].iter_rows(min_row=2, values_only=True))
    assert rows and {row[6] for row in rows} == {"Jothi"} and all(row[4].year == 2025 and row[4].month == 11 for row in rows)


def test_complete_workbook_export_is_byte_identical_copy(registered):
    svc, wid, path = registered
    r = svc.export("workbook", {}, wid)
    assert file_sha256(r["path"]) == file_sha256(path) == r["sha256"]


def test_exports_never_overwrite_existing_files(registered):
    svc, wid, _ = registered
    a = svc.export("summary", {"workbook_ids": [wid]}, wid)["path"]
    b = svc.export("summary", {"workbook_ids": [wid]}, wid)["path"]
    assert a != b and Path(a).exists() and Path(b).exists()


def test_summary_report_sheets(registered):
    svc, wid, _ = registered
    r = svc.export("summary", {"workbook_ids": [wid]}, wid)
    wb = load_workbook(r["path"])
    assert wb.sheetnames == ["Filters", "Employees", "Weeks", "Definitions"]
    assert wb["Weeks"].max_row == 55   # header + 54 weeks


@pytest.fixture
def client(tmp_path, wb_path):
    app = create_app(tmp_path / "data", start_monitor=False)
    with TestClient(app) as c:
        c.wid = c.post("/api/workbooks", json={"path": str(wb_path)}).json()["id"]
        yield c


def test_api_overview_matches_excel_totals(client):
    cards = client.post("/api/overview", json={"workbook_ids": [client.wid]}).json()["cards"]
    assert cards["weeks"] == 54
    assert cards["total_production"] == pytest.approx(59485.192)
    assert cards["total_employee_wages"] == pytest.approx(531278.768)
    assert "weekly_wage_total_as_in_excel" not in cards            # the struck-out fixed-amount total is gone everywhere


def test_api_rejects_edits_to_formula_cells_and_bad_paths(client):
    assert client.put("/api/cell", json={"workbook_id": client.wid, "row": 20, "col": "C", "value": 1}).status_code == 409
    assert client.post("/api/workbooks", json={"path": "/no/such/file.xlsx"}).status_code == 400
    assert client.post("/api/workbooks", json={"path": __file__}).status_code == 400


def test_api_week_grid_marks_only_input_cells_editable(client):
    g = client.get("/api/weeks/1").json()
    editable = {(r["kind"]) for r in g["rows"] for c in r["cells"].values() if c["editable"]}
    assert editable <= {"ob", "entry", "pc", "waste", "cb", "days"}
    assert all(not c["editable"] for r in g["rows"] if r["kind"] in ("total", "prodn", "wages") for c in r["cells"].values())


def test_api_export_download_roundtrip(client):
    r = client.post("/api/export/filtered", json={"filters": {"workbook_ids": [client.wid]}, "workbook_id": client.wid}).json()
    d = client.get(f"/api/exports/{r['id']}/download")
    assert d.status_code == 200 and d.content[:2] == b"PK"


def test_api_serves_the_ui(client):
    assert "Textile Mill Production Manager" in client.get("/").text
    assert client.get("/app.js").status_code == 200
