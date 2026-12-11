"""Weeks x employees view (Find & Export): values, footer totals, and the week-number / date / employee / sheet filters."""
import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from app import analytics
from app.main import create_app


def prodn(conn, seq, employee_norm, sheet="Sheet1"):
    r = conn.execute("SELECT c.value_num FROM cells c JOIN sections s ON s.id=c.section_id JOIN employees e ON e.id=c.employee_id "
                     "WHERE s.sheet=? AND s.seq=? AND e.norm=? AND c.kind='prodn'", (sheet, seq, employee_norm)).fetchone()
    return r["value_num"] if r else None


def emp_id(conn, norm):
    return conn.execute("SELECT id FROM employees WHERE norm=?", (norm,)).fetchone()["id"]


def test_every_cell_is_that_employees_prodn_for_that_week(registered):
    svc, wid, _ = registered
    c = svc.conn()
    m = analytics.matrix(c, {"workbook_ids": [wid]})
    assert [w["seq"] for w in m["weeks"]] == list(range(1, 55))
    # the latest week's column order first; week 1's spelling "Asseena" stays a separate column until the alias is confirmed
    assert [e["name"] for e in m["employees"]] == ["Leela", "Pechi", "Aseena", "Jothi", "Girija", "Asseena"]
    for w in m["weeks"][::7] + m["weeks"][-2:]:
        for e in m["employees"]:
            cell = w["values"].get(str(e["id"]))
            expect = prodn(c, w["seq"], c.execute("SELECT norm FROM employees WHERE id=?", (e["id"],)).fetchone()["norm"])
            assert (cell is None and expect is None) or cell["production"] == pytest.approx(expect)


def test_footer_rows_follow_the_sketch(registered):
    svc, wid, _ = registered
    c = svc.conn()
    m = analytics.matrix(c, {"workbook_ids": [wid], "seqs": list(range(5, 31))})
    assert len(m["weeks"]) == 26
    for e in m["employees"]:
        t = m["totals"][str(e["id"])]
        rows = [w["values"][str(e["id"])] for w in m["weeks"] if str(e["id"]) in w["values"]]
        assert t["production"] == pytest.approx(sum(r["production"] or 0 for r in rows))
        assert t["wages"] == pytest.approx(sum(r["wages"] or 0 for r in rows))
        assert t["waste"] == pytest.approx(sum(r["waste"] or 0 for r in rows))
        assert t["weeks"] == len(rows) and t["days"] == len(rows) * 7                       # Days = no of weeks * 7
        assert t["avg_pro"] == pytest.approx(t["production"] / t["days"])                    # Avg pro = PRODN / Days
    a = m["all"]
    assert a["production"] == pytest.approx(sum(t["production"] for t in m["totals"].values()))           # SUM(TOT PRODN)
    assert a["waste"] == pytest.approx(sum(t["waste"] for t in m["totals"].values()))                     # SUM(TOT WASTE)
    assert a["waste_pct"] == pytest.approx(a["waste"] / a["production"] * 100)
    assert sum(w["total"] for w in m["weeks"]) == pytest.approx(a["production"])


def test_totals_agree_with_the_independent_summary_query(registered):
    svc, wid, _ = registered
    c = svc.conn()
    m = analytics.matrix(c, {"workbook_ids": [wid], "seqs": list(range(5, 55))})
    s = analytics.summary(c, {"workbook_ids": [wid], "seqs": list(range(5, 55))})
    assert m["all"]["production"] == pytest.approx(s["totals"]["production"])
    assert m["all"]["wages"] == pytest.approx(s["totals"]["wages"])


@pytest.mark.parametrize("seqs,expect", [([5, 6, 7], [5, 6, 7]), ([54], [54]), ([1, 54], [1, 54]), ([54, 5], [5, 54])])
def test_week_number_filter_returns_exactly_those_weeks_in_order(registered, seqs, expect):
    svc, wid, _ = registered
    assert [w["seq"] for w in analytics.matrix(svc.conn(), {"workbook_ids": [wid], "seqs": seqs})["weeks"]] == expect


def test_week_numbers_that_do_not_exist_are_reported_not_silently_dropped(registered):
    svc, wid, _ = registered
    m = analytics.matrix(svc.conn(), {"workbook_ids": [wid], "seqs": [50, 54, 55, 60]})
    assert [w["seq"] for w in m["weeks"]] == [50, 54] and m["missing"] == [55, 60] and m["max_seq"] == {"Sheet1": 54}
    none = analytics.matrix(svc.conn(), {"workbook_ids": [wid], "seqs": [900]})
    assert none["weeks"] == [] and none["totals"] == {} and none["employees"] == [] and none["missing"] == [900]
    assert none["all"]["production"] == 0 and none["all"]["waste_pct"] is None


def test_an_employee_who_was_not_in_a_week_has_no_cell_and_fewer_days(registered):
    svc, wid, _ = registered
    c = svc.conn()
    m = analytics.matrix(c, {"workbook_ids": [wid], "seqs": [1, 2, 3]})
    girija = next(e["id"] for e in m["employees"] if e["name"] == "Girija")
    assert str(girija) not in m["weeks"][0]["values"] and str(girija) in m["weeks"][1]["values"]      # not in the first week's roster
    t = m["totals"][str(girija)]
    assert t["weeks"] == 2 and t["days"] == 14 and t["avg_pro"] == pytest.approx(t["production"] / 14)


def test_employee_and_date_filters(registered):
    svc, wid, _ = registered
    c = svc.conn()
    jothi = emp_id(c, "jothi")
    m = analytics.matrix(c, {"workbook_ids": [wid], "employee_ids": [jothi], "seqs": [5, 6]})
    assert [e["name"] for e in m["employees"]] == ["Jothi"] and set(m["totals"]) == {str(jothi)}
    assert all(set(w["values"]) == {str(jothi)} for w in m["weeks"])
    assert m["all"]["production"] == pytest.approx(m["totals"][str(jothi)]["production"])
    d = analytics.matrix(c, {"workbook_ids": [wid], "date_from": "2025-11-01", "date_to": "2025-11-30"})
    assert [w["seq"] for w in d["weeks"]] == [1, 2, 3, 4, 5]                     # weeks that overlap November 2025
    both = analytics.matrix(c, {"workbook_ids": [wid], "date_from": "2025-11-01", "date_to": "2025-11-30", "seqs": [3, 4, 20]})
    assert [w["seq"] for w in both["weeks"]] == [3, 4]                           # filters combine with AND


def test_week_numbers_are_counted_per_sheet(registered):
    svc, wid, _ = registered
    svc.add_sheet(wid, "2027", "2027-01-03", "2027-01-09")
    c = svc.conn()
    both = analytics.matrix(c, {"workbook_ids": [wid], "seqs": [1]})
    assert [(w["sheet"], w["seq"]) for w in both["weeks"]] == [("Sheet1", 1), ("2027", 1)] and both["sheets"] == ["Sheet1", "2027"]
    only = analytics.matrix(c, {"workbook_ids": [wid], "seqs": [1], "sheets": ["2027"]})
    assert [(w["sheet"], w["seq"]) for w in only["weeks"]] == [("2027", 1)] and only["missing"] == []
    assert analytics.matrix(c, {"workbook_ids": [wid], "seqs": [2], "sheets": ["2027"]})["missing"] == [2]


def test_api_matrix_endpoint_and_filtered_export_use_the_same_numbers(tmp_path, wb_path):
    app = create_app(tmp_path / "data", start_monitor=False)
    with TestClient(app) as c:
        wid = c.post("/api/workbooks", json={"path": str(wb_path)}).json()["id"]
        flt = {"workbook_ids": [wid], "seqs": [5, 6, 7]}
        m = c.post("/api/matrix", json=flt).json()
        assert [w["seq"] for w in m["weeks"]] == [5, 6, 7] and len(m["employees"]) == 5
        out = c.post("/api/export/filtered", json={"filters": flt, "workbook_id": wid}).json()
    ws = load_workbook(out["path"])["Weeks"]
    rows = [[c.value for c in r] for r in ws.iter_rows()]
    assert rows[0][:6] == ["Weeks", "Leela", "Pechi", "Aseena", "Jothi", "Girija"] and rows[0][-1] == "All employees"
    assert rows[1][0] == "Week 5 (29.11.25 to 5.12.25)" and rows[1][1] == pytest.approx(m["weeks"][0]["values"][str(m["employees"][0]["id"])]["production"])
    labels = [r[0] for r in rows]
    for want in ("TOTAL PRODN", "TOTAL Waste", "TOTAL Wages", "Days (weeks x 7)", "Avg pro (PRODN / Days)", "SUM(TOT PRODN)", "SUM(TOT WASTE)"):
        assert want in labels, want
    days = rows[labels.index("Days (weeks x 7)")]
    assert days[1:6] == [21] * 5
    assert rows[labels.index("SUM(TOT PRODN)")][1] == pytest.approx(m["all"]["production"])


def test_every_filter_the_ui_sends_survives_the_api_model():
    """Guards against a filter being silently dropped between the UI and the query (the sheet filter once was)."""
    from app.main import Filters
    sent = {"workbook_ids": [1], "sheets": ["2027"], "seqs": [1, 2], "date_from": "2026-01-01", "date_to": "2026-12-31", "employee_ids": [3]}
    assert Filters(**sent).model_dump(exclude_none=True) == sent


def test_sheet_filter_works_through_the_api_for_matrix_query_and_exports(tmp_path, wb_path):
    app = create_app(tmp_path / "data", start_monitor=False)
    with TestClient(app) as c:
        wid = c.post("/api/workbooks", json={"path": str(wb_path)}).json()["id"]
        c.post("/api/sheets", json={"workbook_id": wid, "name": "2027", "week_start": "2027-01-03", "week_end": "2027-01-09"})
        c.put("/api/cells", json={"workbook_id": wid, "sheet": "2027", "edits": [{"row": 10, "col": "C", "value": 5}]})
        both = c.post("/api/matrix", json={"workbook_ids": [wid], "seqs": [1]}).json()
        assert [(w["sheet"], w["seq"]) for w in both["weeks"]] == [("Sheet1", 1), ("2027", 1)]
        only = c.post("/api/matrix", json={"workbook_ids": [wid], "seqs": [1], "sheets": ["2027"]}).json()
        assert [(w["sheet"], w["seq"]) for w in only["weeks"]] == [("2027", 1)]
        q = c.post("/api/query", json={"filters": {"workbook_ids": [wid], "sheets": ["2027"], "kinds": ["entry"]}, "limit": 50}).json()
        assert q["rows"] and {r["sheet"] for r in q["rows"]} == {"2027"}
        out = c.post("/api/export/filtered", json={"filters": {"workbook_ids": [wid], "sheets": ["2027"]}, "workbook_id": wid}).json()
    rows = [[x.value for x in r] for r in load_workbook(out["path"])["Weeks"].iter_rows()]
    week_rows = [r for r in rows if r[0] and str(r[0]).startswith("Week ")]
    assert len(week_rows) == 1 and "3.1.27 to 9.1.27" in week_rows[0][0]                       # only the 2027 sheet's week
