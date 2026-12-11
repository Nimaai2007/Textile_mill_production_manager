"""FastAPI app: JSON API + static single-page UI. Runs locally only; no network access is needed."""
import json
import os
import sys
from contextlib import asynccontextmanager
from pathlib import Path

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from . import analytics, config, db
from .service import Service, ServiceError
from .sync import Monitor

STATIC = config.APP_DIR / "static"


class Filters(BaseModel):
    workbook_ids: list[int] | None = None
    sheets: list[str] | None = None
    section_ids: list[int] | None = None
    seqs: list[int] | None = None
    date_from: str | None = None
    date_to: str | None = None
    employee_ids: list[int] | None = None
    kinds: list[str] | None = None
    value_min: float | None = None
    value_max: float | None = None
    row_min: int | None = None
    row_max: int | None = None
    text: str | None = None


class QueryBody(BaseModel):
    filters: Filters = Filters()
    limit: int = 2000
    offset: int = 0


class RegisterBody(BaseModel):
    path: str


class CellBody(BaseModel):
    workbook_id: int
    row: int
    col: str
    value: float | None = None


class EditItem(BaseModel):
    row: int
    col: str
    value: float | None = None
    text: str | None = None


class RateHint(BaseModel):
    section_id: int
    value: float | None = None


class CellsBody(BaseModel):
    workbook_id: int
    edits: list[EditItem] = []
    sheet: str | None = None
    rate: RateHint | None = None


class NewWeekBody(BaseModel):
    workbook_id: int
    week_start: str
    week_end: str
    sheet: str | None = None


class NewSheetBody(BaseModel):
    workbook_id: int
    name: str
    week_start: str
    week_end: str


class RateBody(BaseModel):
    workbook_id: int
    section_id: int
    rate: float
    count: str | None = None


class EmployeeBody(BaseModel):
    workbook_id: int
    section_id: int
    name: str | None = None
    col: str | None = None
    force: bool = False
    all_weeks: bool = True


class AliasBody(BaseModel):
    alias_norm: str
    canonical_norm: str


class ExportBody(BaseModel):
    filters: Filters = Filters()
    workbook_id: int | None = None


class OverrideBody(BaseModel):
    section_id: int
    week_start: str
    week_end: str
    reason: str = ""


def create_app(data_dir=None, start_monitor=True) -> FastAPI:
    svc = Service(data_dir)
    holder = {}

    @asynccontextmanager
    async def lifespan(app):
        svc.reconcile_all("startup")  # Excel wins: re-read every workbook before serving anything
        if start_monitor:
            holder["mon"] = Monitor(svc)
            holder["mon"].start()
        yield
        if "mon" in holder:
            holder["mon"].stop()

    app = FastAPI(title="Textile Mill Production Manager", version=config.APP_VERSION, lifespan=lifespan)
    app.state.service = svc

    @app.exception_handler(ServiceError)
    async def _svc_err(_req: Request, exc: ServiceError):
        return JSONResponse({"detail": str(exc), **exc.extra}, status_code=exc.status)

    @app.exception_handler(Exception)
    async def _unexpected(_req: Request, exc: Exception):
        # Anything unforeseen becomes a readable message in the UI instead of a bare "Internal Server Error".
        return JSONResponse({"detail": f"Unexpected error ({type(exc).__name__}): {exc}"}, status_code=500)

    def q(fn):
        conn = svc.conn()
        try:
            return fn(conn)
        finally:
            conn.close()

    # ---- status & workbooks
    @app.get("/api/status")
    def status():
        return svc.status()

    @app.post("/api/workbooks")
    def add_workbook(b: RegisterBody):
        return {"id": svc.register(b.path.strip().strip('"'))}

    @app.delete("/api/workbooks/{wid}")
    def del_workbook(wid: int):
        svc.remove(wid)
        return {"ok": True}

    @app.post("/api/workbooks/{wid}/refresh")
    def refresh(wid: int):
        return svc.refresh(wid, "manual")

    @app.get("/api/workbooks/{wid}/report")
    def report(wid: int):
        r = q(lambda c: c.execute("SELECT report_json FROM parse_reports WHERE workbook_id=?", (wid,)).fetchone())
        if not r:
            raise HTTPException(404, "No parse report yet.")
        return json.loads(r["report_json"])

    @app.get("/api/workbooks/{wid}/history")
    def history(wid: int):
        def f(c):
            sync = [dict(r) for r in c.execute("SELECT id, at, source, sha256, summary_json FROM sync_history WHERE workbook_id=? ORDER BY id DESC LIMIT 100", (wid,))]
            for s in sync:
                s["summary"] = json.loads(s.pop("summary_json") or "{}")
            edits = [dict(r) for r in c.execute("SELECT * FROM edit_history WHERE workbook_id=? ORDER BY id DESC LIMIT 100", (wid,))]
            return {"sync": sync, "edits": edits}
        return q(f)

    @app.post("/api/week-override")
    def week_override(b: OverrideBody):
        def f(c):
            s = c.execute("SELECT * FROM sections WHERE id=?", (b.section_id,)).fetchone()
            if not s:
                raise ServiceError("Unknown week.", 404)
            with c:
                c.execute("INSERT OR REPLACE INTO week_overrides VALUES(?,?,?,?,?)", (s["workbook_id"], f"{s['sheet']}::{s['label_norm']}", b.week_start, b.week_end, b.reason))
            return s["workbook_id"]
        wid = q(f)
        return svc.refresh(wid, "override")

    # ---- analytics
    @app.post("/api/overview")
    def overview(b: Filters):
        return q(lambda c: analytics.overview(c, b.model_dump()))

    @app.get("/api/weeks")
    def weeks(workbook_id: int, sheet: str | None = None):
        return q(lambda c: analytics.weeks_list(c, workbook_id, sheet))

    @app.get("/api/weeks/{section_id}")
    def week(section_id: int):
        g = q(lambda c: analytics.week_grid(c, section_id))
        if g is None:
            raise HTTPException(404, "Unknown week.")
        return g

    @app.post("/api/query")
    def query(b: QueryBody):
        return q(lambda c: analytics.query_entries(c, b.filters.model_dump(), b.limit, b.offset))

    @app.post("/api/matrix")
    def matrix(b: Filters):
        return q(lambda c: analytics.matrix(c, b.model_dump()))

    @app.post("/api/summary")
    def summary(b: Filters):
        return q(lambda c: analytics.summary(c, b.model_dump()))

    @app.get("/api/employees")
    def employees():
        return q(analytics.employees_list)

    @app.get("/api/employees/{eid}/history")
    def emp_history(eid: int):
        return q(lambda c: analytics.employee_history(c, eid))

    @app.post("/api/aliases/{action}")
    def alias(action: str, b: AliasBody):
        if action not in ("confirm", "reject"):
            raise HTTPException(404)
        def f(c):
            db.set_alias(c, b.alias_norm, b.canonical_norm, "confirmed" if action == "confirm" else "rejected")
        q(f)
        for w in svc.status()["workbooks"]:
            svc.refresh(w["id"], "manual")  # re-resolve employees against the alias decision
        return {"ok": True}

    @app.get("/api/compare")
    def compare(ids: str):
        return q(lambda c: analytics.compare_workbooks(c, [int(x) for x in ids.split(",") if x]))

    # ---- edits
    @app.put("/api/cell")
    def put_cell(b: CellBody):
        return svc.edit_cell(b.workbook_id, b.row, b.col, b.value)

    @app.get("/api/new-week")
    def new_week_suggestion(workbook_id: int, sheet: str | None = None):
        return svc.suggest_week(workbook_id, sheet)

    @app.post("/api/new-week")
    def new_week(b: NewWeekBody):
        return svc.add_week(b.workbook_id, b.week_start, b.week_end, b.sheet)

    @app.get("/api/sheets")
    def sheets(workbook_id: int):
        return svc.sheets(workbook_id)

    @app.get("/api/sheets/suggest")
    def sheet_suggestion(workbook_id: int):
        return svc.suggest_sheet(workbook_id)

    @app.post("/api/sheets")
    def new_sheet(b: NewSheetBody):
        return svc.add_sheet(b.workbook_id, b.name, b.week_start, b.week_end)

    @app.put("/api/week-rate")
    def week_rate(b: RateBody):
        return svc.set_week_rate(b.workbook_id, b.section_id, b.rate, b.count)

    @app.post("/api/week-employee")
    def employee_add(b: EmployeeBody):
        return svc.add_employee(b.workbook_id, b.section_id, b.name, b.force)

    @app.post("/api/week-employee/remove")
    def employee_remove(b: EmployeeBody):
        return svc.remove_employee(b.workbook_id, b.section_id, b.col)

    @app.post("/api/week-employee/rename")
    def employee_rename(b: EmployeeBody):
        return svc.rename_employee(b.workbook_id, b.section_id, b.col, b.name, b.all_weeks)

    @app.put("/api/cells")
    def put_cells(b: CellsBody):
        return svc.edit_cells(b.workbook_id, [e.model_dump() for e in b.edits], b.sheet)

    @app.post("/api/preview")
    def preview(b: CellsBody):
        return {"changes": svc.preview(b.workbook_id, [e.model_dump() for e in b.edits], b.sheet, b.rate.model_dump() if b.rate else None)}

    @app.get("/api/pending")
    def pending():
        return q(lambda c: [dict(r) for r in c.execute("SELECT * FROM pending_edits ORDER BY id")])

    # ---- exports
    @app.post("/api/export/{kind}")
    def export(kind: str, b: ExportBody):
        return svc.export(kind, b.filters.model_dump(), b.workbook_id)

    @app.get("/api/exports")
    def exports():
        return q(lambda c: [dict(r) for r in c.execute("SELECT * FROM export_history ORDER BY id DESC LIMIT 100")])

    @app.get("/api/exports/{eid}/download")
    def download(eid: int):
        r = q(lambda c: c.execute("SELECT path FROM export_history WHERE id=?", (eid,)).fetchone())
        if not r or not Path(r["path"]).is_file():
            raise HTTPException(404, "Export file not found.")
        return FileResponse(r["path"], filename=Path(r["path"]).name)

    # ---- backups & settings
    @app.get("/api/backups")
    def backups(workbook_id: int | None = None):
        def f(c):
            sql, p = "SELECT * FROM backups", []
            if workbook_id:
                sql += " WHERE workbook_id=?"
                p.append(workbook_id)
            return [dict(r) for r in c.execute(sql + " ORDER BY id DESC LIMIT 200", p)]
        return q(f)

    @app.post("/api/backups/create/{wid}")
    def backup_create(wid: int):
        return svc.create_backup(wid)

    @app.post("/api/backups/database")
    def backup_db():
        from . import backup
        return q(lambda c: backup.backup_database(c, svc.backup_dir))

    @app.post("/api/backups/{bid}/restore")
    def backup_restore(bid: int):
        return svc.restore_backup(bid)

    @app.get("/api/settings")
    def get_settings():
        return q(lambda c: {**db.get_settings(c), "data_dir": str(svc.data), "database": str(svc.db_path),
                            "default_export_dir": str(svc.data / "exports"), "version": config.APP_VERSION})

    @app.put("/api/settings")
    def put_settings(values: dict):
        return svc.save_settings(values)

    @app.post("/api/open-folder")
    def open_folder(body: dict):
        target = {"data": svc.data, "exports": svc.data / "exports", "backups": svc.backup_dir}.get(body.get("which"))
        if target is None:
            raise HTTPException(400, "Unknown folder.")
        if sys.platform.startswith("win"):
            os.startfile(str(target))  # noqa: S606 (local desktop app)
            return {"opened": True, "path": str(target)}
        return {"opened": False, "path": str(target)}

    app.mount("/", StaticFiles(directory=STATIC, html=True), name="static")
    return app


def app_factory():
    return create_app()
