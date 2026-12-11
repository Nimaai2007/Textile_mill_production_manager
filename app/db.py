"""SQLite storage. Everything except settings, alias decisions, week overrides and
history can be rebuilt from the workbooks: re-import is a full re-parse in one
transaction, with a diff against the previous snapshot stored in sync_history."""
import hashlib
import json
import sqlite3
from datetime import datetime
from pathlib import Path

from . import parser as P

SCHEMA = """
CREATE TABLE IF NOT EXISTS workbooks(
  id INTEGER PRIMARY KEY, path TEXT UNIQUE, display_name TEXT, sheet_name TEXT,
  sha256 TEXT, size INTEGER, mtime REAL, status TEXT DEFAULT 'connected',
  status_detail TEXT, last_synced_at TEXT, registered_at TEXT);
CREATE TABLE IF NOT EXISTS employees(id INTEGER PRIMARY KEY, norm TEXT UNIQUE, display_name TEXT);
CREATE TABLE IF NOT EXISTS employee_aliases(
  alias_norm TEXT, canonical_norm TEXT, status TEXT, PRIMARY KEY(alias_norm, canonical_norm));
CREATE TABLE IF NOT EXISTS sections(
  id INTEGER PRIMARY KEY, workbook_id INT, seq INT, label_raw TEXT, label_norm TEXT,
  week_start TEXT, week_end TEXT, parsed_start TEXT, parsed_end TEXT,
  date_status TEXT, date_note TEXT, label_row INT, header_row INT, first_row INT, last_row INT,
  sheet TEXT, count_text TEXT, rate_cell TEXT, rate_value REAL, rate_linked INT DEFAULT 0, rate_embedded REAL, wages_row INT);
CREATE TABLE IF NOT EXISTS section_columns(
  id INTEGER PRIMARY KEY, section_id INT, col TEXT, header_raw TEXT, employee_id INT);
CREATE TABLE IF NOT EXISTS section_rows(
  section_id INT, row INT, kind TEXT, label_raw TEXT, entry_index INT, entry_date TEXT);
CREATE TABLE IF NOT EXISTS cells(
  id INTEGER PRIMARY KEY, workbook_id INT, section_id INT, sheet TEXT, row INT, col TEXT,
  kind TEXT, row_label TEXT, employee_id INT, value_num REAL, value_text TEXT, formula TEXT,
  cached_error TEXT, entry_date TEXT, entry_index INT, UNIQUE(workbook_id, sheet, row, col));
CREATE INDEX IF NOT EXISTS ix_cells_sec ON cells(section_id, kind);
CREATE INDEX IF NOT EXISTS ix_cells_emp ON cells(employee_id, kind);
CREATE TABLE IF NOT EXISTS week_overrides(
  workbook_id INT, label_norm TEXT, week_start TEXT, week_end TEXT, reason TEXT,
  PRIMARY KEY(workbook_id, label_norm));
CREATE TABLE IF NOT EXISTS parse_reports(workbook_id INTEGER PRIMARY KEY, at TEXT, report_json TEXT);
CREATE TABLE IF NOT EXISTS sync_history(
  id INTEGER PRIMARY KEY, workbook_id INT, at TEXT, source TEXT, sha256 TEXT, summary_json TEXT);
CREATE TABLE IF NOT EXISTS edit_history(
  id INTEGER PRIMARY KEY, workbook_id INT, at TEXT, cell TEXT, old_value TEXT, new_value TEXT,
  status TEXT, detail TEXT, backup_id INT);
CREATE TABLE IF NOT EXISTS pending_edits(
  id INTEGER PRIMARY KEY, workbook_id INT, row INT, col TEXT, value REAL, base_sha TEXT, created_at TEXT, text TEXT, sheet TEXT);
CREATE TABLE IF NOT EXISTS backups(
  id INTEGER PRIMARY KEY, workbook_id INT, at TEXT, path TEXT, sha256 TEXT, size INT,
  reason TEXT, kind TEXT DEFAULT 'workbook');
CREATE TABLE IF NOT EXISTS export_history(
  id INTEGER PRIMARY KEY, at TEXT, kind TEXT, path TEXT, workbook_id INT, filters_json TEXT);
CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT);
"""

DEFAULT_SETTINGS = {
    "sync_interval_sec": 5,
    "backup_keep": 30,
    "month_rule": "week_start",
    "export_dir": "",
}


def now():
    return datetime.now().isoformat(timespec="seconds")


def _migrate(conn):
    """Upgrade databases created by earlier versions."""
    cols = {r["name"] for r in conn.execute("PRAGMA table_info(pending_edits)")}
    if "text" not in cols:
        conn.execute("ALTER TABLE pending_edits ADD COLUMN text TEXT")
    if "sheet" not in cols:
        conn.execute("ALTER TABLE pending_edits ADD COLUMN sheet TEXT")
    cols = {r["name"] for r in conn.execute("PRAGMA table_info(workbooks)")}
    if "parser_version" not in cols:
        conn.execute("ALTER TABLE workbooks ADD COLUMN parser_version INTEGER DEFAULT 1")
    cols = {r["name"] for r in conn.execute("PRAGMA table_info(sections)")}
    for name, decl in (("sheet", "TEXT"), ("count_text", "TEXT"), ("rate_cell", "TEXT"), ("rate_value", "REAL"),
                       ("rate_linked", "INT DEFAULT 0"), ("rate_embedded", "REAL"), ("wages_row", "INT")):
        if name not in cols:
            conn.execute(f"ALTER TABLE sections ADD COLUMN {name} {decl}")
    conn.commit()


def connect(db_path) -> sqlite3.Connection:
    conn = sqlite3.connect(str(db_path), timeout=30)
    conn.row_factory = sqlite3.Row
    conn.executescript(SCHEMA)
    _migrate(conn)
    return conn


def get_settings(conn):
    out = dict(DEFAULT_SETTINGS)
    for r in conn.execute("SELECT key, value FROM settings"):
        out[r["key"]] = json.loads(r["value"])
    return out


def set_settings(conn, values: dict):
    with conn:
        for k, v in values.items():
            if k in DEFAULT_SETTINGS:
                conn.execute("INSERT OR REPLACE INTO settings VALUES(?,?)", (k, json.dumps(v)))
    return get_settings(conn)


def file_sha256(path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


# ---------------------------------------------------------------- workbooks
def register_workbook(conn, path) -> int:
    p = Path(path).expanduser().resolve()
    if not p.is_file():
        raise FileNotFoundError(f"File not found: {p}")
    if p.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Only .xlsx and .xlsm workbooks are supported.")
    row = conn.execute("SELECT id FROM workbooks WHERE path=?", (str(p),)).fetchone()
    if row:
        return row["id"]
    with conn:
        cur = conn.execute(
            "INSERT INTO workbooks(path, display_name, registered_at, status) VALUES(?,?,?, 'syncing')",
            (str(p), p.stem, now()))
    wid = cur.lastrowid
    import_workbook(conn, wid, source="register", force=True)
    return wid


def remove_workbook(conn, wid):
    """Removes the registration and its imported data. Never touches the Excel file."""
    with conn:
        _wipe(conn, wid)
        conn.execute("DELETE FROM parse_reports WHERE workbook_id=?", (wid,))
        conn.execute("DELETE FROM pending_edits WHERE workbook_id=?", (wid,))
        conn.execute("DELETE FROM workbooks WHERE id=?", (wid,))


def _wipe(conn, wid):
    conn.execute("DELETE FROM section_columns WHERE section_id IN (SELECT id FROM sections WHERE workbook_id=?)", (wid,))
    conn.execute("DELETE FROM section_rows WHERE section_id IN (SELECT id FROM sections WHERE workbook_id=?)", (wid,))
    conn.execute("DELETE FROM cells WHERE workbook_id=?", (wid,))
    conn.execute("DELETE FROM sections WHERE workbook_id=?", (wid,))


def set_status(conn, wid, status, detail=""):
    with conn:
        conn.execute("UPDATE workbooks SET status=?, status_detail=? WHERE id=?", (status, detail, wid))


# ------------------------------------------------------------------ aliases
def _alias_map(conn):
    return {r["alias_norm"]: r["canonical_norm"]
            for r in conn.execute("SELECT * FROM employee_aliases WHERE status='confirmed'")}


def set_alias(conn, alias_norm, canonical_norm, status):
    if status not in ("confirmed", "rejected", "suggested"):
        raise ValueError("bad status")
    with conn:
        conn.execute("INSERT OR REPLACE INTO employee_aliases VALUES(?,?,?)", (alias_norm, canonical_norm, status))


# ------------------------------------------------------------------- import
def import_workbook(conn, wid, source="manual", force=False) -> dict:
    wb = conn.execute("SELECT * FROM workbooks WHERE id=?", (wid,)).fetchone()
    if wb is None:
        raise KeyError("unknown workbook")
    path = Path(wb["path"])
    try:
        sha = file_sha256(path)
        has_data = conn.execute("SELECT 1 FROM sections WHERE workbook_id=? LIMIT 1", (wid,)).fetchone()
        if not force and has_data and wb["sha256"] == sha and (wb["parser_version"] or 1) == P.PARSER_VERSION:
            return {"changed": False, "sha256": sha}
        result = P.parse_workbook(path)
    except Exception as exc:  # keep the previous snapshot; record the failure
        set_status(conn, wid, "error", f"{type(exc).__name__}: {exc}")
        with conn:
            conn.execute("INSERT INTO sync_history(workbook_id, at, source, sha256, summary_json) VALUES(?,?,?,?,?)",
                         (wid, now(), source, None, json.dumps({"error": str(exc)})))
        raise

    st = path.stat()
    prev = {(r["sheet"], r["row"], r["col"]): (r["value_num"], r["value_text"], r["formula"])
            for r in conn.execute("SELECT sheet, row, col, value_num, value_text, formula FROM cells WHERE workbook_id=?", (wid,))}
    prev_sections = conn.execute("SELECT COUNT(*) FROM sections WHERE workbook_id=?", (wid,)).fetchone()[0]
    aliases = _alias_map(conn)
    overrides = {r["label_norm"]: r for r in conn.execute("SELECT * FROM week_overrides WHERE workbook_id=?", (wid,))}
    canon = lambda n: aliases.get(n, n)

    # best display name per canonical employee
    raw_counts = {}
    for n, info in result.report["employees"].items():
        c = canon(n)
        for raw, cnt in info["raw"].items():
            raw_counts.setdefault(c, {})
            raw_counts[c][raw] = raw_counts[c].get(raw, 0) + cnt

    with conn:
        _wipe(conn, wid)
        emp_ids = {}

        def emp_id(norm):
            c = canon(norm)
            if c not in emp_ids:
                disp = max(raw_counts[c].items(), key=lambda kv: (kv[1], kv[0]))[0]
                disp = disp[:1].upper() + disp[1:]
                conn.execute("INSERT OR IGNORE INTO employees(norm, display_name) VALUES(?,?)", (c, disp))
                conn.execute("UPDATE employees SET display_name=? WHERE norm=?", (disp, c))
                emp_ids[c] = conn.execute("SELECT id FROM employees WHERE norm=?", (c,)).fetchone()["id"]
            return emp_ids[c]

        new = {}
        for sec in result.sections:
            label_norm = " ".join(sec.label_raw.split()).casefold()
            ov = overrides.get(f"{sec.sheet}::{label_norm}") or (overrides.get(label_norm) if sec.sheet == result.sheet_name else None)
            ws_, we_ = (ov["week_start"], ov["week_end"]) if ov else (sec.parsed_start, sec.parsed_end)
            sid = conn.execute(
                "INSERT INTO sections(workbook_id, seq, label_raw, label_norm, week_start, week_end, parsed_start,"
                " parsed_end, date_status, date_note, label_row, header_row, first_row, last_row,"
                " sheet, count_text, rate_cell, rate_value, rate_linked, rate_embedded, wages_row)"
                " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (wid, sec.seq, sec.label_raw.strip(), label_norm, ws_, we_, sec.parsed_start, sec.parsed_end,
                 "override" if ov else sec.date_status, sec.date_note, sec.label_row, sec.header_row,
                 sec.first_row, sec.last_row, sec.sheet, sec.count_text, sec.rate_cell, sec.rate_value,
                 1 if sec.rate_linked else 0, sec.rate_embedded, sec.wages_row)).lastrowid
            for col, raw, n in sec.columns:
                conn.execute("INSERT INTO section_columns(section_id, col, header_raw, employee_id) VALUES(?,?,?,?)",
                             (sid, col, raw, emp_id(n)))
            for r, kind, label, idx, edate in sec.rows:
                conn.execute("INSERT INTO section_rows VALUES(?,?,?,?,?,?)", (sid, r, kind, label, idx, edate))
            for c in sec.cells:
                eid = emp_id(c.employee_norm) if c.employee_norm else None
                conn.execute(
                    "INSERT OR REPLACE INTO cells(workbook_id, section_id, sheet, row, col, kind, row_label, employee_id,"
                    " value_num, value_text, formula, cached_error, entry_date, entry_index)"
                    " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (wid, sid, sec.sheet, c.row, c.col, c.kind, c.row_label, eid, c.value_num,
                     c.value_text, c.formula, c.cached_error, c.entry_date, c.entry_index))
                new[(sec.sheet, c.row, c.col)] = (c.value_num, c.value_text, c.formula)

        # employee alias suggestions (never auto-merged)
        for s in result.report["alias_suggestions"]:
            conn.execute("INSERT OR IGNORE INTO employee_aliases VALUES(?,?, 'suggested')",
                         (s["alias_norm"], s["canonical_norm"]))

        # diff against the previous snapshot
        def meaningful(v):
            return v[0] is not None or v[1] is not None or v[2] is not None
        changed = [(k, prev[k], new[k]) for k in new if k in prev and prev[k] != new[k]]
        added = [k for k in new if k not in prev and meaningful(new[k])]
        removed = [k for k in prev if k not in new and meaningful(prev[k])]
        summary = {
            "sections_before": prev_sections, "sections_after": len(result.sections),
            "cells_changed": len(changed), "cells_added": len(added), "cells_removed": len(removed),
            "sample": [{"sheet": k[0], "row": k[1], "col": k[2], "old": o[0] if o[0] is not None else o[1],
                        "new": n[0] if n[0] is not None else n[1]} for k, o, n in changed[:40]],
            "warnings": len(result.report["warnings"]),
        }
        status = "warning" if result.report["warnings"] else "updated"
        conn.execute(
            "UPDATE workbooks SET sheet_name=?, sha256=?, size=?, mtime=?, status=?, status_detail=?, last_synced_at=?, parser_version=? WHERE id=?",
            (result.sheet_name, sha, st.st_size, st.st_mtime, status,
             f"{len(result.report['warnings'])} parse warning(s)" if result.report["warnings"] else "", now(), P.PARSER_VERSION, wid))
        conn.execute("INSERT OR REPLACE INTO parse_reports VALUES(?,?,?)", (wid, now(), json.dumps(result.report, default=str)))
        conn.execute("INSERT INTO sync_history(workbook_id, at, source, sha256, summary_json) VALUES(?,?,?,?,?)",
                     (wid, now(), source, sha, json.dumps(summary)))
    return {"changed": True, "sha256": sha, **summary}
