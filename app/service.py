"""Application service: one place that coordinates the database, workbook files, backups and edits."""
import json
import os
import threading
from pathlib import Path

from . import analytics, backup, config, db, exporter, writer


class ServiceError(Exception):
    def __init__(self, message, status=400, extra=None):
        super().__init__(message)
        self.status = status
        self.extra = extra or {}


class Service:
    def __init__(self, data_dir=None):
        self.data = Path(data_dir) if data_dir else config.data_dir()
        for sub in ("database", "backups", "exports"):
            (self.data / sub).mkdir(parents=True, exist_ok=True)
        self.db_path = self.data / "database" / "tmm.sqlite"
        self.backup_dir = self.data / "backups"
        self.lock = threading.RLock()  # serialises imports, edits and restores
        self._eval_cache = {}
        self.conn().close()

    def conn(self):
        return db.connect(self.db_path)

    def resolve_export_dir(self, raw):
        """The export folder, created if needed. Raises a clear ServiceError (never a crash) if it cannot be used."""
        raw = (raw or "").strip().strip('"')
        p = Path(raw).expanduser() if raw else self.data / "exports"
        if p.exists() and not p.is_dir():
            raise ServiceError(f"The export folder is set to a file, not a folder: {p}. Open Settings & Backups and clear the "
                               f"'Export folder' box (or enter a folder such as C:\\Users\\you\\Documents\\Exports).", 400)
        try:
            p.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise ServiceError(f"The export folder cannot be used ({p}): {exc.strerror or exc}. "
                               f"Choose another folder in Settings & Backups.", 400)
        return p

    def export_dir(self, conn):
        return self.resolve_export_dir(db.get_settings(conn).get("export_dir"))

    def save_settings(self, values):
        clean = {}
        if "export_dir" in values:
            raw = str(values["export_dir"] or "").strip().strip('"')
            if raw:
                self.resolve_export_dir(raw)      # rejects files and unusable paths before saving
            clean["export_dir"] = raw
        for key, lo, hi in (("sync_interval_sec", 1, 600), ("backup_keep", 1, 1000)):
            if key in values:
                try:
                    v = int(values[key])
                except (TypeError, ValueError):
                    raise ServiceError(f"{key} must be a whole number.", 400)
                if not lo <= v <= hi:
                    raise ServiceError(f"{key} must be between {lo} and {hi}.", 400)
                clean[key] = v
        if "month_rule" in values:
            clean["month_rule"] = values["month_rule"]
        conn = self.conn()
        try:
            return db.set_settings(conn, clean)
        finally:
            conn.close()

    # ---------------------------------------------------------- workbooks
    def register(self, path):
        with self.lock:
            conn = self.conn()
            try:
                return db.register_workbook(conn, path)
            except (FileNotFoundError, ValueError) as exc:
                raise ServiceError(str(exc), 400)
            except Exception as exc:
                raise ServiceError(f"Could not read this workbook: {exc}", 422)
            finally:
                conn.close()

    def remove(self, wid):
        with self.lock:
            conn = self.conn()
            try:
                db.remove_workbook(conn, wid)  # registration only; the Excel file is never touched
            finally:
                conn.close()

    def refresh(self, wid, source="manual"):
        with self.lock:
            conn = self.conn()
            try:
                return db.import_workbook(conn, wid, source=source, force=(source == "manual"))
            except KeyError:
                raise ServiceError("Unknown workbook.", 404)
            except Exception as exc:
                raise ServiceError(f"Could not read this workbook: {exc}", 422)
            finally:
                conn.close()

    def reconcile_all(self, source="startup"):
        """Re-check every registered workbook against its file. Excel always wins."""
        out = []
        with self.lock:
            conn = self.conn()
            try:
                for w in conn.execute("SELECT * FROM workbooks").fetchall():
                    p = Path(w["path"])
                    if not p.exists():
                        db.set_status(conn, w["id"], "error", "File not found. Registration kept; data from the last import is shown.")
                        continue
                    try:
                        out.append({"id": w["id"], **db.import_workbook(conn, w["id"], source=source)})
                    except Exception:
                        pass  # status already recorded by import_workbook
            finally:
                conn.close()
        return out

    def status(self):
        conn = self.conn()
        try:
            rows = []
            for w in conn.execute("SELECT * FROM workbooks ORDER BY id").fetchall():
                p = Path(w["path"])
                lock_file = p.with_name("~$" + p.name)
                pend = conn.execute("SELECT COUNT(*) FROM pending_edits WHERE workbook_id=?", (w["id"],)).fetchone()[0]
                d = dict(w)
                d["excel_open"] = lock_file.exists()
                d["pending_edits"] = pend
                if pend and d["status"] not in ("error",):
                    d["status"] = "pending"
                    d["status_detail"] = f"{pend} edit(s) waiting for Excel to release the file"
                rows.append(d)
            return {"version": config.APP_VERSION, "workbooks": rows}
        finally:
            conn.close()

    # ------------------------------------------------------------- helpers
    def _workbook(self, conn, wid):
        w = conn.execute("SELECT * FROM workbooks WHERE id=?", (wid,)).fetchone()
        if w is None:
            raise ServiceError("Unknown workbook.", 404)
        if w["status"] == "error":
            raise ServiceError("This workbook failed validation and is read-only until it can be read again.", 409)
        return w

    def _sheet(self, conn, w, sheet):
        """The sheet an operation applies to (default: the workbook's first sheet with weeks)."""
        if not sheet or sheet == w["sheet_name"]:
            return w["sheet_name"]
        if not conn.execute("SELECT 1 FROM sections WHERE workbook_id=? AND sheet=? LIMIT 1", (w["id"], sheet)).fetchone():
            raise ServiceError(f"This workbook has no sheet named '{sheet}'.", 404)
        return sheet

    def _section(self, conn, wid, section_id):
        s = conn.execute("SELECT * FROM sections WHERE id=? AND workbook_id=?", (section_id, wid)).fetchone()
        if s is None:
            raise ServiceError("That week was not found.", 404)
        return s

    def _mutate(self, wid, what, runner, then):
        """Run one structural write under the lock with the standard safety handling.
        runner(workbook_row, backup_cb, discard_cb) performs the write; then(conn, info) builds the result."""
        with self.lock:
            conn = self.conn()
            try:
                w = self._workbook(conn, wid)
                if conn.execute("SELECT 1 FROM pending_edits WHERE workbook_id=?", (wid,)).fetchone():
                    raise ServiceError("Some edits are still waiting for Excel to release the file. Wait until they are written first.", 409)
                keep = db.get_settings(conn)["backup_keep"]
                try:
                    info = runner(w, lambda: backup.create_backup(conn, wid, self.backup_dir, f"before {what}", keep),
                                  lambda rec: backup.discard_backup(conn, rec))
                except writer.StaleWorkbook:
                    try:
                        db.import_workbook(conn, wid, source="external", force=True)
                    except Exception:
                        pass
                    raise ServiceError("The workbook was changed in Excel, so the data was refreshed and nothing was changed. Try again.", 409)
                except writer.WorkbookLocked:
                    raise ServiceError(f"Excel has this workbook open, so this cannot be done right now ({what}). "
                                       "Save and close it in Excel (or wait a moment), then try again.", 409)
                except (writer.ReadOnlyWorkbook, writer.UnsupportedEdit) as exc:
                    raise ServiceError(str(exc), 409)
                except writer.WriterError as exc:
                    raise ServiceError(str(exc), 500)
                db.import_workbook(conn, wid, source="self", force=True)
                return then(conn, info)
            finally:
                conn.close()

    # ------------------------------------------------------------- edits
    def _validate_edits(self, conn, wid, sheet, edits):
        """Check every requested change against the imported structure. Returns writer edits."""
        from datetime import date
        from .parser import DATE_RE, load_profile
        label_col = load_profile()["label_col"].upper()
        out, seen = [], {}
        for e in edits:
            row, col = int(e["row"]), str(e["col"]).upper()
            info = conn.execute(
                "SELECT sr.kind, sr.label_raw, sr.section_id FROM section_rows sr JOIN sections s ON s.id=sr.section_id "
                "WHERE s.workbook_id=? AND s.sheet=? AND sr.row=?", (wid, sheet, row)).fetchone()
            if info is None:
                raise ServiceError(f"Row {row} is not part of the imported workbook.", 404)
            coord = f"{col}{row}"
            if e.get("text") is not None:
                text = str(e["text"]).strip()
                m = DATE_RE.match(text)
                try:
                    date(int(m.group(3)) + (2000 if int(m.group(3)) < 100 else 0), int(m.group(2)), int(m.group(1)))
                except (AttributeError, ValueError):
                    raise ServiceError("Enter the date as day.month.year, for example 21.11.26.", 400)
                if col != label_col or info["kind"] != "entry":
                    raise ServiceError("A date can only be added to an entry row's label cell.", 409)
                if info["label_raw"]:
                    raise ServiceError(f"Row {row} already has a label ({info['label_raw']}); it is not overwritten.", 409)
                out.append({"coord": coord, "text": text})
            else:
                value = e.get("value")
                if info["kind"] not in config.INPUT_KINDS:
                    raise ServiceError("Only input cells can be edited here (not formulas, totals or notes).", 409)
                if not conn.execute("SELECT 1 FROM section_columns WHERE section_id=? AND col=?", (info["section_id"], col)).fetchone():
                    raise ServiceError(f"{coord} is not an employee column of this week.", 409)
                cur = conn.execute("SELECT formula FROM cells WHERE workbook_id=? AND sheet=? AND row=? AND col=?", (wid, sheet, row, col)).fetchone()
                if cur is not None and cur["formula"]:
                    raise ServiceError("Only input cells can be edited here (not formulas, totals or notes).", 409)
                if value is not None and (not isinstance(value, (int, float)) or isinstance(value, bool)):
                    raise ServiceError("Enter a number.", 400)
                if value is not None and not (-1e9 < value < 1e9):
                    raise ServiceError("Value is out of range.", 400)
                out.append({"coord": coord, "value": value})
            seen[coord] = len(out) - 1
        return [out[i] for i in sorted(seen.values())]  # last edit per cell wins

    def edit_cell(self, wid, row, col, value, sheet=None):
        return self.edit_cells(wid, [{"row": row, "col": col, "value": value}], sheet)

    def edit_cells(self, wid, edits, sheet=None):
        """Write a batch of input-cell changes into the workbook as ONE verified, backed-up operation."""
        if not edits:
            raise ServiceError("Nothing to save.", 400)
        if len(edits) > 500:
            raise ServiceError("Too many changes at once (limit 500).", 400)
        with self.lock:
            conn = self.conn()
            try:
                w = self._workbook(conn, wid)
                sheet = self._sheet(conn, w, sheet)
                tag = "" if sheet == w["sheet_name"] else f"{sheet}!"
                wedits = self._validate_edits(conn, wid, sheet, edits)
                label = wedits[0]["coord"] if len(wedits) == 1 else f"{len(wedits)} cells"
                keep = db.get_settings(conn)["backup_keep"]
                try:
                    info = writer.edit_cells(
                        w["path"], sheet, wedits, w["sha256"],
                        backup_cb=lambda: backup.create_backup(conn, wid, self.backup_dir, f"before edit {label}", keep),
                        discard_backup_cb=lambda rec: backup.discard_backup(conn, rec))
                except writer.StaleWorkbook:
                    for e in wedits:
                        self._history(conn, wid, tag + e["coord"], None, e.get("value", e.get("text")), "discarded", "Workbook changed in Excel first")
                    try:
                        db.import_workbook(conn, wid, source="external", force=True)
                    except Exception:
                        pass
                    raise ServiceError("The workbook was changed in Excel, so your edit was discarded and the data was refreshed. "
                                       "Check the new values and repeat the edit if it is still needed.", 409)
                except writer.WorkbookLocked:
                    with conn:
                        for e in wedits:
                            col, row = e["coord"].rstrip("0123456789"), int(e["coord"].lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
                            conn.execute("INSERT INTO pending_edits(workbook_id, row, col, value, text, base_sha, created_at, sheet) VALUES(?,?,?,?,?,?,?,?)",
                                         (wid, row, col, e.get("value"), e.get("text"), w["sha256"], db.now(), sheet))
                    for e in wedits:
                        self._history(conn, wid, tag + e["coord"], None, e.get("value", e.get("text")), "queued", "Workbook open in Excel")
                    return {"queued": True, "message": "Excel has this workbook open. The changes are queued and will be written as soon as the file can be saved."}
                except (writer.ReadOnlyWorkbook, writer.UnsupportedEdit) as exc:
                    raise ServiceError(str(exc), 409)
                except writer.WriterError as exc:
                    for e in wedits:
                        self._history(conn, wid, tag + e["coord"], None, e.get("value", e.get("text")), "failed", str(exc))
                    raise ServiceError(str(exc), 500)
                db.import_workbook(conn, wid, source="self", force=True)
                ok = True
                for e in wedits:
                    if "value" not in e:
                        continue
                    row, col = int(e["coord"].lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ")), e["coord"].rstrip("0123456789")
                    again = conn.execute("SELECT value_num FROM cells WHERE workbook_id=? AND sheet=? AND row=? AND col=?", (wid, sheet, row, col)).fetchone()
                    have = again["value_num"] if again else None
                    ok = ok and ((have is None and e["value"] is None) or (have is not None and e["value"] is not None and abs(have - e["value"]) < 1e-9))
                bid = (info.get("backup") or {}).get("id")
                for e in wedits:
                    self._history(conn, wid, tag + e["coord"], info["old_values"].get(e["coord"]), e.get("value", e.get("text")),
                                  "applied" if ok else "applied-unverified", f"{info['dependents_updated']} dependent value(s) refreshed", bid)
                return {"queued": False, "applied": True, "verified": ok, "cells_written": info["cells_written"],
                        "cells_created": info["cells_created"], "dependents_updated": info["dependents_updated"]}
            finally:
                conn.close()

    # ----------------------------------------------------- count & rate per week
    def set_week_rate(self, wid, section_id, rate, count=None):
        """Give the week an editable Count and Rate (linking its wages formulas to the rate cell) and set them."""
        from . import structure
        with self.lock:
            conn = self.conn()
            try:
                self._workbook(conn, wid)
                sec = self._section(conn, wid, section_id)
            finally:
                conn.close()
        def run(w, bcb, dcb):
            return structure.set_week_rate(w["path"], sec["sheet"], sec["label_row"], count, rate, w["sha256"], bcb, dcb)
        def then(conn, info):
            self._history(conn, wid, f"{sec['sheet']}!rate (week {sec['seq']})", None, rate, "rate set",
                          f"count {count!r}; {'linked wages to the rate cell' if info.get('linked_now') else 'rate cell updated'}; {info.get('cells_refreshed', 0)} value(s) refreshed",
                          (info.get("backup") or {}).get("id"))
            return {"ok": True, "linked_now": bool(info.get("linked_now"))}
        return self._mutate(wid, f"changing the rate of week {sec['seq']}", run, then)

    # ------------------------------------------------------------- employees
    def _similar(self, conn, wid, name):
        """Names that look like `name` (typo-level differences) but are not exactly the same person."""
        from .parser import levenshtein, norm_name
        n = norm_name(name)
        known = {}
        for r in conn.execute("SELECT DISTINCT sc.header_raw, e.norm FROM section_columns sc JOIN sections s ON s.id=sc.section_id "
                              "JOIN employees e ON e.id=sc.employee_id WHERE s.workbook_id=?", (wid,)):
            known.setdefault(r["norm"], r["header_raw"])
        if n in known:        # exactly a name already used in this workbook: it is that person, nothing to ask
            return []
        out = []
        for norm, raw in known.items():
            if (norm[:1] == n[:1] and levenshtein(norm, n) <= 2) or (len(n) >= 3 and (n in norm or norm in n)):
                out.append(raw[:1].upper() + raw[1:])
        return sorted(set(out))

    def add_employee(self, wid, section_id, name, force=False):
        from . import structure
        from .parser import norm_name
        name = " ".join(str(name or "").split())
        with self.lock:
            conn = self.conn()
            try:
                self._workbook(conn, wid)
                sec = self._section(conn, wid, section_id)
                here = [r["header_raw"] for r in conn.execute("SELECT header_raw FROM section_columns WHERE section_id=?", (section_id,))]
                if norm_name(name) in {norm_name(h) for h in here}:
                    raise ServiceError(f"{name} is already in this week.", 409)
                if name and not force:
                    sim = self._similar(conn, wid, name)
                    if sim:
                        raise ServiceError(f"'{name}' looks very similar to {', '.join(sim)}. Is it the same person?", 409,
                                           {"code": "similar", "similar": sim})
            finally:
                conn.close()
        def run(w, bcb, dcb):
            return structure.roster_change(w["path"], sec["sheet"], sec["label_row"], "add", name, None, w["sha256"], bcb, dcb)
        def then(conn, info):
            self._history(conn, wid, f"{sec['sheet']}!week {sec['seq']}", None, name, "employee added", "new column with the week's formulas and formatting",
                          (info.get("backup") or {}).get("id"))
            return {"ok": True}
        return self._mutate(wid, f"adding {name} to week {sec['seq']}", run, then)

    def remove_employee(self, wid, section_id, col):
        from . import structure
        with self.lock:
            conn = self.conn()
            try:
                self._workbook(conn, wid)
                sec = self._section(conn, wid, section_id)
                row = conn.execute("SELECT header_raw FROM section_columns WHERE section_id=? AND col=?", (section_id, str(col).upper())).fetchone()
                if row is None:
                    raise ServiceError("That column is not an employee of this week.", 404)
                who = row["header_raw"]
            finally:
                conn.close()
        def run(w, bcb, dcb):
            return structure.roster_change(w["path"], sec["sheet"], sec["label_row"], "remove", None, str(col).upper(), w["sha256"], bcb, dcb)
        def then(conn, info):
            self._history(conn, wid, f"{sec['sheet']}!week {sec['seq']}", who, None, "employee removed", "column removed from this week only",
                          (info.get("backup") or {}).get("id"))
            return {"ok": True}
        return self._mutate(wid, f"removing {who} from week {sec['seq']}", run, then)

    def rename_employee(self, wid, section_id, col, new_name, all_weeks=True):
        """Rename an employee's header cell: in this week only, or in every week of the workbook that uses the old name."""
        from .parser import norm_name
        new_name = " ".join(str(new_name or "").split())
        if not new_name or len(new_name) > 30 or any(ch in new_name for ch in '<>&"') or any(ord(ch) < 32 for ch in new_name):
            raise ServiceError("Enter a name of up to 30 characters.", 400)
        with self.lock:
            conn = self.conn()
            try:
                w = self._workbook(conn, wid)
                sec = self._section(conn, wid, section_id)
                col = str(col).upper()
                cur = conn.execute("SELECT header_raw FROM section_columns WHERE section_id=? AND col=?", (section_id, col)).fetchone()
                if cur is None:
                    raise ServiceError("That column is not an employee of this week.", 404)
                old = cur["header_raw"]
                others = {norm_name(r["header_raw"]) for r in conn.execute("SELECT header_raw FROM section_columns WHERE section_id=? AND col!=?", (section_id, col))}
                if norm_name(new_name) in others:
                    raise ServiceError(f"{new_name} is already in this week.", 409)
                if new_name == old:
                    return {"ok": True, "changed": 0}
                if all_weeks:
                    targets = [(r["sheet"], f"{r['col']}{r['header_row']}") for r in conn.execute(
                        "SELECT s.sheet, sc.col, s.header_row FROM section_columns sc JOIN sections s ON s.id=sc.section_id WHERE s.workbook_id=?", (wid,))
                        if True]
                    heads = {(r["sheet"], f"{r['col']}{r['header_row']}"): r["header_raw"] for r in conn.execute(
                        "SELECT s.sheet, sc.col, s.header_row, sc.header_raw FROM section_columns sc JOIN sections s ON s.id=sc.section_id WHERE s.workbook_id=?", (wid,))}
                    targets = [k for k, h in heads.items() if norm_name(h) == norm_name(old)]
                else:
                    targets = [(sec["sheet"], f"{col}{sec['header_row']}")]
                by_sheet = {}
                for sh, coord in targets:
                    by_sheet.setdefault(sh, []).append({"coord": coord, "text": new_name})
                keep = db.get_settings(conn)["backup_keep"]
                changed = 0
                for sh, edits in by_sheet.items():
                    w = conn.execute("SELECT * FROM workbooks WHERE id=?", (wid,)).fetchone()   # fresh hash after each write
                    try:
                        info = writer.edit_cells(w["path"], sh, edits, w["sha256"],
                                                 backup_cb=lambda: backup.create_backup(conn, wid, self.backup_dir, f"before renaming {old}", keep),
                                                 discard_backup_cb=lambda rec: backup.discard_backup(conn, rec))
                    except writer.StaleWorkbook:
                        try:
                            db.import_workbook(conn, wid, source="external", force=True)
                        except Exception:
                            pass
                        raise ServiceError("The workbook was changed in Excel, so the data was refreshed and nothing was renamed. Try again.", 409)
                    except writer.WorkbookLocked:
                        raise ServiceError("Excel has this workbook open, so the rename cannot be written right now. Save and close it in Excel, then try again.", 409)
                    except (writer.ReadOnlyWorkbook, writer.UnsupportedEdit) as exc:
                        raise ServiceError(str(exc), 409)
                    except writer.WriterError as exc:
                        raise ServiceError(str(exc), 500)
                    db.import_workbook(conn, wid, source="self", force=True)
                    changed += len(edits)
                    self._history(conn, wid, f"{sh}!header", old, new_name, "employee renamed", f"{len(edits)} header cell(s)",
                                  (info.get("backup") or {}).get("id"))
                return {"ok": True, "changed": changed}
            finally:
                conn.close()

    # ------------------------------------------------------------ new week / new sheet
    def suggest_week(self, wid, sheet=None):
        """Defaults for the 'Add Entry' dialog: the 7 days after the latest week of the sheet."""
        from datetime import date, timedelta
        conn = self.conn()
        try:
            w = conn.execute("SELECT * FROM workbooks WHERE id=?", (wid,)).fetchone()
            if w is None:
                raise ServiceError("Unknown workbook.", 404)
            sheet = self._sheet(conn, w, sheet)
            last = conn.execute("SELECT * FROM sections WHERE workbook_id=? AND sheet=? ORDER BY seq DESC LIMIT 1", (wid, sheet)).fetchone()
            if last is None:
                raise ServiceError("This workbook has no weekly sections to copy the layout from.", 409)
            filled = conn.execute("SELECT COUNT(*) FROM cells WHERE section_id=? AND kind IN ('entry','ob','pc','waste','cb','days') "
                                  "AND value_num IS NOT NULL", (last["id"],)).fetchone()[0]
            try:
                start = date.fromisoformat(last["week_end"]) + timedelta(days=1) if last["week_end"] else date.today()
            except ValueError:
                start = date.today()
            return {"sheet": sheet, "last_seq": last["seq"], "last_label": last["label_raw"], "last_end": last["week_end"],
                    "start": start.isoformat(), "end": (start + timedelta(days=6)).isoformat(), "last_is_empty": filled == 0}
        finally:
            conn.close()

    @staticmethod
    def _week_label(start, end):
        from datetime import date
        from .parser import load_profile
        try:
            d1, d2 = date.fromisoformat(start), date.fromisoformat(end)
        except (TypeError, ValueError):
            raise ServiceError("Choose a valid start and end date for the new week.", 400)
        max_span = load_profile()["max_week_span_days"]
        if d2 < d1 or (d2 - d1).days > max_span:
            raise ServiceError(f"A week runs from its start date to at most {max_span} days later.", 400)
        return d1, f"{d1.day}.{d1.month}.{d1:%y} to {d2.day}.{d2.month}.{d2:%y}"

    def add_week(self, wid, start, end, sheet=None):
        """Append an empty week below the last one of the sheet, cloned from it (layout, styles, formulas)."""
        d1, label = self._week_label(start, end)
        sug = self.suggest_week(wid, sheet)
        sheet = sug["sheet"]
        if sug["last_is_empty"]:
            raise ServiceError(f"Week {sug['last_seq']} ({sug['last_label'].strip()}) is still empty. Fill it in before adding another week.", 409)
        if sug["last_end"] and d1.isoformat() <= sug["last_end"]:
            raise ServiceError(f"The new week must start after the last week ends ({sug['last_end']}).", 400)
        def run(w, bcb, dcb):
            return writer.append_week(w["path"], sheet, label, w["sha256"], backup_cb=bcb, discard_backup_cb=dcb)
        def then(conn, info):
            sec = conn.execute("SELECT id, seq FROM sections WHERE workbook_id=? AND sheet=? ORDER BY seq DESC LIMIT 1", (wid, sheet)).fetchone()
            self._history(conn, wid, f"{sheet}!week {sec['seq']}", None, label, "week added",
                          f"copied from week {info['copied_from_week']}; rows {info['first_row']}-{info['last_row']}", (info.get("backup") or {}).get("id"))
            return {"section_id": sec["id"], "seq": sec["seq"], "label": label, "sheet": sheet, "first_row": info["first_row"],
                    "last_row": info["last_row"], "formulas_created": info["formulas_created"]}
        return self._mutate(wid, f"adding week {label}", run, then)

    def sheets(self, wid):
        conn = self.conn()
        try:
            return analytics.sheets_list(conn, wid)
        finally:
            conn.close()

    def suggest_sheet(self, wid):
        """Defaults for 'New year sheet': next year's name, and the 7 days after the latest week of the last sheet."""
        import re as _re
        from datetime import date
        sheets = self.sheets(wid)
        if not sheets:
            raise ServiceError("This workbook has no weekly sheet to copy from.", 409)
        last = sheets[-1]
        sug = self.suggest_week(wid, last["name"])
        if _re.fullmatch(r"\d{4}", last["name"]):
            nxt = str(int(last["name"]) + 1)
        else:
            year = int(last["last_end"][:4]) if last["last_end"] else date.today().year
            nxt = str(year + 1)
        return {"name": nxt, "template_sheet": last["name"], "start": sug["start"], "end": sug["end"],
                "last_seq": last["weeks"], "last_label": last["last_label"], "sheets": [s["name"] for s in sheets]}

    def add_sheet(self, wid, name, start, end):
        """Create a new year sheet in the same workbook: same sheet settings, first empty week cloned from the latest week."""
        from . import structure
        d1, label = self._week_label(start, end)
        sug = self.suggest_sheet(wid)
        template = sug["template_sheet"]
        last_end = self.suggest_week(wid, template)["last_end"]
        if last_end and d1.isoformat() <= last_end:
            raise ServiceError(f"The first week must start after the latest existing week ends ({last_end}).", 400)
        name = " ".join(str(name or "").split())
        def run(w, bcb, dcb):
            return structure.add_sheet(w["path"], template, name, label, w["sha256"], bcb, dcb)
        def then(conn, info):
            sec = conn.execute("SELECT id, seq FROM sections WHERE workbook_id=? AND sheet=? ORDER BY seq LIMIT 1", (wid, name)).fetchone()
            self._history(conn, wid, f"sheet {name}", None, label, "sheet added", f"copied from week {info['copied_from_week']} of {template}",
                          (info.get("backup") or {}).get("id"))
            return {"sheet": name, "section_id": sec["id"] if sec else None, "label": label}
        return self._mutate(wid, f"adding sheet {name}", run, then)

    def preview(self, wid, edits, sheet=None, rate=None):
        """What the workbook's formulas would show if these numeric edits (and rate) were saved. Nothing is written."""
        import re as _re
        from .formula_eval import evaluate_all
        from .parser import load_eval_cells
        with self.lock:
            conn = self.conn()
            try:
                w = conn.execute("SELECT path, sheet_name, sha256 FROM workbooks WHERE id=?", (wid,)).fetchone()
                if w is None:
                    raise ServiceError("Unknown workbook.", 404)
                sheet = sheet or w["sheet_name"]
                rate_cells = None
                if rate and rate.get("section_id") is not None and rate.get("value") is not None:
                    sec = conn.execute("SELECT * FROM sections WHERE id=? AND workbook_id=?", (rate["section_id"], wid)).fetchone()
                    if sec:
                        sheet = sec["sheet"]
                        wages = [f"{r['col']}{r['row']}" for r in conn.execute(
                            "SELECT col, row FROM cells WHERE section_id=? AND kind='wages' AND employee_id IS NOT NULL AND formula IS NOT NULL", (sec["id"],))]
                        rate_cells = (sec, wages, float(rate["value"]))
            finally:
                conn.close()
            key = (wid, sheet)
            cached = self._eval_cache.get(key)
            if not cached or cached[0] != w["sha256"]:
                cached = (w["sha256"], load_eval_cells(w["path"], sheet))
                self._eval_cache = {key: cached}  # keep only the sheet in use
            base = cached[1]
            cells = dict(base)
            for e in edits:
                coord = f"{str(e['col']).upper()}{int(e['row'])}"
                if not _re.match(r"^[A-Z]{1,3}[0-9]{1,7}$", coord) or e.get("text") is not None:
                    continue
                if base.get(coord, (None, None))[0]:
                    continue  # never preview over a formula
                v = e.get("value")
                if v is None:
                    cells.pop(coord, None)
                else:
                    cells[coord] = (None, float(v))
            if rate_cells:
                sec, wages, value = rate_cells
                if sec["rate_linked"] and sec["rate_cell"]:
                    cells[sec["rate_cell"]] = (None, value)
                else:   # the rate is still a constant inside the wages formulas: preview as if it were linked
                    for c in wages:
                        f = base.get(c, (None, None))[0]
                        if f:
                            cells[c] = (_re.sub(r"\*\d+(?:\.\d+)?$", "*" + repr(value), f), None)
            out = []
            for coord, (tag, val) in evaluate_all(cells).items():
                before = base[coord][1]
                if tag == "err" and before != val:
                    out.append({"coord": coord, "err": val})
                elif tag == "ok" and not isinstance(val, str) and writer._differs(val, before if not isinstance(before, str) else None):
                    out.append({"coord": coord, "v": val})
            return out

    def _history(self, conn, wid, cell, old, new, status, detail="", backup_id=None):
        with conn:
            conn.execute("INSERT INTO edit_history(workbook_id, at, cell, old_value, new_value, status, detail, backup_id) VALUES(?,?,?,?,?,?,?,?)",
                         (wid, db.now(), cell, None if old is None else str(old), None if new is None else str(new), status, detail, backup_id))

    def apply_pending(self):
        """Retry queued edits, one batch per workbook state. A batch is discarded if Excel changed the file after it was queued."""
        with self.lock:
            conn = self.conn()
            try:
                groups = {}
                for p in conn.execute("SELECT * FROM pending_edits ORDER BY id").fetchall():
                    groups.setdefault((p["workbook_id"], p["base_sha"], p["sheet"]), []).append(p)
                for (wid, base_sha, psheet), items in groups.items():
                    w = conn.execute("SELECT * FROM workbooks WHERE id=?", (wid,)).fetchone()
                    ids = [i["id"] for i in items]
                    drop = lambda: (conn.executemany("DELETE FROM pending_edits WHERE id=?", [(i,) for i in ids]), conn.commit())
                    cells = [f"{i['col']}{i['row']}" for i in items]
                    if w is None:
                        drop()
                        continue
                    sheet = psheet or w["sheet_name"]
                    try:
                        current = db.file_sha256(w["path"])
                    except OSError:
                        continue
                    if current != base_sha:
                        for i in items:
                            self._history(conn, wid, f"{i['col']}{i['row']}", None, i["value"] if i["text"] is None else i["text"], "discarded",
                                          "Workbook changed in Excel while the edit was queued")
                        drop()
                        db.import_workbook(conn, wid, source="external", force=True)
                        continue
                    wedits = [{"coord": f"{i['col']}{i['row']}", **({"text": i["text"]} if i["text"] is not None else {"value": i["value"]})} for i in items]
                    try:
                        info = writer.edit_cells(w["path"], sheet, wedits, base_sha,
                                                 backup_cb=lambda: backup.create_backup(conn, wid, self.backup_dir, f"before queued edit ({len(wedits)} cells)"),
                                                 discard_backup_cb=lambda rec: backup.discard_backup(conn, rec))
                    except writer.WorkbookLocked:
                        continue
                    except writer.WriterError as exc:
                        for c in cells:
                            self._history(conn, wid, c, None, None, "failed", str(exc))
                        drop()
                        continue
                    drop()
                    db.import_workbook(conn, wid, source="self", force=True)
                    for e in wedits:
                        self._history(conn, wid, e["coord"], info["old_values"].get(e["coord"]), e.get("value", e.get("text")), "applied", "Queued edit written",
                                      (info.get("backup") or {}).get("id"))
            finally:
                conn.close()

    # ----------------------------------------------------------- backups
    def create_backup(self, wid):
        with self.lock:
            conn = self.conn()
            try:
                return backup.create_backup(conn, wid, self.backup_dir, "manual", db.get_settings(conn)["backup_keep"])
            finally:
                conn.close()

    def restore_backup(self, backup_id):
        with self.lock:
            conn = self.conn()
            try:
                try:
                    out = backup.restore_backup(conn, backup_id, self.backup_dir, db.get_settings(conn)["backup_keep"])
                except backup.BackupError as exc:
                    raise ServiceError(str(exc), 409)
                db.import_workbook(conn, out["workbook_id"], source="restore", force=True)
                return out
            finally:
                conn.close()

    # ----------------------------------------------------------- exports
    def export(self, kind, filters, workbook_id=None):
        with self.lock:
            conn = self.conn()
            try:
                out_dir = self.export_dir(conn)
                if kind == "filtered":
                    return exporter.export_filtered(conn, filters, out_dir, workbook_id)
                if kind == "summary":
                    return exporter.export_summary(conn, filters, out_dir, workbook_id)
                if kind == "workbook":
                    if not workbook_id:
                        raise ServiceError("Choose a workbook to export.", 400)
                    return exporter.export_workbook(conn, workbook_id, out_dir)
                raise ServiceError("Unknown export type.", 400)
            finally:
                conn.close()
