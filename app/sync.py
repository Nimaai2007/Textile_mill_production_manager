"""Excel synchronisation. Excel is the source of truth.

A polling monitor (robust on network drives and OneDrive, where file-system events
are unreliable) watches every registered workbook. A change is only processed after
the file looks identical on two consecutive checks (debounce), is a readable zip
(no half-written save) and has a different SHA-256 from the last import. The app's
own writes update the stored hash, so they are never re-imported as external changes.
Queued edits are retried here once Excel releases the file.
"""
import logging
import threading
import zipfile
from pathlib import Path

from . import db

log = logging.getLogger("tmm.sync")


class Monitor(threading.Thread):
    def __init__(self, svc):
        super().__init__(daemon=True, name="excel-monitor")
        self.svc = svc
        self.stop_evt = threading.Event()
        self.state = {}

    def stop(self):
        self.stop_evt.set()

    def run(self):
        while True:
            conn = self.svc.conn()
            try:
                interval = max(1, int(db.get_settings(conn)["sync_interval_sec"]))
            finally:
                conn.close()
            if self.stop_evt.wait(interval):
                return
            try:
                self.tick()
            except Exception:  # never let the monitor die
                log.exception("sync tick failed")

    def tick(self):
        conn = self.svc.conn()
        try:
            workbooks = conn.execute("SELECT * FROM workbooks").fetchall()
        finally:
            conn.close()
        for w in workbooks:
            self._check(w)
        self.svc.apply_pending()

    def _check(self, w):
        wid, p = w["id"], Path(w["path"])
        st_ = self.state.setdefault(wid, {"applied": (w["mtime"], w["size"]), "last": (w["mtime"], w["size"])})
        conn = self.svc.conn()
        try:
            if not p.exists():
                if w["status"] != "error":
                    db.set_status(conn, wid, "error", "File not found. Registration kept; data from the last import is shown.")
                return
            stat = p.stat()
            sig = (stat.st_mtime, stat.st_size)
            if sig == st_["applied"]:
                st_["last"] = sig
                if w["status"] in ("syncing", "pending") and not conn.execute("SELECT 1 FROM pending_edits WHERE workbook_id=?", (wid,)).fetchone():
                    self._restore_status(conn, wid)
                return
            if sig != st_["last"]:  # still changing: wait for the save to finish
                st_["last"] = sig
                db.set_status(conn, wid, "syncing", "Change detected; waiting for the save to finish")
                return
            if not zipfile.is_zipfile(p):
                db.set_status(conn, wid, "pending", "File is not readable yet; retrying")
                return
            try:
                sha = db.file_sha256(p)
            except PermissionError:
                db.set_status(conn, wid, "pending", "File is locked; retrying")
                return
            with self.svc.lock:
                fresh = conn.execute("SELECT sha256 FROM workbooks WHERE id=?", (wid,)).fetchone()
                if fresh and fresh["sha256"] == sha:  # our own write, or a save with identical content
                    with conn:
                        conn.execute("UPDATE workbooks SET mtime=?, size=? WHERE id=?", (sig[0], sig[1], wid))
                    st_["applied"] = sig
                    self._restore_status(conn, wid)
                    return
                try:
                    self.svc.refresh(wid, source="external")
                    st_["applied"] = sig
                except Exception as exc:
                    log.warning("import failed for %s: %s", p, exc)
        finally:
            conn.close()

    @staticmethod
    def _restore_status(conn, wid):
        import json
        r = conn.execute("SELECT report_json FROM parse_reports WHERE workbook_id=?", (wid,)).fetchone()
        n = len(json.loads(r["report_json"])["warnings"]) if r else 0
        db.set_status(conn, wid, "warning" if n else "updated", f"{n} parse warning(s)" if n else "")
