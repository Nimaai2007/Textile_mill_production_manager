"""Timestamped, hash-verified backups of workbooks and of the application database."""
import os
import shutil
import sqlite3
from datetime import datetime
from pathlib import Path

from .db import file_sha256, now


class BackupError(Exception):
    pass


def create_backup(conn, wid, backup_dir, reason, keep=30):
    wb = conn.execute("SELECT * FROM workbooks WHERE id=?", (wid,)).fetchone()
    src = Path(wb["path"])
    dest_dir = Path(backup_dir) / f"{wid}_{src.stem}"
    dest_dir.mkdir(parents=True, exist_ok=True)
    src_sha = file_sha256(src)
    dest = dest_dir / f"{datetime.now():%Y%m%d_%H%M%S_%f}_{src_sha[:8]}{src.suffix}"
    shutil.copy2(src, dest)
    if file_sha256(dest) != src_sha:  # verify before trusting (and before pruning older ones)
        dest.unlink(missing_ok=True)
        raise BackupError("Backup verification failed; the original was not modified.")
    with conn:
        cur = conn.execute(
            "INSERT INTO backups(workbook_id, at, path, sha256, size, reason, kind) VALUES(?,?,?,?,?,?, 'workbook')",
            (wid, now(), str(dest), src_sha, dest.stat().st_size, reason))
    _prune(conn, wid, keep)
    return {"id": cur.lastrowid, "path": str(dest), "sha256": src_sha}


def _prune(conn, wid, keep):
    rows = conn.execute("SELECT id, path FROM backups WHERE workbook_id=? AND kind='workbook' ORDER BY id DESC",
                        (wid,)).fetchall()
    for r in rows[max(keep, 1):]:
        Path(r["path"]).unlink(missing_ok=True)
        with conn:
            conn.execute("DELETE FROM backups WHERE id=?", (r["id"],))


def discard_backup(conn, record):
    """Remove a backup that turned out to be unnecessary (the write it protected never happened)."""
    if not record:
        return
    Path(record["path"]).unlink(missing_ok=True)
    with conn:
        conn.execute("DELETE FROM backups WHERE id=?", (record["id"],))


def backup_database(conn, backup_dir):
    dest_dir = Path(backup_dir) / "database"
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / f"tmm_{datetime.now():%Y%m%d_%H%M%S}.sqlite"
    out = sqlite3.connect(str(dest))
    try:
        conn.backup(out)
    finally:
        out.close()
    with conn:
        cur = conn.execute("INSERT INTO backups(workbook_id, at, path, sha256, size, reason, kind) VALUES(NULL,?,?,?,?,?, 'database')",
                           (now(), str(dest), file_sha256(dest), dest.stat().st_size, "manual"))
    return {"id": cur.lastrowid, "path": str(dest)}


def restore_backup(conn, backup_id, backup_dir, keep=30):
    """Restore a workbook backup over its original path (a safety backup of the current file is taken first)."""
    b = conn.execute("SELECT * FROM backups WHERE id=? AND kind='workbook'", (backup_id,)).fetchone()
    if b is None:
        raise BackupError("Backup not found.")
    src = Path(b["path"])
    if not src.is_file() or file_sha256(src) != b["sha256"]:
        raise BackupError("Backup file is missing or fails its integrity check; nothing was changed.")
    wb = conn.execute("SELECT * FROM workbooks WHERE id=?", (b["workbook_id"],)).fetchone()
    target = Path(wb["path"])
    if target.exists():
        create_backup(conn, wb["id"], backup_dir, "before restore", keep=keep + 1)
    tmp = target.with_name(f".{target.name}.restore.tmp")
    shutil.copy2(src, tmp)
    try:
        os.replace(tmp, target)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise BackupError("The workbook is open in Excel. Close it and try again.")
    return {"workbook_id": wb["id"], "restored_from": str(src)}
