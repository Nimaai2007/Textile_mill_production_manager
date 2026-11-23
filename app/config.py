"""Paths and constants. All user data lives in one portable data directory."""
import os
from pathlib import Path

APP_VERSION = "1.2.0"
APP_DIR = Path(__file__).resolve().parent
ROOT = APP_DIR.parent
PROFILE_PATH = ROOT / "parser_profiles" / "default.json"

# Cell kinds a user may edit from the app (numeric input cells only).
INPUT_KINDS = {"ob", "entry", "pc", "waste", "cb", "days"}


def data_dir() -> Path:
    """Portable data directory: --data-dir / TMM_DATA_DIR, default ./data next to the app."""
    p = Path(os.environ.get("TMM_DATA_DIR", ROOT / "data")).resolve()
    for sub in ("database", "backups", "exports"):
        (p / sub).mkdir(parents=True, exist_ok=True)
    return p
