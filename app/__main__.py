"""python -m app [--data-dir DIR] [--port 8765] [--no-browser]"""
import argparse
import os
import threading
import webbrowser

import uvicorn


def main():
    ap = argparse.ArgumentParser(description="Textile Mill Production Manager")
    ap.add_argument("--data-dir", help="portable data directory (default: ./data)")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--no-browser", action="store_true")
    a = ap.parse_args()
    if a.data_dir:
        os.environ["TMM_DATA_DIR"] = a.data_dir
    url = f"http://127.0.0.1:{a.port}"
    if not a.no_browser:
        threading.Timer(1.5, lambda: webbrowser.open(url)).start()
    print(f"Textile Mill Production Manager running at {url}  (press Ctrl+C to stop)")
    uvicorn.run("app.main:app_factory", factory=True, host="127.0.0.1", port=a.port, log_level="warning")


if __name__ == "__main__":
    main()
