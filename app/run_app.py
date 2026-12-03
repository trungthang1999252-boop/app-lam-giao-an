import socket
import sys
import threading
import time
import webbrowser
from pathlib import Path

import uvicorn

ROOT_DIR = Path(__file__).resolve().parent.parent
APP_DIR = Path(__file__).resolve().parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

# When launched via pythonw.exe (GUI mode without console), stdout/stderr are None.
if sys.stdout is None or sys.stderr is None:
    log_file = open(APP_DIR / "app.log", "a", encoding="utf-8", buffering=1)
    if sys.stdout is None:
        sys.stdout = log_file
    if sys.stderr is None:
        sys.stderr = log_file

HOST = "127.0.0.1"
PORT = 8765


def _is_port_open(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.4)
        return s.connect_ex((host, port)) == 0


def _open_browser() -> None:
    time.sleep(1.1)
    webbrowser.open(f"http://{HOST}:{PORT}")


if __name__ == "__main__":
    if _is_port_open(HOST, PORT):
        webbrowser.open(f"http://{HOST}:{PORT}")
    else:
        threading.Thread(target=_open_browser, daemon=True).start()
        uvicorn.run("app.server:app", host=HOST, port=PORT, log_level="warning")
