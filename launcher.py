from __future__ import annotations

import os
import socket
import sys
import threading
import time
import webbrowser

from streamlit.web import cli as stcli


def _app_base_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _resource_path(filename: str) -> str:
    base = _app_base_dir()
    direct = os.path.join(base, filename)
    if os.path.exists(direct):
        return direct
    meipass = getattr(sys, "_MEIPASS", "")
    if meipass:
        bundled = os.path.join(meipass, filename)
        if os.path.exists(bundled):
            return bundled
    return direct


def _find_free_port(preferred: int = 8501) -> int:
    for port in range(preferred, preferred + 20):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", port)) != 0:
                return port
    return preferred


def _open_browser_when_ready(port: int) -> None:
    url = f"http://localhost:{port}"
    for _ in range(60):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", port)) == 0:
                webbrowser.open(url)
                return
        time.sleep(0.3)


if __name__ == "__main__":
    base_dir = _app_base_dir()
    os.chdir(base_dir)

    port = _find_free_port(8501)
    threading.Thread(target=_open_browser_when_ready, args=(port,), daemon=True).start()

    app_script = _resource_path("app.py")
    sys.argv = [
        "streamlit",
        "run",
        app_script,
        "--global.developmentMode=false",
        "--server.headless=true",
        "--browser.gatherUsageStats=false",
        f"--server.port={port}",
    ]
    sys.exit(stcli.main())
