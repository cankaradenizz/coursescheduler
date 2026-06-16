"""
Native app launcher.
Flask'ı boş bir portta başlatır, sonra pywebview penceresi açar.
Çalıştırmak için: python3 launcher.py  —ya da run.command'a çift tıklayın.
"""
from __future__ import annotations

import logging
import os
import socket
import sys
import threading
import time
import traceback
from pathlib import Path

# Her zaman proje dizininden çalış
os.chdir(Path(__file__).resolve().parent)

LOG_FILE = Path(__file__).resolve().parent / "launcher.log"


def _log(msg: str) -> None:
    line = f"[{time.strftime('%H:%M:%S')}] {msg}"
    try:
        with open(LOG_FILE, "a") as f:
            f.write(line + "\n")
    except Exception:
        pass


def _find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        return s.getsockname()[1]


_flask_error: str | None = None


def _check_dependencies() -> str | None:
    """Eksik paketleri kontrol et; sorun varsa Türkçe mesaj döndür."""
    missing = []
    for pkg, imp in [
        ("flask",      "flask"),
        ("werkzeug",   "werkzeug"),
        ("pandas",     "pandas"),
        ("scipy",      "scipy"),
        ("openpyxl",   "openpyxl"),
        ("reportlab",  "reportlab"),
    ]:
        try:
            __import__(imp)
        except ImportError:
            missing.append(pkg)
    if missing:
        pkgs = " ".join(missing)
        return (
            f"Eksik Python paketi(leri): {pkgs}\n\n"
            f"Terminalde şu komutu çalıştırın:\n"
            f"  pip3 install {pkgs}\n\n"
            f"veya:\n"
            f"  bash setup_mac.sh\n\n"
            f"Kullanılan Python: {sys.executable}"
        )
    return None


def _start_flask(port: int) -> None:
    global _flask_error
    try:
        err = _check_dependencies()
        if err:
            raise RuntimeError(err)
        logging.getLogger("werkzeug").setLevel(logging.ERROR)
        from app import app  # noqa: PLC0415
        _log(f"Flask port {port}'de başlıyor")
        app.run(host="127.0.0.1", port=port, debug=False, threaded=True, use_reloader=False)
    except Exception:
        _flask_error = traceback.format_exc()
        _log(f"Flask hatası:\n{_flask_error}")


def _wait_for_server(port: int, timeout: float = 20.0) -> bool:
    import urllib.request

    deadline = time.time() + timeout
    while time.time() < deadline:
        if _flask_error:
            return False
        try:
            urllib.request.urlopen(f"http://127.0.0.1:{port}/", timeout=1)
            _log("Sunucu hazır")
            return True
        except Exception:
            time.sleep(0.25)
    return False


def _alert(msg: str) -> None:
    _log(f"UYARI: {msg}")
    # macOS native dialog
    try:
        import subprocess
        safe = msg.replace("\\", "\\\\").replace('"', '\\"')
        subprocess.run(
            ["osascript", "-e",
             f'display alert "Course Scheduler" message "{safe}"'],
            check=False,
        )
        return
    except Exception:
        pass
    # tkinter fallback
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("Course Scheduler", msg)
        root.destroy()
        return
    except Exception:
        pass
    print(msg, file=sys.stderr)


def main() -> None:
    _log("=== Launcher başladı ===")
    _log(f"Python: {sys.executable}  ({sys.version})")

    port = _find_free_port()
    _log(f"Port: {port}")

    flask_thread = threading.Thread(target=_start_flask, args=(port,), daemon=True)
    flask_thread.start()

    if not _wait_for_server(port):
        detail = _flask_error or "Sunucu zamanında yanıt vermedi."
        _alert(
            "Course Scheduler başlatılamadı.\n\n"
            f"{detail}\n\n"
            f"Detaylar için launcher.log dosyasına bakın."
        )
        sys.exit(1)

    url = f"http://127.0.0.1:{port}/"
    _log(f"Pencere açılıyor: {url}")

    try:
        import webview
        window = webview.create_window(
            title="Course Scheduler — MIP Solver",
            url=url,
            width=1360,
            height=840,
            min_size=(960, 640),
            background_color="#0d1b2a",
        )
        # macOS: start() ana thread'den çağrılmalı
        webview.start()
        _log("Pencere kapatıldı — çıkılıyor")
    except Exception as exc:
        _log(f"pywebview başarısız ({exc}), tarayıcıya düşülüyor")
        import webbrowser
        webbrowser.open(url)
        try:
            flask_thread.join()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()
