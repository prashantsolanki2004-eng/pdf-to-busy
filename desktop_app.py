"""Standalone Windows Desktop App wrapper using native Edge WebView2."""

import ctypes
import os
import sys
import threading
import traceback
from pathlib import Path

import webview

from server import DATA_DIR, start_server

_INSTANCE_MUTEX = None


def _acquire_single_instance_guard() -> bool:
    """Ensure only one desktop instance writes to local config/SQLite at a time."""
    global _INSTANCE_MUTEX
    if os.name != "nt":
        return True
    kernel32 = ctypes.windll.kernel32
    _INSTANCE_MUTEX = kernel32.CreateMutexW(None, False, "Local\\BusyStatementDesk_SingleInstance")
    if kernel32.GetLastError() == 183:  # ERROR_ALREADY_EXISTS
        return False
    return True


def main() -> None:
    smoke_test = "--smoke-test" in sys.argv
    if not smoke_test and not _acquire_single_instance_guard():
        if os.name == "nt":
            ctypes.windll.user32.MessageBoxW(
                None,
                "Busy 21 Statement Desk is already running.",
                "Busy 21 Statement Desk",
                0x40,
            )
        return
    srv = start_server(port=0, open_browser=False)
    thread = threading.Thread(target=srv.serve_forever, daemon=True)
    thread.start()

    port = srv.server_address[1]
    url = f"http://127.0.0.1:{port}/"
    cache_dir = Path(os.environ.get("LOCALAPPDATA") or str(DATA_DIR)) / "BusyStatementDesk"
    cache_dir.mkdir(parents=True, exist_ok=True)

    window = webview.create_window(
        title="Busy 21 Statement Desk",
        url=url,
        width=1320,
        height=860,
        min_size=(960, 660),
    )

    if smoke_test:
        def _on_loaded() -> None:
            try:
                title = window.evaluate_js("document.title")
                if "Busy 21" not in (title or ""):
                    raise RuntimeError(f"Unexpected page title: {title!r}")
                print("SMOKE_TEST_OK:", title)
            finally:
                window.destroy()

        window.events.loaded += _on_loaded

    try:
        webview.start(storage_path=str(cache_dir), private_mode=False)
    finally:
        srv.shutdown()
        srv.server_close()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        (DATA_DIR / "BusyStatementDesk_error.log").write_text(
            traceback.format_exc(), encoding="utf-8"
        )
        raise
