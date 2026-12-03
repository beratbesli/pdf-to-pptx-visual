from __future__ import annotations

import argparse
from pathlib import Path
import shutil
import socket
import sys
import threading
import time
import webbrowser

import uvicorn

from server import STATIC_DIR, app, get_completed_job_file

APP_TITLE = "PDF to PowerPoint (.pptx) Visual Converter"
WINDOW_BG_COLOR = "#0e0f14"


def _safe_print(msg: str) -> None:
    if sys.stdout is not None:
        print(msg, flush=True)


def find_open_port(host: str, start_port: int, attempts: int = 36) -> int:
    """Find an available TCP port starting from start_port."""
    for offset in range(attempts):
        candidate = start_port + offset
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                sock.bind((host, candidate))
                return candidate
            except OSError:
                continue
    return start_port


def _wait_for_server(server: uvicorn.Server, host: str, port: int, timeout: float = 10.0) -> None:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if getattr(server, "started", False):
            return
        try:
            with socket.create_connection((host, port), timeout=0.25):
                return
        except OSError:
            time.sleep(0.05)


def _run_self_test() -> int:
    import PIL.Image  # noqa: F401
    import pptx  # noqa: F401
    import pymupdf  # noqa: F401
    import webview  # noqa: F401

    if not (STATIC_DIR / "index.html").exists():
        raise RuntimeError(f"Missing static assets at {STATIC_DIR}")
    _safe_print("SELF_TEST_OK")
    return 0


class DesktopApi:
    """Native file-save bridge exposed to pywebview window JS."""

    def __init__(self) -> None:
        self.window = None

    def save_job_output(self, job_id: str) -> dict:
        if self.window is None:
            return {"saved": False, "error": "Desktop window is unavailable."}
        try:
            output_path, download_name = get_completed_job_file(job_id)
        except ValueError as exc:
            return {"saved": False, "error": str(exc)}

        ext = Path(download_name).suffix.lower()
        if ext == ".zip":
            file_types = ("ZIP Archive (*.zip)", "All files (*.*)")
        else:
            file_types = ("PowerPoint Presentation (*.pptx)", "All files (*.*)")

        import webview

        dialog_type = (
            webview.FileDialog.SAVE
            if hasattr(webview, "FileDialog")
            else webview.SAVE_DIALOG
        )
        result = self.window.create_file_dialog(
            dialog_type,
            save_filename=download_name,
            file_types=file_types,
        )
        if not result:
            return {"saved": False, "cancelled": True}

        dest = Path(result[0] if isinstance(result, (list, tuple)) else result)
        shutil.copyfile(output_path, dest)
        return {"saved": True, "path": str(dest), "filename": dest.name}


def main() -> None:
    parser = argparse.ArgumentParser(
        description="PDF to PowerPoint (.pptx) Visual Converter Launcher"
    )
    parser.add_argument("--host", default="127.0.0.1", help="Bind host (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8766, help="Starting port (default: 8766)")
    parser.add_argument("--browser", action="store_true", help="Open in default web browser instead of desktop window")
    parser.add_argument("--no-browser", action="store_true", help="Run server without opening desktop window or browser")
    parser.add_argument("--self-test", action="store_true", help="Verify runtime imports and static assets then exit")
    args = parser.parse_args()

    if args.self_test:
        sys.exit(_run_self_test())

    port = find_open_port(args.host, args.port)
    url = f"http://{args.host}:{port}"

    if args.no_browser:
        _safe_print("=" * 60)
        _safe_print(f"  {APP_TITLE} is running (headless mode)...")
        _safe_print(f"  URL: {url}")
        _safe_print("  Press Ctrl+C to stop the server.")
        _safe_print("=" * 60)
        uvicorn.run(app, host=args.host, port=port, log_level="warning", log_config=None)
        return

    config = uvicorn.Config(
        app,
        host=args.host,
        port=port,
        log_level="warning",
        log_config=None,
        access_log=False,
    )
    server = uvicorn.Server(config)
    server_thread = threading.Thread(target=server.run, daemon=True)
    server_thread.start()
    _wait_for_server(server, args.host, port)

    if not args.browser:
        try:
            import webview
        except Exception:
            webview = None

        if webview is not None:
            desktop_started = False
            try:
                api = DesktopApi()
                window = webview.create_window(
                    APP_TITLE,
                    url,
                    width=1320,
                    height=860,
                    min_size=(980, 660),
                    js_api=api,
                    background_color=WINDOW_BG_COLOR,
                )
                api.window = window
                gui_backend = "edgechromium" if sys.platform == "win32" else None
                webview.start(gui=gui_backend)
                desktop_started = True
            except Exception as exc:
                _safe_print(f"Desktop window unavailable ({exc}); falling back to browser.")
            if desktop_started:
                server.should_exit = True
                server_thread.join(timeout=3.0)
                return

    # Browser fallback or --browser mode
    _safe_print("=" * 60)
    _safe_print(f"  {APP_TITLE} is starting in browser...")
    _safe_print(f"  URL: {url}")
    _safe_print("  Press Ctrl+C in this window to stop the server.")
    _safe_print("=" * 60)
    timer = threading.Timer(0.4, lambda: webbrowser.open(url))
    timer.daemon = True
    timer.start()
    try:
        server_thread.join()
    except KeyboardInterrupt:
        server.should_exit = True
        server_thread.join(timeout=3.0)


if __name__ == "__main__":
    main()
