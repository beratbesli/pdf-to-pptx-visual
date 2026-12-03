from __future__ import annotations

import argparse
import socket
import threading
import webbrowser

import uvicorn

from server import app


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


def main() -> None:
    parser = argparse.ArgumentParser(
        description="PDF to PowerPoint (.pptx) Visual Converter Launcher"
    )
    parser.add_argument("--host", default="127.0.0.1", help="Bind host (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8766, help="Starting port (default: 8766)")
    parser.add_argument("--no-browser", action="store_true", help="Do not open browser automatically")
    args = parser.parse_args()

    port = find_open_port(args.host, args.port)
    url = f"http://{args.host}:{port}"

    print("=" * 60)
    print("  PDF to PowerPoint (.pptx) Visual Converter is starting...")
    print(f"  URL: {url}")
    print("  Press Ctrl+C in this window to stop the server.")
    print("=" * 60)

    if not args.no_browser:
        timer = threading.Timer(0.8, lambda: webbrowser.open(url))
        timer.daemon = True
        timer.start()

    uvicorn.run(app, host=args.host, port=port, log_level="warning")


if __name__ == "__main__":
    main()
