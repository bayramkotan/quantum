"""A tiny local web server for the bundled web app (used by `qwell web` and the desktop window)."""

from __future__ import annotations

import functools
import threading
import webbrowser
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

LIVE_URL = "https://bayramkotan.github.io/quantum/"


def web_root() -> Path:
    return Path(__file__).resolve().parent / "web"


def web_available() -> bool:
    return (web_root() / "index.html").is_file()


class _QuietHandler(SimpleHTTPRequestHandler):
    extensions_map = {
        **SimpleHTTPRequestHandler.extensions_map,
        ".js": "text/javascript",
        ".css": "text/css",
        ".svg": "image/svg+xml",
        ".woff2": "font/woff2",
        ".woff": "font/woff",
    }

    def log_message(self, *args):  # keep the terminal clean
        pass


def start_server():
    """Starts the server on a free port in a background thread; returns (server, url)."""
    handler = functools.partial(_QuietHandler, directory=str(web_root()))
    server = ThreadingHTTPServer(("127.0.0.1", 0), handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return server, f"http://127.0.0.1:{server.server_address[1]}/"


def serve_and_open(fragment: str = "") -> int:
    """Serves the bundled app and opens it; ``fragment`` (#s=…) carries the settings."""
    if not web_available():
        print("qwell: the web app is not bundled in this install; opening the live app instead")
        print(LIVE_URL + fragment)
        webbrowser.open(LIVE_URL + fragment)
        return 0
    server, url = start_server()
    print(f"qwell web app: {url}{fragment}")
    print("Ctrl+C to stop")
    webbrowser.open(url + fragment)
    try:
        threading.Event().wait()
    except KeyboardInterrupt:
        pass
    finally:
        server.shutdown()
    return 0
