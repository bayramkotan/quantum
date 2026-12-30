"""Desktop window: the interactive web app in a native Qt window (PySide6 + Qt WebEngine)."""

from __future__ import annotations

import sys
from pathlib import Path

from . import __version__
from .server import LIVE_URL, start_server, web_available, web_root


def run(fragment: str = "") -> int:
    try:
        from PySide6.QtCore import QUrl
        from PySide6.QtGui import QIcon
        from PySide6.QtWidgets import QApplication, QFileDialog, QMainWindow, QMessageBox
        from PySide6.QtWebEngineWidgets import QWebEngineView
    except ImportError as exc:  # Qt WebEngine missing: fall back to the browser
        print(f"qwell: desktop window unavailable ({exc}); opening the browser instead.")
        from .server import serve_and_open

        return serve_and_open(fragment)

    app = QApplication.instance() or QApplication(sys.argv)
    app.setApplicationName("qwell")
    app.setApplicationVersion(__version__)
    app.setOrganizationName("Bayram Kotan")
    icon_path = web_root() / "favicon.svg"
    if icon_path.is_file():
        app.setWindowIcon(QIcon(str(icon_path)))

    if not web_available():
        QMessageBox.warning(
            None,
            "qwell",
            f"The web app is not bundled in this install.\nOpen {LIVE_URL} in a browser instead.",
        )
        return 1

    server, url = start_server()

    window = QMainWindow()
    window.setWindowTitle(f"qwell {__version__} — Schrödinger equation in an infinite well")
    view = QWebEngineView(window)
    window.setCentralWidget(view)

    # The page saves JSON, CSV and PNG through browser downloads: ask where to put them.
    def on_download(item):
        suggested = item.downloadFileName() or "qwell-download"
        target, _ = QFileDialog.getSaveFileName(window, "Save", str(Path.home() / suggested))
        if not target:
            item.cancel()
            return
        p = Path(target)
        item.setDownloadDirectory(str(p.parent))
        item.setDownloadFileName(p.name)
        item.accept()

    view.page().profile().downloadRequested.connect(on_download)
    view.load(QUrl(url + fragment))
    window.resize(1440, 940)
    window.show()
    code = app.exec()
    server.shutdown()
    return code
