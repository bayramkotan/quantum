"""Portable desktop build with PyInstaller: python packaging/build.py -> dist/qwell-<version>-<os>-<arch>.(zip|tar.gz)

The web app must already be built into src/qwell/web (npm run build:embed -- --outDir src/qwell/web).
"""
import os
import pathlib
import platform
import shutil
import subprocess
import sys

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from qwell import __version__  # noqa: E402

EXCLUDES = ["PySide6.Qt3DCore", "PySide6.Qt3DRender", "PySide6.QtMultimedia", "PySide6.QtCharts",
            "PySide6.QtDataVisualization", "PySide6.QtBluetooth", "PySide6.QtSql", "PySide6.QtTest",
            "PySide6.QtDesigner", "PySide6.QtHelp", "numpy", "tkinter"]


def main():
    web = ROOT / "src" / "qwell" / "web"
    if not (web / "index.html").is_file():
        raise SystemExit("src/qwell/web is missing: build the web app first")
    system = {"Windows": "windows", "Darwin": "macos"}.get(platform.system(), "linux")
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--windowed", "--name", "qwell",
           "--paths", str(ROOT / "src"),
           "--add-data", f"{web}{os.pathsep}qwell/web"]
    for e in EXCLUDES:
        cmd += ["--exclude-module", e]
    cmd.append(str(ROOT / "packaging" / "qwell_app.py"))
    subprocess.run(cmd, check=True, cwd=ROOT)
    dist = ROOT / "dist"
    name = f"qwell-{__version__}-{system}-{platform.machine().lower()}"
    src = dist / ("qwell.app" if system == "macos" and (dist / "qwell.app").exists() else "qwell")
    fmt = "zip" if system in ("windows", "macos") else "gztar"
    print(shutil.make_archive(str(dist / name), fmt, root_dir=src.parent, base_dir=src.name))


if __name__ == "__main__":
    main()
