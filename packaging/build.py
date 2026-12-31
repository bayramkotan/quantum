"""Desktop builds with PyInstaller: a portable package and an installer for each operating system.

    python packaging/build.py            -> dist/release/

  Windows  qwell-<v>-windows-x64-portable.zip      qwell-<v>-windows-x64-setup.exe   (Inno Setup)
  Linux    qwell-<v>-linux-x86_64-portable.tar.gz  qwell-<v>-linux-x86_64.AppImage   qwell_<v>_amd64.deb
  macOS    qwell-<v>-macos-<arch>-portable.zip      qwell-<v>-macos-<arch>.dmg

The web app must already be built into src/qwell/web (npm run build:embed -- --outDir src/qwell/web).
The portable package is always made; an installer that cannot be built is reported and skipped.
"""
import os
import pathlib
import platform
import shutil
import stat
import subprocess
import sys
import tarfile
import urllib.request

ROOT = pathlib.Path(__file__).resolve().parents[1]
PKG = ROOT / "packaging"
DIST = ROOT / "dist"
OUT = DIST / "release"
sys.path.insert(0, str(ROOT / "src"))
from qwell import __version__ as VERSION  # noqa: E402

EXCLUDES = ["PySide6.Qt3DCore", "PySide6.Qt3DRender", "PySide6.QtMultimedia", "PySide6.QtCharts",
            "PySide6.QtDataVisualization", "PySide6.QtBluetooth", "PySide6.QtSql", "PySide6.QtTest",
            "PySide6.QtDesigner", "PySide6.QtHelp", "numpy", "tkinter"]
APPIMAGETOOL = "https://github.com/AppImage/appimagetool/releases/download/continuous/appimagetool-x86_64.AppImage"
SYSTEM = {"Windows": "windows", "Darwin": "macos"}.get(platform.system(), "linux")
ARCH = {"amd64": "x64", "x86_64": "x64"}.get(platform.machine().lower(), platform.machine().lower())


def log(msg):
    print(f"[build] {msg}", flush=True)


def pyinstaller():
    web = ROOT / "src" / "qwell" / "web"
    if not (web / "index.html").is_file():
        raise SystemExit("src/qwell/web is missing: build the web app first")
    icon = PKG / ("qwell.ico" if SYSTEM == "windows" else "qwell.icns" if SYSTEM == "macos" else "qwell.png")
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--windowed", "--name", "qwell",
           "--paths", str(ROOT / "src"), "--icon", str(icon),
           "--add-data", f"{web}{os.pathsep}qwell/web"]
    if SYSTEM == "macos":
        cmd += ["--osx-bundle-identifier", "com.bayramkotan.qwell"]
    for e in EXCLUDES:
        cmd += ["--exclude-module", e]
    cmd.append(str(PKG / "qwell_app.py"))
    subprocess.run(cmd, check=True, cwd=ROOT)


def step(name, fn):
    try:
        fn()
    except Exception as exc:  # an installer is optional; the portable build is not
        log(f"{name} skipped: {exc}")


# ───────────────────────────── Windows ─────────────────────────────

def windows():
    app = DIST / "qwell"
    zip_base = OUT / f"qwell-{VERSION}-windows-{ARCH}-portable"
    shutil.make_archive(str(zip_base), "zip", root_dir=DIST, base_dir="qwell")
    log(f"portable: {zip_base}.zip")

    def setup():
        candidates = [shutil.which("iscc"), shutil.which("ISCC"),
                      os.path.expandvars(r"%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"),
                      os.path.expandvars(r"%ProgramFiles%\Inno Setup 6\ISCC.exe"),
                      os.path.expandvars(r"%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe")]
        iscc = next((c for c in candidates if c and pathlib.Path(c).is_file()), None)
        if not iscc:
            raise RuntimeError("Inno Setup (ISCC.exe) not found")
        subprocess.run([iscc, f"/DAppVersion={VERSION}", f"/DSourceDir={app}", f"/DOutputDir={OUT}",
                        f"/DIconFile={PKG / 'qwell.ico'}", str(PKG / "qwell.iss")], check=True, cwd=ROOT)
        log(f"installer: {OUT / f'qwell-{VERSION}-windows-x64-setup.exe'}")

    step("Windows installer", setup)


# ───────────────────────────── Linux ─────────────────────────────

def desktop_entry(exec_name):
    return (PKG / "qwell.desktop").read_text(encoding="utf-8").replace("@EXEC@", exec_name)


def make_executable(p):
    p.chmod(p.stat().st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)


def linux():
    app = DIST / "qwell"
    portable = DIST / "portable" / "qwell"
    shutil.rmtree(portable.parent, ignore_errors=True)
    shutil.copytree(app, portable, symlinks=True)
    shutil.copy2(PKG / "qwell.png", portable / "qwell.png")
    (portable / "qwell.desktop").write_text(desktop_entry("qwell"), encoding="utf-8")
    install = portable / "install-menu-entry.sh"
    install.write_text(
        "#!/bin/sh\n"
        "# Adds qwell to the application menu of the current user (no root needed).\n"
        "set -e\n"
        "HERE=$(cd \"$(dirname \"$0\")\" && pwd)\n"
        "mkdir -p \"$HOME/.local/share/applications\" \"$HOME/.local/share/icons/hicolor/512x512/apps\" \"$HOME/.local/bin\"\n"
        "cp -f \"$HERE/qwell.png\" \"$HOME/.local/share/icons/hicolor/512x512/apps/qwell.png\"\n"
        "sed \"s|^Exec=qwell|Exec=$HERE/qwell|\" \"$HERE/qwell.desktop\" > \"$HOME/.local/share/applications/qwell.desktop\"\n"
        "ln -sf \"$HERE/qwell\" \"$HOME/.local/bin/qwell-gui\"\n"
        "echo \"qwell added to the menu; run it from there or with: qwell-gui\"\n",
        encoding="utf-8")
    make_executable(install)
    tar = OUT / f"qwell-{VERSION}-linux-x86_64-portable.tar.gz"
    with tarfile.open(tar, "w:gz") as t:
        t.add(portable, arcname=f"qwell-{VERSION}")
    log(f"portable: {tar}")

    def appimage():
        appdir = DIST / "qwell.AppDir"
        shutil.rmtree(appdir, ignore_errors=True)
        shutil.copytree(app, appdir / "usr" / "lib" / "qwell", symlinks=True)
        shutil.copy2(PKG / "qwell.png", appdir / "qwell.png")
        (appdir / ".DirIcon").write_bytes((PKG / "qwell.png").read_bytes())
        (appdir / "qwell.desktop").write_text(desktop_entry("qwell"), encoding="utf-8")
        run = appdir / "AppRun"
        run.write_text("#!/bin/sh\nHERE=$(dirname \"$(readlink -f \"$0\")\")\nexec \"$HERE/usr/lib/qwell/qwell\" \"$@\"\n", encoding="utf-8")
        make_executable(run)
        tool = DIST / "appimagetool"
        if not tool.exists():
            urllib.request.urlretrieve(APPIMAGETOOL, tool)
            make_executable(tool)
        target = OUT / f"qwell-{VERSION}-linux-x86_64.AppImage"
        env = {**os.environ, "APPIMAGE_EXTRACT_AND_RUN": "1", "ARCH": "x86_64"}
        subprocess.run([str(tool), str(appdir), str(target)], check=True, env=env)
        log(f"AppImage: {target}")

    def deb():
        root = DIST / "deb"
        shutil.rmtree(root, ignore_errors=True)
        shutil.copytree(app, root / "opt" / "qwell", symlinks=True)
        (root / "usr" / "bin").mkdir(parents=True)
        os.symlink("/opt/qwell/qwell", root / "usr" / "bin" / "qwell-gui")
        apps = root / "usr" / "share" / "applications"
        apps.mkdir(parents=True)
        (apps / "qwell.desktop").write_text(desktop_entry("qwell-gui"), encoding="utf-8")
        icons = root / "usr" / "share" / "icons" / "hicolor" / "512x512" / "apps"
        icons.mkdir(parents=True)
        shutil.copy2(PKG / "qwell.png", icons / "qwell.png")
        size = sum(f.stat().st_size for f in root.rglob("*") if f.is_file() and not f.is_symlink()) // 1024
        control = root / "DEBIAN"
        control.mkdir()
        (control / "control").write_text(
            "Package: qwell\n"
            f"Version: {VERSION}\n"
            "Section: science\n"
            "Priority: optional\n"
            "Architecture: amd64\n"
            f"Installed-Size: {size}\n"
            "Depends: libgl1, libegl1, libfontconfig1, libxkbcommon-x11-0, libxcb-cursor0, libnss3\n"
            "Maintainer: Bayram Kotan <https://github.com/bayramkotan>\n"
            "Homepage: https://github.com/bayramkotan/quantum\n"
            "Description: Schrödinger equation solver (desktop app)\n"
            " Infinite well, barriers, ramps, delta spikes, tunnelling, scattering,\n"
            " energy bands, wave packets and time evolution, with a full menu bar.\n",
            encoding="utf-8")
        target = OUT / f"qwell_{VERSION}_amd64.deb"
        subprocess.run(["dpkg-deb", "--root-owner-group", "--build", str(root), str(target)], check=True)
        log(f"deb: {target}")

    step("AppImage", appimage)
    step("deb package", deb)


# ───────────────────────────── macOS ─────────────────────────────

def macos():
    app = DIST / "qwell.app"
    if not app.exists():
        raise SystemExit("dist/qwell.app was not made")
    zip_base = OUT / f"qwell-{VERSION}-macos-{ARCH}-portable"
    subprocess.run(["ditto", "-c", "-k", "--sequesterRsrc", "--keepParent", str(app), f"{zip_base}.zip"], check=True)
    log(f"portable: {zip_base}.zip")

    def dmg():
        stage = DIST / "dmg"
        shutil.rmtree(stage, ignore_errors=True)
        stage.mkdir()
        subprocess.run(["ditto", str(app), str(stage / "qwell.app")], check=True)
        os.symlink("/Applications", stage / "Applications")
        target = OUT / f"qwell-{VERSION}-macos-{ARCH}.dmg"
        subprocess.run(["hdiutil", "create", "-volname", f"qwell {VERSION}", "-srcfolder", str(stage),
                        "-ov", "-format", "UDZO", str(target)], check=True)
        log(f"dmg: {target}")

    step("dmg", dmg)


def main():
    shutil.rmtree(OUT, ignore_errors=True)
    OUT.mkdir(parents=True)
    pyinstaller()
    {"windows": windows, "linux": linux, "macos": macos}[SYSTEM]()
    for f in sorted(OUT.iterdir()):
        log(f"{f.name}  {f.stat().st_size // (1024 * 1024)} MB")


if __name__ == "__main__":
    main()
