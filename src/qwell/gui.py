"""Desktop app: the interactive web app in a native Qt window, with a full menu bar.

Started with ``qwell-gui [FILE.json] [settings options]`` (or ``qwell gui``). The window
serves the bundled web app on 127.0.0.1 and drives it through ``window.qwellApi``:
files, undo/redo, examples, view, tools and help all live in the menu bar.
"""

from __future__ import annotations

import json
import os
import platform
import shlex
import sys
import tempfile
import threading
import urllib.request
from pathlib import Path

from . import __version__
from .server import LIVE_URL, start_server, web_available, web_root

REPO_URL = "https://github.com/bayramkotan/quantum"
ISSUES_URL = REPO_URL + "/issues/new"
RELEASES_URL = REPO_URL + "/releases"
CHANGELOG_URL = REPO_URL + "/blob/main/CHANGELOG.md"
FILE_FILTER = {"tr": "qwell ayar dosyası (*.json);;Tüm dosyalar (*)", "en": "qwell settings (*.json);;All files (*)"}
PRESET_KEYS = ["default", "empty", "barrier", "doubleWell", "step", "finiteWell", "harmonic", "kronig", "ramp", "delta"]
MAX_RECENT = 8
MAX_UNDO = 200

# ───────────────────────────── texts ─────────────────────────────

T = {
    "tr": {
        "untitled": "Adsız",
        "file": "&Dosya", "edit": "Dü&zen", "view": "&Görünüm", "examples": "Ö&rnekler", "tools": "&Araçlar", "help": "&Yardım",
        "new": "&Yeni", "open": "&Aç…", "recent": "&Son açılanlar", "recentNone": "(boş)", "recentClear": "Listeyi temizle",
        "save": "&Kaydet", "saveAs": "&Farklı kaydet…", "export": "&Dışa aktar",
        "exportCsv": "Seçili ψ — CSV…", "exportPng": "Grafik — PNG…", "exportLevelsCsv": "Spektrum — CSV…",
        "exportLevelsJson": "Spektrum — JSON…", "exportStates": "Tüm özdurumlar — CSV…", "exportScatter": "Saçılma T(E), R(E) — CSV…",
        "copyLink": "Paylaşım &bağlantısını kopyala", "openBrowser": "&Tarayıcıda aç", "quit": "Çı&kış",
        "undo": "&Geri al", "redo": "&Yinele", "cut": "Kes", "copy": "Kopyala", "paste": "Yapıştır", "selectAll": "Tümünü seç",
        "reset": "Varsayılan ayarlara dön", "clearBlocks": "Blokları temizle", "clearDeltas": "Deltaları temizle",
        "periodic": "Blokları periyodik tekrarla",
        "diagram": "&Enerji diyagramı", "raw": "&Ham ψ(x)", "showAll": "&Tüm seviyeler", "line": "Çizgi", "points": "Noktalar",
        "drawStyle": "Çizim biçimi", "theme": "&Tema", "paper": "Kâğıt", "board": "Kara tahta", "language": "&Dil",
        "zoomIn": "Yakınlaştır", "zoomOut": "Uzaklaştır", "zoomReset": "Gerçek boyut", "fullScreen": "Tam ekran",
        "find": "&Fonksiyonu bul", "nextLevel": "Sonraki seviye", "prevLevel": "Önceki seviye", "play": "Zaman evrimi: oynat / duraklat",
        "stop": "Zaman evrimini kapat", "packet": "Dalga paketini başlat", "scatter": "&Saçılma paneli", "draw": "&Elle çiz",
        "phi": "ψ &tablosu", "console": "&Komut satırı…",
        "guide": "&Kullanım kılavuzu", "shortcuts": "&Klavye kısayolları", "cliHelp": "Komut satırı &başvurusu",
        "website": "Web uygulaması", "github": "GitHub deposu", "changelog": "Sürüm notları", "issue": "Hata bildir…",
        "updates": "&Güncellemeleri denetle…", "about": "qwell &hakkında",
        "presetNames": {
            "default": "Varsayılan: basamak ve bariyer", "empty": "Boş sonsuz kuyu", "barrier": "Tek bariyer",
            "doubleWell": "Çift kuyu", "step": "Potansiyel basamağı", "finiteWell": "Sonlu kare kuyu",
            "harmonic": "Basamaklı harmonik yaklaşım", "kronig": "Kronig–Penney (enerji bantları)", "ramp": "Doğrusal rampa",
            "delta": "Ortada delta potansiyeli",
        },
        "unsavedTitle": "Kaydedilmemiş değişiklikler",
        "unsavedText": "“{name}” dosyasındaki değişiklikler kaydedilsin mi?",
        "openFailed": "Dosya açılamadı", "notConfig": "Bu dosya bir qwell ayar dosyası değil:\n{path}",
        "saveFailed": "Dosya kaydedilemedi", "saved": "Kaydedildi: {path}", "opened": "Açıldı: {path}",
        "exported": "Yazıldı: {path}", "linkCopied": "Bağlantı panoya kopyalandı",
        "levelStatus": "n = {n}  ·  E = {E}", "fixedStatus": "E = {E} (sabit enerji)", "badRange": "Geçersiz aralık: Ls > Lo olmalı",
        "loading": "Yükleniyor…",
        "noWeb": "Bu kurulumda web uygulaması yok.\nTarayıcıda açın: {url}",
        "consoleTitle": "Komut satırı", "consoleUse": "Geçerli ayarları kullan (--config)",
        "consoleHint": "Bir qwell komutu yazıp Enter’a basın, örneğin: levels --count 8 · scatter · plot 2 · bands --preset kronig. "
                       "Yukarı/aşağı ok önceki komutları getirir.",
        "consoleRun": "Çalıştır", "consoleClear": "Temizle", "consoleNo": "“{cmd}” bu pencerede çalışmaz; terminalde deneyin.",
        "updTitle": "Güncellemeler", "updChecking": "PyPI denetleniyor…", "updLatest": "En güncel sürümü kullanıyorsunuz ({v}).",
        "updNew": "Yeni sürüm var: {new} (kurulu: {old}).", "updHowPip": "pip ile kurduysanız:",
        "updHowApp": "Kurulum dosyası ya da taşınabilir sürüm için Sürümler sayfasını açın.", "updFail": "PyPI’ye ulaşılamadı: {err}",
        "updOpen": "Sürümler sayfasını aç", "updCopy": "Komutu kopyala",
        "close": "Kapat", "shortcutCol": "Kısayol", "actionCol": "Komut",
        "aboutText": "<h2>qwell {v}</h2><p>Bir boyutlu Schrödinger denklemi için etkileşimli çözücü: sonsuz kuyu, bariyerler, "
                     "rampalar, delta potansiyelleri, tünelleme, saçılma, enerji bantları, dalga paketleri ve zaman evrimi.</p>"
                     "<p>2009’da İstanbul Üniversitesi’nde Visual Basic 6 ile yazılan programın yeni sürümü.</p>"
                     "<p>© Bayram Kotan · MIT lisansı</p><p><a href='{repo}'>{repo}</a></p>"
                     "<p style='color:gray'>Python {py} · PySide6 {qt} · {os}</p>",
    },
    "en": {
        "untitled": "Untitled",
        "file": "&File", "edit": "&Edit", "view": "&View", "examples": "E&xamples", "tools": "&Tools", "help": "&Help",
        "new": "&New", "open": "&Open…", "recent": "Open &Recent", "recentNone": "(empty)", "recentClear": "Clear the list",
        "save": "&Save", "saveAs": "Save &As…", "export": "&Export",
        "exportCsv": "Selected ψ — CSV…", "exportPng": "Plot — PNG…", "exportLevelsCsv": "Spectrum — CSV…",
        "exportLevelsJson": "Spectrum — JSON…", "exportStates": "All eigenstates — CSV…", "exportScatter": "Scattering T(E), R(E) — CSV…",
        "copyLink": "Copy share &link", "openBrowser": "Open in &browser", "quit": "&Quit",
        "undo": "&Undo", "redo": "&Redo", "cut": "Cut", "copy": "Copy", "paste": "Paste", "selectAll": "Select all",
        "reset": "Back to the default settings", "clearBlocks": "Clear blocks", "clearDeltas": "Clear deltas",
        "periodic": "Repeat blocks periodically",
        "diagram": "&Energy diagram", "raw": "&Raw ψ(x)", "showAll": "&All levels", "line": "Line", "points": "Points",
        "drawStyle": "Drawing style", "theme": "&Theme", "paper": "Paper", "board": "Blackboard", "language": "&Language",
        "zoomIn": "Zoom in", "zoomOut": "Zoom out", "zoomReset": "Actual size", "fullScreen": "Full screen",
        "find": "&Find the function", "nextLevel": "Next level", "prevLevel": "Previous level", "play": "Time evolution: play / pause",
        "stop": "Close the time evolution", "packet": "Start the wave packet", "scatter": "&Scattering panel", "draw": "&Draw by hand",
        "phi": "ψ &table", "console": "&Command line…",
        "guide": "&User guide", "shortcuts": "&Keyboard shortcuts", "cliHelp": "Command-line &reference",
        "website": "Web app", "github": "GitHub repository", "changelog": "Release notes", "issue": "Report a problem…",
        "updates": "Check for &updates…", "about": "&About qwell",
        "presetNames": {
            "default": "Default: step and barrier", "empty": "Empty infinite well", "barrier": "Single barrier",
            "doubleWell": "Double well", "step": "Potential step", "finiteWell": "Finite square well",
            "harmonic": "Stepped harmonic approximation", "kronig": "Kronig–Penney (energy bands)", "ramp": "Linear ramp",
            "delta": "Delta spike in the middle",
        },
        "unsavedTitle": "Unsaved changes",
        "unsavedText": "Save the changes to “{name}”?",
        "openFailed": "Could not open the file", "notConfig": "This is not a qwell settings file:\n{path}",
        "saveFailed": "Could not save the file", "saved": "Saved: {path}", "opened": "Opened: {path}",
        "exported": "Written: {path}", "linkCopied": "Link copied to the clipboard",
        "levelStatus": "n = {n}  ·  E = {E}", "fixedStatus": "E = {E} (fixed energy)", "badRange": "Invalid range: Ls must be above Lo",
        "loading": "Loading…",
        "noWeb": "The web app is not bundled in this install.\nOpen it in a browser: {url}",
        "consoleTitle": "Command line", "consoleUse": "Use the current settings (--config)",
        "consoleHint": "Type a qwell command and press Enter, for example: levels --count 8 · scatter · plot 2 · bands --preset kronig. "
                       "The up and down arrows bring back earlier commands.",
        "consoleRun": "Run", "consoleClear": "Clear", "consoleNo": "“{cmd}” does not run in this window; try it in a terminal.",
        "updTitle": "Updates", "updChecking": "Checking PyPI…", "updLatest": "You have the latest version ({v}).",
        "updNew": "A new version is out: {new} (installed: {old}).", "updHowPip": "If you installed with pip:",
        "updHowApp": "For the installer or the portable app, open the Releases page.", "updFail": "Could not reach PyPI: {err}",
        "updOpen": "Open the Releases page", "updCopy": "Copy the command",
        "close": "Close", "shortcutCol": "Shortcut", "actionCol": "Command",
        "aboutText": "<h2>qwell {v}</h2><p>An interactive solver for the one-dimensional Schrödinger equation: infinite well, "
                     "barriers, ramps, delta spikes, tunnelling, scattering, energy bands, wave packets and time evolution.</p>"
                     "<p>The new edition of a program written in Visual Basic 6 at Istanbul University in 2009.</p>"
                     "<p>© Bayram Kotan · MIT licence</p><p><a href='{repo}'>{repo}</a></p>"
                     "<p style='color:gray'>Python {py} · PySide6 {qt} · {os}</p>",
    },
}

GUIDE = {
    "tr": """
<h1>qwell kullanım kılavuzu</h1>
<p>qwell, iki sonsuz duvar arasına hapsolmuş bir parçacığın durağan hâllerini hesaplar ve çizer. Solda ayarlar, ortada
grafik, sağda seviye merdiveni vardır. Her değişiklikten sonra çözüm kendiliğinden yeniden hesaplanır.</p>

<h2 id="well">1. Kuyu ve arama</h2>
<ul>
<li><b>Enerji E</b>: aramanın başladığı enerji. Negatif girilirse mutlak değeri alınır.</li>
<li><b>Sol / sağ duvar</b> (Lo, Ls): sonsuz duvarların yeri; Ls &gt; Lo olmalı.</li>
<li><b>Kütle üssü</b>: m = 10<sup>n</sup>, ħ = 1 birimlerinde.</li>
<li><b>Değişen</b>: <i>Enerji</i> özdeğer arar; <i>Phi(1)</i> enerjiyi sabit tutup ψ’yi atar ve ψ(Ls)/ψ<sub>maks</sub> değerini gösterir.</li>
<li><b>Değişim</b>: <i>Artır</i> E’nin üstündeki ilk seviyeyi, <i>Azalt</i> E’nin altındaki en yakın seviyeyi bulur.</li>
<li><b>Hassasiyet</b> 1/2/3: ikiye bölme toleransı 10<sup>−6</sup>, 10<sup>−9</sup>, 10<sup>−12</sup>.</li>
<li><b>Fonksiyonu bul</b> (F5): seçimi bırakıp aramayı E’den yeniden yapar.</li>
</ul>

<h2 id="potentials">2. Potansiyeller</h2>
<ul>
<li><b>Bloklar</b>: yükseklik V ve aralık [x₀, xₛ). <b>V₂</b> doluysa blok V’den V₂’ye doğrusal rampa olur; boşsa düz kalır.</li>
<li><b>Delta potansiyelleri</b>: S·δ(x − x₀). Eğimde 2mS·ψ(x₀) kadar sıçrama yaratır; grafikte okla gösterilir.</li>
<li><b>Elle çiz</b> (Ctrl+D): grafiğin üzerinde sürükleyerek V(x) çizin; bıraktığınızda 100 dilimlik bloklara dönüşür. Deltalar korunur.</li>
<li><b>Periyodik</b>: Lo’dan son bloğun sağ kenarına kadar olan desen tüm kuyuya döşenir (Kronig–Penney).</li>
<li><b>Örnekler</b> menüsü on hazır kurulum içerir (Ctrl+Alt+1 … Ctrl+Alt+0).</li>
</ul>

<h2 id="view">3. Seviyeler ve görünüm</h2>
<ul>
<li><b>Enerji diyagramı</b> (Ctrl+1): her ψₙ kendi enerji çizgisinde. <b>Ham ψ(x)</b> (Ctrl+2): ölçekli tek eğri.</li>
<li><b>Seviye merdiveni</b>: bir seviyeye tıklayınca o özdurum seçilir; Ctrl+↑ / Ctrl+↓ (ya da grafik odaktayken ↑/↓) seviye değiştirir.</li>
<li><b>Tüm seviyeler</b> (Ctrl+L): hesaplanan bütün özdurumlar birlikte çizilir.</li>
<li>Taralı alan klasik olarak yasak bölgedir (V &gt; E). <i>Yasak bölgede bulunma</i> değeri oradaki olasılıktır: tünelleme.</li>
<li>Boş kuyuda analitik E<sub>n</sub> = n²π²/(2mL²) ve bağıl hata sayısal sonucun yanında gösterilir.</li>
</ul>

<h2 id="time">4. Zaman evrimi ve dalga paketi</h2>
<ul>
<li>Merdivende Shift ile iki ya da daha fazla seviyeye tıklayın; Ctrl+Space ile |Ψ(x,t)|² ve Re Ψ oynar.</li>
<li><b>Dalga paketi</b> (Ctrl+P): x₀, σ ve k₀ ile bir Gauss paketi ilk 40 özdurumla yazılır ve zamanda ilerler.
Boş kuyuda paket 2π/E₁ sonra bütün olarak geri gelir.</li>
</ul>

<h2 id="scatter">5. Saçılma</h2>
<p><b>Saçılma paneli</b> (Ctrl+K) duvarları kaldırır: V(x) yalnız [Lo, Ls] arasında kalır ve soldan gelen dalganın geçen (T) ve
yansıyan (R) oranı enerjiye göre çizilir. T + R = 1; dikdörtgen bariyer ve delta için formüllerle örtüşür.</p>

<h2 id="files">6. Dosyalar</h2>
<ul>
<li><b>Kaydet</b> (Ctrl+S) / <b>Farklı kaydet</b> (Ctrl+Shift+S): ayarlar JSON olarak yazılır. Aynı dosya web uygulamasında ve
komut satırında (<code>qwell levels --config dosya.json</code>) da açılır.</li>
<li><b>Dışa aktar</b>: seçili ψ CSV, grafik PNG, spektrum CSV/JSON, tüm özdurumlar CSV, saçılma eğrisi CSV.</li>
<li><b>Paylaşım bağlantısı</b> (Ctrl+Shift+C): ayarları içeren bir web bağlantısı panoya kopyalanır.</li>
<li>Başlıktaki • işareti kaydedilmemiş değişiklik olduğunu gösterir; Ctrl+Z / Ctrl+Y ile geri alıp yineleyebilirsiniz.</li>
</ul>

<h2 id="cli">7. Komut satırı</h2>
<p><b>Araçlar → Komut satırı</b> (Ctrl+Shift+K) qwell komutlarını bu pencerede çalıştırır; “Geçerli ayarları kullan” açıkken komut
penceredeki ayarlarla çalışır. Terminalde aynı komutlar <code>qwell</code> ya da kısa adıyla <code>qw</code> olarak vardır;
masaüstü penceresi <code>qwell-gui</code> ile açılır.</p>
""",
    "en": """
<h1>qwell user guide</h1>
<p>qwell computes and draws the stationary states of a particle trapped between two infinite walls. The settings are on the
left, the plot in the middle and the level ladder on the right. After every change the solution is worked out again.</p>

<h2 id="well">1. The well and the search</h2>
<ul>
<li><b>Energy E</b>: where the search starts. A negative value is taken as its absolute value.</li>
<li><b>Left / right wall</b> (Lo, Ls): positions of the infinite walls; Ls must be above Lo.</li>
<li><b>Mass exponent</b>: m = 10<sup>n</sup>, in units where ħ = 1.</li>
<li><b>Vary</b>: <i>Energy</i> searches for an eigenvalue; <i>Phi(1)</i> keeps the energy fixed, shoots ψ and shows ψ(Ls)/ψ<sub>max</sub>.</li>
<li><b>Direction</b>: <i>Increase</i> finds the first level above E, <i>Decrease</i> the closest level below it.</li>
<li><b>Precision</b> 1/2/3: bisection tolerance 10<sup>−6</sup>, 10<sup>−9</sup>, 10<sup>−12</sup>.</li>
<li><b>Find the function</b> (F5): drops the selection and searches again from E.</li>
</ul>

<h2 id="potentials">2. Potentials</h2>
<ul>
<li><b>Blocks</b>: height V on [x₀, xₛ). With <b>V₂</b> filled in, the block is a linear ramp from V to V₂; empty, it stays flat.</li>
<li><b>Delta potentials</b>: S·δ(x − x₀). They put a jump of 2mS·ψ(x₀) into the slope and are drawn as arrows.</li>
<li><b>Draw by hand</b> (Ctrl+D): drag across the plot to draw V(x); when you let go it becomes blocks of 100 slices. Deltas are kept.</li>
<li><b>Periodic</b>: the pattern from Lo to the right edge of the last block tiles the well (Kronig–Penney).</li>
<li>The <b>Examples</b> menu holds ten ready-made set-ups (Ctrl+Alt+1 … Ctrl+Alt+0).</li>
</ul>

<h2 id="view">3. Levels and views</h2>
<ul>
<li><b>Energy diagram</b> (Ctrl+1): each ψₙ on its own energy line. <b>Raw ψ(x)</b> (Ctrl+2): one scaled curve.</li>
<li><b>Level ladder</b>: click a level to select it; Ctrl+↑ / Ctrl+↓ (or ↑/↓ with the plot focused) step through levels.</li>
<li><b>All levels</b> (Ctrl+L): every computed eigenstate drawn together.</li>
<li>The shaded area is classically forbidden (V &gt; E). <i>Probability in forbidden region</i> is the share found there: tunnelling.</li>
<li>In an empty well the analytic E<sub>n</sub> = n²π²/(2mL²) and the relative error are shown next to the numerical value.</li>
</ul>

<h2 id="time">4. Time evolution and wave packets</h2>
<ul>
<li>Shift-click two or more levels on the ladder; Ctrl+Space plays |Ψ(x,t)|² and Re Ψ.</li>
<li><b>Wave packet</b> (Ctrl+P): a Gaussian packet with x₀, σ and k₀ is written in the first 40 eigenstates and moves in time.
In the empty well it comes back whole after 2π/E₁.</li>
</ul>

<h2 id="scatter">5. Scattering</h2>
<p>The <b>Scattering panel</b> (Ctrl+K) takes the walls away: V(x) stays only on [Lo, Ls], and the transmitted (T) and reflected (R)
parts of a wave coming from the left are drawn against energy. T + R = 1; the barrier and delta results match their formulas.</p>

<h2 id="files">6. Files</h2>
<ul>
<li><b>Save</b> (Ctrl+S) / <b>Save As</b> (Ctrl+Shift+S): the settings are written as JSON. The same file opens in the web app and on the
command line (<code>qwell levels --config file.json</code>).</li>
<li><b>Export</b>: the selected ψ as CSV, the plot as PNG, the spectrum as CSV/JSON, all eigenstates as CSV, the scattering curve as CSV.</li>
<li><b>Share link</b> (Ctrl+Shift+C): a web link carrying the settings is copied to the clipboard.</li>
<li>A • in the title means unsaved changes; Ctrl+Z / Ctrl+Y undo and redo them.</li>
</ul>

<h2 id="cli">7. Command line</h2>
<p><b>Tools → Command line</b> (Ctrl+Shift+K) runs qwell commands in this window; with “Use the current settings” ticked they run with the
window’s settings. In a terminal the same commands are <code>qwell</code>, or <code>qw</code> for short; the desktop window opens with
<code>qwell-gui</code>.</p>
""",
}


def _settings():
    from PySide6.QtCore import QSettings

    return QSettings("Bayram Kotan", "qwell")


def _version_tuple(v: str):
    out = []
    for part in v.split("."):
        digits = "".join(ch for ch in part if ch.isdigit())
        out.append(int(digits) if digits else 0)
    return tuple(out)


def run(fragment: str = "", path: str | None = None) -> int:
    try:
        from PySide6.QtCore import QUrl  # noqa: F401
        from PySide6.QtWebEngineWidgets import QWebEngineView  # noqa: F401
    except ImportError as exc:  # Qt WebEngine missing: fall back to the browser
        print(f"qwell: desktop window unavailable ({exc}); opening the browser instead.")
        from .server import serve_and_open

        return serve_and_open(fragment)

    from PySide6.QtGui import QIcon
    from PySide6.QtWidgets import QApplication, QMessageBox

    app = QApplication.instance() or QApplication(sys.argv)
    app.setApplicationName("qwell")
    app.setApplicationDisplayName("qwell")
    app.setApplicationVersion(__version__)
    app.setOrganizationName("Bayram Kotan")
    app.setDesktopFileName("qwell")
    icon_path = web_root() / "icon-512.png"
    if not icon_path.is_file():
        icon_path = web_root() / "favicon.svg"
    if icon_path.is_file():
        app.setWindowIcon(QIcon(str(icon_path)))

    lang = str(_settings().value("lang", "tr"))
    if not web_available():
        QMessageBox.warning(None, "qwell", T.get(lang, T["tr"])["noWeb"].format(url=LIVE_URL))
        return 1

    server, url = start_server()
    window = _build_window(url, fragment, path)
    window.show()
    code = app.exec()
    server.shutdown()
    return code


def _build_window(url: str, fragment: str, path: str | None):
    from PySide6.QtCore import QTimer, QUrl, Qt, Signal, QObject
    from PySide6.QtGui import QAction, QActionGroup, QDesktopServices, QFont, QKeySequence, QGuiApplication
    from PySide6.QtWebEngineCore import QWebEnginePage
    from PySide6.QtWebEngineWidgets import QWebEngineView
    from PySide6.QtWidgets import (
        QCheckBox,
        QDialog,
        QDialogButtonBox,
        QFileDialog,
        QHBoxLayout,
        QHeaderView,
        QLabel,
        QLineEdit,
        QMainWindow,
        QMessageBox,
        QPlainTextEdit,
        QPushButton,
        QTableWidget,
        QTableWidgetItem,
        QTextBrowser,
        QVBoxLayout,
    )

    class Bridge(QObject):
        update_result = Signal(str)

    class ConsoleLine(QLineEdit):
        def __init__(self, history):
            super().__init__()
            self.history = history
            self.pos = 0

        def keyPressEvent(self, e):
            if e.key() in (Qt.Key_Up, Qt.Key_Down) and self.history:
                self.pos = max(0, min(len(self.history), self.pos + (-1 if e.key() == Qt.Key_Up else 1)))
                self.setText(self.history[self.pos] if self.pos < len(self.history) else "")
                return
            super().keyPressEvent(e)

    class Window(QMainWindow):
        def __init__(self):
            super().__init__()
            self.settings = _settings()
            self.lang = str(self.settings.value("lang", "tr"))
            if self.lang not in T:
                self.lang = "tr"
            self.theme = str(self.settings.value("theme", "paper"))
            self.path = None
            self.saved_json = None
            self.config_json = None
            self.state = {}
            self.history = []
            self.hindex = -1
            self.expect = None
            self.mark_clean = False
            self.ready = False
            self.pending_path = path
            self.console = None
            self.console_history = []
            self.base_url = url
            self.bridge = Bridge()
            self.bridge.update_result.connect(self._show_update)

            self.view = QWebEngineView(self)
            self.setCentralWidget(self.view)
            self.view.page().profile().downloadRequested.connect(self._on_download)
            self.view.load(QUrl(url + "?desktop=1" + fragment))
            zoom = float(self.settings.value("zoom", 1.0))
            self.view.setZoomFactor(zoom)

            self.status_left = QLabel()
            self.status_right = QLabel()
            self.statusBar().addWidget(self.status_left, 1)
            self.statusBar().addPermanentWidget(self.status_right)

            self.actions = {}
            self._make_actions()
            self._make_menus()
            self._retranslate()

            geo = self.settings.value("geometry")
            if geo is not None:
                self.restoreGeometry(geo)
            else:
                self.resize(1440, 940)

            self.timer = QTimer(self)
            self.timer.timeout.connect(self._poll)
            self.timer.start(350)
            self.statusBar().showMessage(self.t("loading"))

        # ── helpers ──
        def t(self, key):
            return T[self.lang].get(key, T["en"].get(key, key))

        def js(self, code, callback=None):
            page = self.view.page()
            if callback is None:
                page.runJavaScript(code, 0)
            else:
                page.runJavaScript(code, 0, callback)

        def api(self, call, callback=None):
            self.js(f"window.qwellApi && window.qwellApi.{call}", callback)

        def act(self, key, slot, shortcut=None, checkable=False):
            a = QAction(self)
            a.setCheckable(checkable)
            if shortcut is not None:
                if isinstance(shortcut, (list, tuple)):
                    a.setShortcuts([QKeySequence(s) for s in shortcut])
                else:
                    a.setShortcut(QKeySequence(shortcut))
            a.triggered.connect(slot)
            self.actions[key] = a
            return a

        # ── actions and menus ──
        def _make_actions(self):
            K = QKeySequence.StandardKey
            self.act("new", self.file_new, K.New)
            self.act("open", lambda: self.file_open(), K.Open)
            self.act("save", self.file_save, K.Save)
            self.act("saveAs", self.file_save_as, "Ctrl+Shift+S")
            self.act("exportCsv", lambda: self.api("exportCsv()"), "Ctrl+E")
            self.act("exportPng", lambda: self.api("exportPng()"), "Ctrl+Shift+E")
            self.act("exportLevelsCsv", lambda: self.export_cli(["export", "--what", "levels", "--format", "csv"], "quantum-levels.csv"))
            self.act("exportLevelsJson", lambda: self.export_cli(["export", "--what", "levels", "--format", "json"], "quantum-levels.json"))
            self.act("exportStates", lambda: self.export_cli(["export", "--what", "states", "--format", "csv"], "quantum-states.csv"))
            self.act("exportScatter", lambda: self.export_cli(["scatter", "--count", "400"], "quantum-scattering.csv"))
            self.act("copyLink", self.copy_link, "Ctrl+Shift+C")
            self.act("openBrowser", self.open_browser, "Ctrl+Shift+B")
            self.act("quit", self.close, K.Quit)
            self.act("undo", self.undo, K.Undo)
            self.act("redo", self.redo, [QKeySequence(K.Redo), QKeySequence("Ctrl+Y")])
            self.act("cut", lambda: self.view.page().triggerAction(QWebEnginePage.WebAction.Cut))
            self.act("copy", lambda: self.view.page().triggerAction(QWebEnginePage.WebAction.Copy))
            self.act("paste", lambda: self.view.page().triggerAction(QWebEnginePage.WebAction.Paste))
            self.act("selectAll", lambda: self.view.page().triggerAction(QWebEnginePage.WebAction.SelectAll))
            self.act("reset", lambda: self.api("newConfig()"), "Ctrl+Shift+R")
            self.act("clearBlocks", lambda: self.api("set({blocks: []})"))
            self.act("clearDeltas", lambda: self.api("set({deltas: []})"))
            self.act("periodic", lambda c: self.api(f"set({{periodic: {str(c).lower()}}})"), checkable=True)
            self.act("diagram", lambda: self.api("set({view: 'diagram'})"), "Ctrl+1", checkable=True)
            self.act("raw", lambda: self.api("set({view: 'raw'})"), "Ctrl+2", checkable=True)
            g = QActionGroup(self)
            g.addAction(self.actions["diagram"])
            g.addAction(self.actions["raw"])
            self.act("showAll", lambda c: self.api(f"set({{showAll: {str(c).lower()}}})"), "Ctrl+L", checkable=True)
            self.act("line", lambda: self.api("set({drawMode: 'line'})"), checkable=True)
            self.act("points", lambda: self.api("set({drawMode: 'points'})"), checkable=True)
            g = QActionGroup(self)
            g.addAction(self.actions["line"])
            g.addAction(self.actions["points"])
            self.act("paper", lambda: self.set_theme("paper"), checkable=True)
            self.act("board", lambda: self.set_theme("board"), checkable=True)
            g = QActionGroup(self)
            g.addAction(self.actions["paper"])
            g.addAction(self.actions["board"])
            self.act("toggleTheme", lambda: self.set_theme("board" if self.theme == "paper" else "paper"), "Ctrl+T")
            self.act("langTr", lambda: self.set_lang("tr"), checkable=True)
            self.act("langEn", lambda: self.set_lang("en"), checkable=True)
            g = QActionGroup(self)
            g.addAction(self.actions["langTr"])
            g.addAction(self.actions["langEn"])
            self.act("zoomIn", lambda: self.zoom(1.1), [QKeySequence(K.ZoomIn), QKeySequence("Ctrl+=")])
            self.act("zoomOut", lambda: self.zoom(1 / 1.1), K.ZoomOut)
            self.act("zoomReset", lambda: self.zoom(None), "Ctrl+0")
            self.act("fullScreen", self.toggle_full_screen, ["F11", "Ctrl+Meta+F"], checkable=True)
            self.act("find", lambda: self.api("find()"), ["F5", "Ctrl+Return"])
            self.act("nextLevel", lambda: self.api("level(1)"), ["Ctrl+Up", "PgUp"])
            self.act("prevLevel", lambda: self.api("level(-1)"), ["Ctrl+Down", "PgDown"])
            self.act("play", lambda: self.api("togglePlay()"), "Ctrl+Space")
            self.act("stop", lambda: self.api("stopEvolution()"), "Ctrl+Shift+Space")
            self.act("packet", lambda: self.api("startPacket()"), "Ctrl+P")
            self.act("scatter", lambda: self.api("toggleScatter()"), "Ctrl+K", checkable=True)
            self.act("draw", lambda: self.api("toggleDraw()"), "Ctrl+D", checkable=True)
            self.act("phi", lambda: self.api("togglePhi()"), "Ctrl+G", checkable=True)
            self.act("console", self.show_console, ["Ctrl+Shift+K", "Ctrl+`"])
            self.act("guide", lambda: self.show_text(self.t("guide"), GUIDE[self.lang]), K.HelpContents)
            self.act("shortcuts", self.show_shortcuts, "Ctrl+/")
            self.act("cliHelp", self.show_cli_help)
            self.act("website", lambda: QDesktopServices.openUrl(QUrl(LIVE_URL)))
            self.act("github", lambda: QDesktopServices.openUrl(QUrl(REPO_URL)))
            self.act("changelog", lambda: QDesktopServices.openUrl(QUrl(CHANGELOG_URL)))
            self.act("issue", lambda: QDesktopServices.openUrl(QUrl(ISSUES_URL)))
            self.act("updates", self.check_updates)
            self.act("about", self.show_about)
            self.actions["about"].setMenuRole(QAction.MenuRole.AboutRole)
            self.actions["quit"].setMenuRole(QAction.MenuRole.QuitRole)
            keys = ["Ctrl+Alt+1", "Ctrl+Alt+2", "Ctrl+Alt+3", "Ctrl+Alt+4", "Ctrl+Alt+5",
                    "Ctrl+Alt+6", "Ctrl+Alt+7", "Ctrl+Alt+8", "Ctrl+Alt+9", "Ctrl+Alt+0"]
            for k, key in zip(PRESET_KEYS, keys):
                self.act("preset:" + k, lambda _=False, k=k: self.api(f"preset('{k}')"), key)

        def _make_menus(self):
            mb = self.menuBar()
            a = self.actions
            self.menus = {}

            def menu(key, parent=mb):
                m = parent.addMenu("")
                self.menus[key] = m
                return m

            m = menu("file")
            m.addActions([a["new"], a["open"]])
            self.recent_menu = menu("recent", m)
            self.recent_menu.aboutToShow.connect(self._fill_recent)
            m.addSeparator()
            m.addActions([a["save"], a["saveAs"]])
            e = menu("export", m)
            e.addActions([a["exportCsv"], a["exportPng"]])
            e.addSeparator()
            e.addActions([a["exportLevelsCsv"], a["exportLevelsJson"], a["exportStates"], a["exportScatter"]])
            m.addSeparator()
            m.addActions([a["copyLink"], a["openBrowser"]])
            m.addSeparator()
            m.addAction(a["quit"])

            m = menu("edit")
            m.addActions([a["undo"], a["redo"]])
            m.addSeparator()
            m.addActions([a["cut"], a["copy"], a["paste"], a["selectAll"]])
            m.addSeparator()
            m.addActions([a["clearBlocks"], a["clearDeltas"], a["periodic"]])
            m.addSeparator()
            m.addAction(a["reset"])

            m = menu("view")
            m.addActions([a["diagram"], a["raw"]])
            m.addSeparator()
            m.addAction(a["showAll"])
            d = menu("drawStyle", m)
            d.addActions([a["line"], a["points"]])
            m.addSeparator()
            th = menu("theme", m)
            th.addActions([a["paper"], a["board"]])
            th.addSeparator()
            th.addAction(a["toggleTheme"])
            lg = menu("language", m)
            lg.addActions([a["langTr"], a["langEn"]])
            m.addSeparator()
            m.addActions([a["zoomIn"], a["zoomOut"], a["zoomReset"]])
            m.addSeparator()
            m.addAction(a["fullScreen"])

            m = menu("examples")
            for k in PRESET_KEYS:
                m.addAction(a["preset:" + k])

            m = menu("tools")
            m.addAction(a["find"])
            m.addActions([a["nextLevel"], a["prevLevel"]])
            m.addSeparator()
            m.addActions([a["play"], a["stop"], a["packet"]])
            m.addSeparator()
            m.addActions([a["scatter"], a["draw"], a["phi"]])
            m.addSeparator()
            m.addAction(a["console"])

            m = menu("help")
            m.addActions([a["guide"], a["shortcuts"], a["cliHelp"]])
            m.addSeparator()
            m.addActions([a["website"], a["github"], a["changelog"], a["issue"]])
            m.addSeparator()
            m.addActions([a["updates"], a["about"]])

        def _retranslate(self):
            for key, m in self.menus.items():
                m.setTitle(self.t(key))
            for key, a in self.actions.items():
                if key.startswith("preset:"):
                    a.setText(self.t("presetNames")[key[7:]])
                elif key == "langTr":
                    a.setText("Türkçe")
                elif key == "langEn":
                    a.setText("English")
                elif key == "toggleTheme":
                    a.setText(f"{self.t('paper')} ⇄ {self.t('board')}")
                else:
                    a.setText(self.t(key))
            self.actions["langTr"].setChecked(self.lang == "tr")
            self.actions["langEn"].setChecked(self.lang == "en")
            self.actions["paper"].setChecked(self.theme == "paper")
            self.actions["board"].setChecked(self.theme == "board")
            self._update_title()

        # ── polling the page: dirty state, undo history, menu checks, status ──
        def _poll(self):
            self.js(
                "window.qwellApi ? JSON.stringify({c: window.qwellApi.getConfigJson(), s: window.qwellApi.state()}) : null",
                self._on_poll,
            )

        def _on_poll(self, result):
            if not result:
                return
            try:
                data = json.loads(result)
            except (TypeError, ValueError):
                return
            if not self.ready:
                self.ready = True
                self.api(f"setLang('{self.lang}')")
                self.api(f"setTheme('{self.theme}')")
                self.statusBar().clearMessage()
                if self.pending_path:
                    p, self.pending_path = self.pending_path, None
                    self.file_open(p)
            cfg = data["c"]
            self.state = data["s"] or {}
            if cfg != self.config_json:
                self.config_json = cfg
                if self.expect is not None and cfg == self.expect:
                    self.expect = None
                elif self.hindex < 0 or cfg != self.history[self.hindex]:
                    del self.history[self.hindex + 1:]
                    self.history.append(cfg)
                    if len(self.history) > MAX_UNDO:
                        del self.history[0]
                    self.hindex = len(self.history) - 1
            if self.saved_json is None or self.mark_clean:
                self.saved_json = cfg
                self.mark_clean = False
            self._sync_checks()
            self._update_title()

        def _sync_checks(self):
            s = self.state
            a = self.actions
            pairs = [("diagram", s.get("view") == "diagram"), ("raw", s.get("view") == "raw"),
                     ("showAll", bool(s.get("showAll"))), ("line", s.get("drawMode") != "points"),
                     ("points", s.get("drawMode") == "points"), ("periodic", bool(s.get("periodic"))),
                     ("scatter", bool(s.get("scatter"))), ("draw", bool(s.get("drawing"))), ("phi", bool(s.get("phi")))]
            for key, value in pairs:
                if a[key].isChecked() != value:
                    a[key].blockSignals(True)
                    a[key].setChecked(value)
                    a[key].blockSignals(False)
            a["undo"].setEnabled(self.hindex > 0)
            a["redo"].setEnabled(0 <= self.hindex < len(self.history) - 1)
            a["play"].setEnabled(bool(s.get("canPlay")))
            a["stop"].setEnabled(bool(s.get("canPlay")))
            if not s.get("ok", True):
                self.status_left.setText(self.t("badRange"))
            elif s.get("n"):
                self.status_left.setText(self.t("levelStatus").format(n=s["n"], E=f"{s['E']:.10g}"))
            elif s.get("E") is not None:
                self.status_left.setText(self.t("fixedStatus").format(E=f"{s['E']:.10g}"))
            else:
                self.status_left.setText("")

        def dirty(self):
            return self.config_json is not None and self.saved_json is not None and self.config_json != self.saved_json

        def _name(self):
            return Path(self.path).name if self.path else self.t("untitled")

        def _update_title(self):
            mark = " •" if self.dirty() else ""
            self.setWindowTitle(f"{self._name()}{mark} — qwell {__version__}")
            self.status_right.setText(f"{self._name()}{mark}   {round(self.view.zoomFactor() * 100)} %")

        # ── files ──
        def maybe_save(self):
            if not self.dirty():
                return True
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Warning)
            box.setWindowTitle(self.t("unsavedTitle"))
            box.setText(self.t("unsavedText").format(name=self._name()))
            box.setStandardButtons(QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
            box.setDefaultButton(QMessageBox.Save)
            r = box.exec()
            if r == QMessageBox.Save:
                return self.file_save()
            return r == QMessageBox.Discard

        def file_new(self):
            if not self.maybe_save():
                return
            self.api("newConfig()")
            self.path = None
            self.mark_clean = True

        def _start_dir(self):
            if self.path:
                return str(Path(self.path).parent)
            return str(self.settings.value("lastDir", str(Path.home())))

        def file_open(self, path=None):
            if path is None:
                if not self.maybe_save():
                    return
                path, _ = QFileDialog.getOpenFileName(self, self.t("open").replace("&", "").rstrip("…"), self._start_dir(), FILE_FILTER[self.lang])
                if not path:
                    return
            try:
                text = Path(path).read_text(encoding="utf-8")
            except OSError as exc:
                QMessageBox.critical(self, self.t("openFailed"), f"{path}\n\n{exc}")
                self._forget_recent(path)
                return

            def done(ok):
                if not ok:
                    QMessageBox.critical(self, self.t("openFailed"), self.t("notConfig").format(path=path))
                    return
                self.path = str(Path(path).resolve())
                self.mark_clean = True
                self._add_recent(self.path)
                self.settings.setValue("lastDir", str(Path(path).parent))
                self.statusBar().showMessage(self.t("opened").format(path=self.path), 4000)

            self.api(f"loadConfigJson({json.dumps(text)})", done)

        def _write(self, path):
            cfg = self.config_json
            if cfg is None:
                return False
            try:
                Path(path).write_text(cfg if cfg.endswith("\n") else cfg + "\n", encoding="utf-8")
            except OSError as exc:
                QMessageBox.critical(self, self.t("saveFailed"), f"{path}\n\n{exc}")
                return False
            self.path = str(Path(path).resolve())
            self.saved_json = cfg
            self._add_recent(self.path)
            self.settings.setValue("lastDir", str(Path(path).parent))
            self.statusBar().showMessage(self.t("saved").format(path=self.path), 4000)
            self._update_title()
            return True

        def file_save(self):
            if not self.path:
                return self.file_save_as()
            return self._write(self.path)

        def file_save_as(self):
            start = self.path or str(Path(self._start_dir()) / "quantum-config.json")
            path, _ = QFileDialog.getSaveFileName(self, self.t("saveAs").replace("&", "").rstrip("…"), start, FILE_FILTER[self.lang])
            if not path:
                return False
            if not Path(path).suffix:
                path += ".json"
            return self._write(path)

        def _recent(self):
            v = self.settings.value("recent", [])
            if isinstance(v, str):
                v = [v]
            return [p for p in (v or []) if p]

        def _add_recent(self, path):
            items = [path] + [p for p in self._recent() if p != path]
            self.settings.setValue("recent", items[:MAX_RECENT])

        def _forget_recent(self, path):
            self.settings.setValue("recent", [p for p in self._recent() if p != path])

        def _fill_recent(self):
            m = self.recent_menu
            m.clear()
            items = self._recent()
            if not items:
                a = m.addAction(self.t("recentNone"))
                a.setEnabled(False)
                return
            for i, p in enumerate(items):
                a = m.addAction(f"&{i + 1}  {Path(p).name}   —   {Path(p).parent}")
                a.triggered.connect(lambda _=False, p=p: self.maybe_save() and self.file_open(p))
            m.addSeparator()
            m.addAction(self.t("recentClear"), lambda: self.settings.setValue("recent", []))

        def export_cli(self, argv, suggested):
            if self.config_json is None:
                return
            start = str(Path(self._start_dir()) / suggested)
            ext = Path(suggested).suffix
            target, _ = QFileDialog.getSaveFileName(self, self.t("export").replace("&", ""), start, f"*{ext}")
            if not target:
                return
            from .cli import execute

            tmp = Path(tempfile.gettempdir()) / f"qwell-gui-{os.getpid()}.json"
            tmp.write_text(self.config_json, encoding="utf-8")
            QGuiApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                code, lines, errors = execute(argv + ["--config", str(tmp), "--out", target])
            finally:
                QGuiApplication.restoreOverrideCursor()
                tmp.unlink(missing_ok=True)
            if code == 0:
                self.statusBar().showMessage(self.t("exported").format(path=target), 5000)
            else:
                QMessageBox.critical(self, self.t("saveFailed"), "\n".join(errors))

        def _on_download(self, item):
            suggested = item.downloadFileName() or "qwell-download"
            target, _ = QFileDialog.getSaveFileName(self, self.t("export").replace("&", ""), str(Path(self._start_dir()) / suggested))
            if not target:
                item.cancel()
                return
            p = Path(target)
            item.setDownloadDirectory(str(p.parent))
            item.setDownloadFileName(p.name)
            item.accept()
            self.statusBar().showMessage(self.t("exported").format(path=target), 5000)

        def copy_link(self):
            def done(link):
                if link:
                    QGuiApplication.clipboard().setText(link)
                    self.statusBar().showMessage(self.t("linkCopied"), 4000)

            self.api("shareUrl()", done)

        def open_browser(self):
            def done(link):
                if link:
                    QDesktopServices.openUrl(QUrl(self.base_url + link[link.index("#"):] if "#" in link else self.base_url))

            self.api("shareUrl()", done)

        # ── edit ──
        def undo(self):
            if self.hindex > 0:
                self.hindex -= 1
                self.expect = self.history[self.hindex]
                self.api(f"loadConfigJson({json.dumps(self.expect)})")

        def redo(self):
            if 0 <= self.hindex < len(self.history) - 1:
                self.hindex += 1
                self.expect = self.history[self.hindex]
                self.api(f"loadConfigJson({json.dumps(self.expect)})")

        # ── view ──
        def set_theme(self, theme):
            self.theme = theme
            self.settings.setValue("theme", theme)
            self.api(f"setTheme('{theme}')")
            self._retranslate()

        def set_lang(self, lang):
            self.lang = lang
            self.settings.setValue("lang", lang)
            self.api(f"setLang('{lang}')")
            self._retranslate()

        def zoom(self, factor):
            z = 1.0 if factor is None else max(0.5, min(2.5, self.view.zoomFactor() * factor))
            self.view.setZoomFactor(z)
            self.settings.setValue("zoom", z)
            self._update_title()

        def toggle_full_screen(self):
            if self.isFullScreen():
                self.showNormal()
            else:
                self.showFullScreen()
            self.actions["fullScreen"].setChecked(self.isFullScreen())

        # ── dialogs ──
        def _dialog(self, title, width=760, height=620):
            d = QDialog(self)
            d.setWindowTitle(title)
            d.resize(width, height)
            return d, QVBoxLayout(d)

        def show_text(self, title, html):
            d, lay = self._dialog(title.replace("&", ""))
            b = QTextBrowser()
            b.setOpenExternalLinks(True)
            b.setHtml(html)
            lay.addWidget(b)
            bb = QDialogButtonBox(QDialogButtonBox.Close)
            bb.rejected.connect(d.reject)
            lay.addWidget(bb)
            d.exec()

        def show_shortcuts(self):
            rows = []
            for key, a in self.actions.items():
                seqs = [s.toString(QKeySequence.NativeText) for s in a.shortcuts() if not s.isEmpty()]
                if seqs:
                    rows.append((a.text().replace("&", ""), "   ".join(seqs)))
            rows += [("↑ / ↓", "↑ ↓"), ("Shift + " + ("seviye" if self.lang == "tr" else "level"), "Shift+Click")]
            d, lay = self._dialog(self.t("shortcuts").replace("&", ""), 620, 640)
            table = QTableWidget(len(rows), 2)
            table.setHorizontalHeaderLabels([self.t("actionCol"), self.t("shortcutCol")])
            table.verticalHeader().setVisible(False)
            table.setEditTriggers(QTableWidget.NoEditTriggers)
            for i, (name, keys) in enumerate(rows):
                table.setItem(i, 0, QTableWidgetItem(name))
                table.setItem(i, 1, QTableWidgetItem(keys))
            table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
            table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
            lay.addWidget(table)
            bb = QDialogButtonBox(QDialogButtonBox.Close)
            bb.rejected.connect(d.reject)
            lay.addWidget(bb)
            d.exec()

        def show_cli_help(self):
            from .cli import execute

            _, lines, _ = execute(["help"])
            d, lay = self._dialog(self.t("cliHelp").replace("&", ""), 820, 680)
            box = QPlainTextEdit("\n".join(lines))
            box.setReadOnly(True)
            box.setFont(QFont("monospace"))
            box.font().setStyleHint(QFont.Monospace)
            lay.addWidget(box)
            bb = QDialogButtonBox(QDialogButtonBox.Close)
            bb.rejected.connect(d.reject)
            lay.addWidget(bb)
            d.exec()

        def show_about(self):
            from PySide6 import __version__ as qt_version

            text = self.t("aboutText").format(v=__version__, repo=REPO_URL, py=platform.python_version(), qt=qt_version,
                                              os=f"{platform.system()} {platform.release()}")
            box = QMessageBox(self)
            box.setWindowTitle(self.t("about").replace("&", ""))
            box.setTextFormat(Qt.RichText)
            box.setText(text)
            box.setIconPixmap(self.windowIcon().pixmap(96, 96))
            box.exec()

        def show_console(self):
            if self.console is None:
                d, lay = self._dialog(self.t("consoleTitle"), 900, 620)
                d.setModal(False)
                hint = QLabel(self.t("consoleHint"))
                hint.setWordWrap(True)
                lay.addWidget(hint)
                out = QPlainTextEdit()
                out.setReadOnly(True)
                f = QFont("monospace")
                f.setStyleHint(QFont.Monospace)
                out.setFont(f)
                lay.addWidget(out, 1)
                row = QHBoxLayout()
                prompt = QLabel("qwell")
                prompt.setFont(f)
                line = ConsoleLine(self.console_history)
                line.setFont(f)
                run_btn = QPushButton(self.t("consoleRun"))
                clear_btn = QPushButton(self.t("consoleClear"))
                row.addWidget(prompt)
                row.addWidget(line, 1)
                row.addWidget(run_btn)
                row.addWidget(clear_btn)
                lay.addLayout(row)
                use = QCheckBox(self.t("consoleUse"))
                use.setChecked(True)
                lay.addWidget(use)

                def run_line():
                    text = line.text().strip()
                    if not text:
                        return
                    self.console_history.append(text)
                    line.pos = len(self.console_history)
                    line.clear()
                    try:
                        argv = shlex.split(text, posix=os.name != "nt")
                    except ValueError as exc:
                        out.appendPlainText(f"$ qwell {text}\n{exc}\n")
                        return
                    if argv and argv[0] in ("qwell", "qw"):
                        argv = argv[1:]
                    cmd = argv[0] if argv else ""
                    out.appendPlainText(f"$ qwell {' '.join(argv)}")
                    if cmd in ("gui", "web", "update"):
                        out.appendPlainText(self.t("consoleNo").format(cmd=cmd) + "\n")
                        return
                    tmp = None
                    if use.isChecked() and self.config_json and not any(o in argv for o in ("--config", "--preset")):
                        tmp = Path(tempfile.gettempdir()) / f"qwell-console-{os.getpid()}.json"
                        tmp.write_text(self.config_json, encoding="utf-8")
                        argv = argv + ["--config", str(tmp)]
                    from .cli import execute

                    QGuiApplication.setOverrideCursor(Qt.WaitCursor)
                    try:
                        code, lines, errors = execute(argv, default="help")
                    finally:
                        QGuiApplication.restoreOverrideCursor()
                        if tmp is not None:
                            tmp.unlink(missing_ok=True)
                    if lines:
                        out.appendPlainText("\n".join(lines))
                    if errors:
                        out.appendPlainText("\n".join(errors))
                    out.appendPlainText("")

                line.returnPressed.connect(run_line)
                run_btn.clicked.connect(run_line)
                clear_btn.clicked.connect(out.clear)
                self.console = d
                self.console_line = line
            self.console.show()
            self.console.raise_()
            self.console.activateWindow()
            self.console_line.setFocus()

        def check_updates(self):
            self.statusBar().showMessage(self.t("updChecking"))

            def worker():
                try:
                    with urllib.request.urlopen("https://pypi.org/pypi/qwell/json", timeout=10) as r:
                        latest = json.load(r)["info"]["version"]
                    self.bridge.update_result.emit(json.dumps({"latest": latest}))
                except Exception as exc:  # network, proxy, JSON
                    self.bridge.update_result.emit(json.dumps({"error": str(exc)}))

            threading.Thread(target=worker, daemon=True).start()

        def _show_update(self, payload):
            self.statusBar().clearMessage()
            data = json.loads(payload)
            box = QMessageBox(self)
            box.setWindowTitle(self.t("updTitle"))
            if "error" in data:
                box.setIcon(QMessageBox.Warning)
                box.setText(self.t("updFail").format(err=data["error"]))
                box.exec()
                return
            latest = data["latest"]
            if _version_tuple(latest) <= _version_tuple(__version__):
                box.setIcon(QMessageBox.Information)
                box.setText(self.t("updLatest").format(v=__version__))
                box.exec()
                return
            cmd = "pip install -U qwell"
            box.setIcon(QMessageBox.Information)
            box.setText(self.t("updNew").format(new=latest, old=__version__))
            box.setInformativeText(f"{self.t('updHowPip')}\n    {cmd}\n\n{self.t('updHowApp')}")
            open_btn = box.addButton(self.t("updOpen"), QMessageBox.AcceptRole)
            copy_btn = box.addButton(self.t("updCopy"), QMessageBox.ActionRole)
            box.addButton(self.t("close"), QMessageBox.RejectRole)
            box.exec()
            if box.clickedButton() is open_btn:
                QDesktopServices.openUrl(QUrl(RELEASES_URL))
            elif box.clickedButton() is copy_btn:
                QGuiApplication.clipboard().setText(cmd)

        # ── closing ──
        def closeEvent(self, e):
            if not self.maybe_save():
                e.ignore()
                return
            self.settings.setValue("geometry", self.saveGeometry())
            self.timer.stop()
            if self.console is not None:
                self.console.close()
            e.accept()

    return Window()


def main(argv=None) -> int:
    """``qwell-gui [FILE.json] [settings options]``: the desktop app."""
    argv = sys.argv[1:] if argv is None else list(argv)
    if any(a in ("-h", "--help") for a in argv):
        print("usage: qwell-gui [FILE.json] [--preset NAME] [-E X] [--lo X] [--ls X] [--mass N] [--block V:X0:XS[:V2]] "
              "[--delta S:X] [--periodic] [--precision 1|2|3]")
        print("Opens the qwell desktop app; FILE.json is a settings file saved by the app or the web app.")
        return 0
    if any(a in ("-v", "-V", "--version", "--Version") for a in argv):
        print(f"qwell-gui {__version__}")
        return 0
    path = None
    rest = []
    for a in argv:
        if path is None and not a.startswith("-") and a.lower().endswith(".json"):
            path = a
        else:
            rest.append(a)
    fragment = ""
    if rest:
        from .cli import UsageError, build_config, parse_args, settings_fragment

        try:
            pre = parse_args(rest)
            if pre["command"] is not None:
                raise UsageError(f"unexpected argument {pre['command']}")
            build_config(pre)
            fragment = settings_fragment(pre)
        except Exception as exc:  # UsageError / RunError
            print(f"qwell-gui: {exc}", file=sys.stderr)
            return 2
    return run(fragment, path)


if __name__ == "__main__":
    raise SystemExit(main())
