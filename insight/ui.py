"""Excel Insight - a simple dashboard widget for the Windows desktop (PySide6).

Drop an Excel file on it: Claude designs a small management dashboard (title, headline numbers,
ranked bars) and the widget shows it on the desktop. Every number is calculated from the file.
Right-click for everything else: Ask AI to change it, open another file, keep on top, sign-in...

A design is remembered per set of columns, so tomorrow's dump of the same report shows
instantly with fresh numbers and no Claude call.
"""
from __future__ import annotations

import json
import os
import random
import sys
import tempfile
import threading
import uuid
from datetime import datetime, timedelta
from pathlib import Path

from PySide6.QtCore import QFileSystemWatcher, QObject, QPoint, QSettings, Qt, QTimer, Signal
from PySide6.QtGui import QAction, QActionGroup, QColor, QFont, QIcon, QPainter
from PySide6.QtWidgets import (QApplication, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QInputDialog, QLabel, QMenu,
                               QMessageBox, QPushButton, QSizePolicy, QSystemTrayIcon, QVBoxLayout, QWidget)

from . import claude_cli
from .engine import Dataset, auto_spec, dashboard, fmt_num, read_workbook, signature
from .prompts import CHANGE, DESIGN, SYSTEM

APP = "Excel Insight"
HERE = Path(__file__).resolve().parent
FILE_TYPES = (".xlsx", ".xlsm", ".xls", ".csv", ".tsv")
WORK = Path(tempfile.gettempdir()) / "ExcelInsight"
DATA = Path(os.environ.get("APPDATA") or Path.home()) / "ExcelInsight"
DESIGNS = DATA / "designs.json"

BG, TILE, BORDER, INK, MUT, BAR, OTHERS = "#1f2125", "#2a2d33", "#34373e", "#e9e9e9", "#9aa0a8", "#2f7de1", "#7d828b"
QSS = f"""
* {{ font-family: 'Segoe UI'; color: {INK}; }}
#card {{ background: {BG}; border: 1px solid {BORDER}; border-radius: 10px; }}
#title {{ font-size: 11pt; font-weight: 600; }}
#x {{ border: 0; background: transparent; color: {MUT}; font-size: 11pt; padding: 0 4px; }}
#x:hover {{ color: {INK}; }}
#tile {{ background: {TILE}; border-radius: 4px; }}
#tl {{ color: {MUT}; font-size: 8pt; }}
#tv {{ font-size: 14pt; font-weight: 600; }}
#sec {{ color: {MUT}; font-size: 8.5pt; }}
#bn {{ font-size: 8.5pt; }} #bv {{ font-size: 8.5pt; color: {INK}; }}
#foot {{ color: {MUT}; font-size: 7.5pt; }}
#drop {{ color: {MUT}; font-size: 10pt; border: 1.5px dashed #555a62; border-radius: 8px; padding: 26px 10px; }}
#drop[over="true"] {{ border-color: {BAR}; color: {INK}; }}
QMenu {{ background: #2a2d33; border: 1px solid {BORDER}; padding: 4px; }}
QMenu::item {{ padding: 6px 22px 6px 22px; }}
QMenu::item:selected {{ background: #3a3e45; }}
QMenu::separator {{ height: 1px; background: {BORDER}; margin: 4px 8px; }}
"""


def icon() -> QIcon:
    return QIcon(str(HERE / "icon.png"))


def settings() -> QSettings:
    return QSettings("ExcelInsight", "Widget")


# ---------------------------------------------------------------------------- saved designs
def load_designs() -> dict:
    try:
        return json.loads(DESIGNS.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def save_design(sig: str, spec: dict) -> None:
    DATA.mkdir(parents=True, exist_ok=True)
    d = load_designs()
    d[sig] = spec
    DESIGNS.write_text(json.dumps(d, indent=1), encoding="utf-8")


# ---------------------------------------------------------------------------- start with Windows
def set_autostart(on: bool) -> None:
    if sys.platform != "win32":
        return
    import winreg
    key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Run", 0, winreg.KEY_SET_VALUE)
    try:
        if on:
            pyw = Path(sys.executable).with_name("pythonw.exe")
            cmd = f'"{sys.executable}"' if getattr(sys, "frozen", False) else f'"{pyw if pyw.exists() else sys.executable}" "{HERE.parent / "excel_insight.py"}"'
            winreg.SetValueEx(key, "ExcelInsight", 0, winreg.REG_SZ, cmd)
        else:
            try:
                winreg.DeleteValue(key, "ExcelInsight")
            except FileNotFoundError:
                pass
    finally:
        winreg.CloseKey(key)


# ---------------------------------------------------------------------------- sample file
def make_sample() -> Path:
    import openpyxl
    WORK.mkdir(parents=True, exist_ok=True)
    path = WORK / "Sample_Sales_2026.xlsx"
    if path.exists():
        return path
    rnd = random.Random(7)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["Order ID", "Order Date", "Region", "Product", "Salesperson", "Units", "Unit Price", "Revenue", "Cost"])
    products = [("Engine kit", 42000), ("E-scooter", 89000), ("Spare parts", 3500), ("Power tiller", 61000), ("Service plan", 8000)]
    rows = []
    for _ in range(600):
        d = datetime(2026, 1, 1) + timedelta(days=rnd.randrange(350))
        region = rnd.choice(["North", "South", "East", "West"])
        p, price = rnd.choice(products)
        units = 1 + int(rnd.random() * (40 if price < 10000 else 8) * (1 + d.month / 14))
        up = round(price * (0.9 + rnd.random() * 0.2))
        rev = units * up
        rows.append([d, region, p, rnd.choice(["Asha", "Rohit", "Meera", "Kabir", "Ishaan", "Neha"]), units, up, rev,
                     round(rev * (0.55 + rnd.random() * 0.25 + (0.08 if region == "East" else 0)))])
    rows.sort(key=lambda r: r[0])
    for i, r in enumerate(rows):
        ws.append([f"SO-{10001 + i}"] + r)
    wb.save(path)
    return path


# ---------------------------------------------------------------------------- pieces of the card
class Bar(QWidget):
    def __init__(self, frac: float, grey: bool):
        super().__init__()
        self.frac, self.grey = max(0.0, min(1.0, frac)), grey
        self.setFixedHeight(12)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

    def paintEvent(self, _):
        p = QPainter(self)
        w = max(2, int(self.width() * self.frac))
        p.fillRect(0, 0, w, self.height(), QColor(OTHERS if self.grey else BAR))


def tile(label: str, value: str) -> QFrame:
    f = QFrame()
    f.setObjectName("tile")
    lay = QVBoxLayout(f)
    lay.setContentsMargins(10, 7, 10, 8)
    lay.setSpacing(1)
    lab, val = QLabel(label), QLabel(value)
    lab.setObjectName("tl")
    val.setObjectName("tv")
    lab.setToolTip(label)
    val.setToolTip(f"{label}: {value}")
    lay.addWidget(lab)
    lay.addWidget(val)
    return f


def elide(text: str, n: int) -> str:
    return text if len(text) <= n else text[: n - 1] + "…"


class Bridge(QObject):
    status = Signal(str)
    done = Signal(dict)


# ---------------------------------------------------------------------------- the widget
class Card(QWidget):
    W = 380

    def __init__(self, app: QApplication):
        super().__init__(None, Qt.FramelessWindowHint | Qt.Tool)
        self.app = app
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setAcceptDrops(True)
        self.setWindowTitle(APP)
        self.setWindowIcon(icon())
        self.setStyleSheet(QSS)
        self.setFixedWidth(self.W)
        self._drag: QPoint | None = None

        self.file: Path | None = None
        self.sheet: str | None = None
        self.ds: Dataset | None = None
        self.spec: dict | None = None
        self.by_claude = False
        self.busy = False
        self.status_text = ""
        self.claude = claude_cli.find_claude()
        self.run: claude_cli.ClaudeRun | None = None

        self.bridge = Bridge()
        self.bridge.status.connect(self._on_status)
        self.bridge.done.connect(self._on_done)
        self.watcher = QFileSystemWatcher(self)
        self.watcher.fileChanged.connect(lambda _: QTimer.singleShot(1500, self.refresh))

        outer = QVBoxLayout(self)
        outer.setContentsMargins(6, 6, 6, 6)
        self.cardf = QFrame()
        self.cardf.setObjectName("card")
        outer.addWidget(self.cardf)
        self.body = QVBoxLayout(self.cardf)
        self.body.setContentsMargins(14, 10, 14, 10)
        self.body.setSpacing(8)

        self.pinned = settings().value("pinned", True, type=bool)
        self.setWindowFlag(Qt.WindowStaysOnTopHint, self.pinned)
        self.render_empty()
        pos = settings().value("pos")
        if isinstance(pos, QPoint):
            self.move(pos)
        else:
            g = QApplication.primaryScreen().availableGeometry()
            self.move(g.right() - self.W - 20, g.top() + 60)

    # ---------------- drawing the card
    def clear(self):
        while self.body.count():
            item = self.body.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
            elif item.layout():
                self._clear_layout(item.layout())

    def _clear_layout(self, lay):
        while lay.count():
            it = lay.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
            elif it.layout():
                self._clear_layout(it.layout())

    def header(self, text: str):
        row = QHBoxLayout()
        t = QLabel(text)
        t.setObjectName("title")
        t.setWordWrap(True)
        row.addWidget(t, 1)
        x = QPushButton("✕")
        x.setObjectName("x")
        x.setToolTip("Hide (click the tray icon to bring it back)")
        x.clicked.connect(self.hide)
        row.addWidget(x, 0, Qt.AlignTop)
        self.body.addLayout(row)

    def foot(self, lines: list[str]):
        f = QLabel("\n".join(lines))
        f.setObjectName("foot")
        f.setWordWrap(True)
        self.body.addWidget(f)

    def fit(self):
        self.adjustSize()
        QTimer.singleShot(0, self.adjustSize)

    def render_empty(self, note: str = ""):
        self.clear()
        self.header(APP)
        self.drop = QLabel("Drop an Excel or CSV file here\nto get a management dashboard")
        self.drop.setObjectName("drop")
        self.drop.setAlignment(Qt.AlignCenter)
        self.body.addWidget(self.drop)
        self.foot([note or "Right-click for options · or try the sample from the menu"])
        self.fit()

    def render(self):
        if not self.ds or not self.spec:
            return self.render_empty()
        try:
            d = dashboard(self.ds, self.spec)
        except ValueError as e:  # e.g. a column was renamed in a new dump
            self.spec, self.by_claude = auto_spec(self.ds), False
            self.status_text = f"Saved design did not fit this file ({e}). Right-click → Redesign with AI."
            d = dashboard(self.ds, self.spec)
        self.drop = None
        self.clear()
        self.header(d["title"])
        grid = QGridLayout()
        grid.setSpacing(6)
        for i, t in enumerate(d["tiles"]):
            grid.addWidget(tile(t["label"], t["text"]), i // 2, i % 2)
        self.body.addLayout(grid)
        for s in d["sections"]:
            if not s["rows"]:
                continue
            h = QLabel(s["title"])
            h.setObjectName("sec")
            self.body.addWidget(h)
            g = QGridLayout()
            g.setHorizontalSpacing(8)
            g.setVerticalSpacing(3)
            mx = max([abs(r["value"]) for r in s["rows"] if isinstance(r["value"], (int, float)) and r["value"] is not None] + [1e-9])
            for i, r in enumerate(s["rows"]):
                n = QLabel(elide(r["name"], 16))
                n.setObjectName("bn")
                n.setToolTip(f"{r['name']}: {r['text']}")
                n.setFixedWidth(100)
                v = QLabel(r["text"])
                v.setObjectName("bv")
                v.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
                val = r["value"] if isinstance(r["value"], (int, float)) else 0
                g.addWidget(n, i, 0)
                g.addWidget(Bar(abs(val or 0) / mx, r["others"]), i, 1)
                g.addWidget(v, i, 2)
            g.setColumnStretch(1, 1)
            self.body.addLayout(g)
        saved = datetime.fromtimestamp(self.file.stat().st_mtime).strftime("%d %b %H:%M") if self.file and self.file.exists() else ""
        line1 = f"{self.file.name if self.file else ''} · {fmt_num(self.ds.n, 0)} rows" + (f" · saved {saved}" if saved else "")
        if self.busy:
            line2 = self.status_text or "Claude is designing your dashboard…"
        elif self.status_text:
            line2 = self.status_text
        elif self.by_claude:
            line2 = "Dashboard designed by Claude – right-click → Ask AI to change it"
        else:
            line2 = "Quick view – right-click → Design with AI"
        self.foot([line1, line2])
        self.fit()

    # ---------------- files
    def load(self, path: Path, sheet: str | None = None, design: bool = True):
        try:
            wb = read_workbook(path)
        except Exception as ex:  # any problem reading the file is shown on the card
            self.render_empty(f"Could not read {Path(path).name}: {ex}")
            return
        sheet = sheet if sheet in wb["sheets"] else wb["best"]
        if self.file and str(self.file) in self.watcher.files():
            self.watcher.removePath(str(self.file))
        self.file, self.sheet = Path(path), sheet
        self.watcher.addPath(str(self.file))
        self.ds = Dataset(wb["sheets"][sheet], self.file.name, sheet)
        settings().setValue("last_file", str(self.file))
        settings().setValue("last_sheet", sheet)
        self.status_text = ""
        saved = load_designs().get(signature(self.ds))
        if saved:
            self.spec, self.by_claude = saved, True
            self.render()
        else:
            self.spec, self.by_claude = auto_spec(self.ds), False
            self.render()
            if design:
                self.design()

    def refresh(self):
        if self.file and self.file.exists():
            if str(self.file) not in self.watcher.files():
                self.watcher.addPath(str(self.file))
            spec, by = self.spec, self.by_claude
            try:
                wb = read_workbook(self.file)
                self.ds = Dataset(wb["sheets"].get(self.sheet) or wb["sheets"][wb["best"]], self.file.name, self.sheet)
            except Exception as ex:  # the file may be half-saved or locked by Excel; try again later
                self.status_text = f"Could not refresh: {ex}"
            self.spec, self.by_claude = spec, by
            self.render()

    def choose_file(self):
        f, _ = QFileDialog.getOpenFileName(self, "Open a spreadsheet", str(Path.home()), "Spreadsheets (*.xlsx *.xlsm *.xls *.csv *.tsv)")
        if f:
            self.load(Path(f))

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls() and any(u.toLocalFile().lower().endswith(FILE_TYPES) for u in e.mimeData().urls()):
            e.acceptProposedAction()
            if self.drop:
                self.drop.setProperty("over", "true")
                self.drop.style().polish(self.drop)

    def dragLeaveEvent(self, _):
        if self.drop:
            self.drop.setProperty("over", "false")
            self.drop.style().polish(self.drop)

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            p = u.toLocalFile()
            if p.lower().endswith(FILE_TYPES):
                self.load(Path(p))
                return

    # ---------------- Claude
    def claude_ready(self) -> bool:
        self.claude = self.claude or claude_cli.find_claude()
        if not self.claude:
            box = QMessageBox(self)
            box.setWindowTitle(APP)
            box.setText("Claude Code is needed to design dashboards.\n\nOpen PowerShell and run:\n"
                        "irm https://claude.ai/install.ps1 | iex\n\nThen restart Excel Insight.")
            copy = box.addButton("Copy command", QMessageBox.AcceptRole)
            box.addButton(QMessageBox.Close)
            box.exec()
            if box.clickedButton() is copy:
                QApplication.clipboard().setText("irm https://claude.ai/install.ps1 | iex")
            return False
        if not claude_cli.auth_status(self.claude).get("loggedIn"):
            r = QMessageBox.question(self, APP, "Sign in to Claude to let it design your dashboards.\n\n"
                                     "A window will open and your browser will ask you to log in (one time only).\n\nSign in now?")
            if r == QMessageBox.Yes:
                claude_cli.open_login(self.claude)
                self.status_text = "Finish signing in in the browser, then right-click → Design with AI."
                self.render() if self.ds else self.render_empty(self.status_text)
            return False
        return True

    def design(self, request: str | None = None):
        if self.busy or not self.ds:
            return
        if not self.claude_ready():
            if not self.status_text:
                self.status_text = "Quick view – right-click → Design with AI (needs Claude sign-in)"
                self.render()
            return
        out = WORK / uuid.uuid4().hex[:12]
        self.run = claude_cli.ClaudeRun(self.claude, out, str(self.file), self.sheet, SYSTEM, settings().value("model", "sonnet"))
        profile = json.dumps(self.ds.profile(), default=str)
        ask = CHANGE.format(spec=json.dumps(self.spec), request=request) if request else DESIGN
        prompt = f"Profile of the spreadsheet:\n{profile}\n\n{ask}"
        self.busy = True
        self.status_text = "Claude is updating your dashboard…" if request else "Claude is designing your dashboard…"
        self.render()
        run, sig = self.run, signature(self.ds)

        def work():
            try:
                res = run.run(prompt, None, lambda t: None, self.bridge.status.emit)
            except Exception as ex:  # shown on the card instead of crashing
                res = {"ok": False, "error": str(ex)}
            res["out"], res["sig"] = str(out), sig
            self.bridge.done.emit(res)
        threading.Thread(target=work, daemon=True).start()

    def _on_status(self, s):
        self.status_text = s.replace("Running calculations", "Claude is checking the numbers")
        self.render()

    def _on_done(self, res):
        self.busy = False
        f = Path(res["out"]) / "dashboard.json"
        if f.exists():
            spec = json.loads(f.read_text(encoding="utf-8"))["spec"]
            save_design(res["sig"], spec)
            if self.ds and signature(self.ds) == res["sig"]:
                self.spec, self.by_claude = spec, True
            self.status_text = ""
        else:
            err = res.get("error") or "Claude did not return a dashboard. Right-click → Design with AI to try again."
            e = err.lower()
            if "not logged in" in e or "authentication" in e or "/login" in e:
                err = "Not signed in to Claude. Right-click → Claude sign-in."
            elif "limit" in e:
                err = "Claude usage limit reached for now. Try again later."
            self.status_text = err[:200]
        self.render()

    # ---------------- right-click menu
    def contextMenuEvent(self, e):
        m = QMenu(self)
        has = self.ds is not None
        a = m.addAction("Ask AI to change it…", self.ask_change)
        a.setEnabled(has and not self.busy)
        a = m.addAction("Redesign with AI" if self.by_claude else "Design with AI", lambda: self.design())
        a.setEnabled(has and not self.busy)
        a = m.addAction("Refresh numbers", self.refresh)
        a.setEnabled(has)
        m.addSeparator()
        m.addAction("Open another file…", self.choose_file)
        if has and self.file:
            try:
                names = read_workbook(self.file)["names"]
            except Exception:  # the menu still works if the file is busy
                names = []
            if len(names) > 1:
                sm = m.addMenu("Sheet")
                for n in names:
                    act = sm.addAction(n, lambda n=n: self.load(self.file, n))
                    act.setCheckable(True)
                    act.setChecked(n == self.sheet)
        m.addAction("Try with sample data", lambda: self.load(make_sample()))
        m.addSeparator()
        pin = m.addAction("Keep on top")
        pin.setCheckable(True)
        pin.setChecked(self.pinned)
        pin.triggered.connect(self.toggle_pin)
        mm = m.addMenu("Claude model")
        grp = QActionGroup(mm)
        for label, val in (("Sonnet (recommended)", "sonnet"), ("Opus (most careful)", "opus"), ("Haiku (fastest)", "haiku")):
            act = mm.addAction(label, lambda v=val: settings().setValue("model", v))
            act.setCheckable(True)
            act.setChecked(settings().value("model", "sonnet") == val)
            grp.addAction(act)
        auto = m.addAction("Start with Windows")
        auto.setCheckable(True)
        auto.setChecked(settings().value("autostart", False, type=bool))
        auto.triggered.connect(self.toggle_autostart)
        m.addAction("Claude sign-in…", self.sign_in)
        m.addSeparator()
        m.addAction("Hide", self.hide)
        m.addAction("Quit Excel Insight", self.app.quit)
        m.exec(e.globalPos())

    def ask_change(self):
        text, ok = QInputDialog.getText(self, "Ask AI to change it",
                                        "What should change?  e.g.  \"Show attrition by department instead of location\"")
        if ok and text.strip():
            self.design(text.strip())

    def sign_in(self):
        self.claude = self.claude or claude_cli.find_claude()
        if self.claude and claude_cli.auth_status(self.claude).get("loggedIn"):
            st = claude_cli.auth_status(self.claude)
            QMessageBox.information(self, APP, f"You are signed in to Claude ({st.get('authMethod', 'account')}).")
        else:
            self.claude_ready()

    def toggle_pin(self, on):
        self.pinned = on
        settings().setValue("pinned", on)
        self.setWindowFlag(Qt.WindowStaysOnTopHint, on)
        self.show()

    def toggle_autostart(self, on):
        try:
            set_autostart(on)
            settings().setValue("autostart", on)
        except OSError as ex:
            QMessageBox.warning(self, APP, f"Could not change the start-up setting: {ex}")

    # ---------------- move the card by dragging it anywhere
    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            self._drag = e.globalPosition().toPoint() - self.frameGeometry().topLeft()

    def mouseMoveEvent(self, e):
        if self._drag is not None:
            self.move(e.globalPosition().toPoint() - self._drag)

    def mouseReleaseEvent(self, _):
        if self._drag is not None:
            settings().setValue("pos", self.pos())
        self._drag = None


# ---------------------------------------------------------------------------- app
def run_app():
    if sys.platform == "win32":
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("ExcelInsight.Widget")
    app = QApplication(sys.argv)
    app.setApplicationName(APP)
    app.setQuitOnLastWindowClosed(False)  # keeps running in the tray when hidden
    app.setWindowIcon(icon())
    app.setFont(QFont("Segoe UI", 9))
    card = Card(app)

    tray = QSystemTrayIcon(icon(), app)
    tray.setToolTip("Excel Insight")
    menu = QMenu()
    menu.setStyleSheet(QSS)
    menu.addAction("Show dashboard", lambda: (card.show(), card.raise_()))
    menu.addAction("Open a file…", card.choose_file)
    menu.addSeparator()
    menu.addAction("Quit Excel Insight", app.quit)
    tray.setContextMenu(menu)
    tray.activated.connect(lambda r: (card.setVisible(not card.isVisible()), card.raise_()) if r == QSystemTrayIcon.Trigger else None)
    tray.show()

    card.show()
    arg = next((a for a in sys.argv[1:] if Path(a).suffix.lower() in FILE_TYPES), None)
    last = settings().value("last_file")
    if arg:
        card.load(Path(arg))
    elif last and Path(last).exists():  # come back to yesterday's dashboard, with fresh numbers
        card.load(Path(last), settings().value("last_sheet"), design=False)
    sys.exit(app.exec())
