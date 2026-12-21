"""Excel Insight - the Windows widget (PySide6).

* Widget: small always-on-top box in the bottom-right corner. Drop an Excel file to see
  4 headline numbers and a trend line straight away (calculated locally, free).
* Report window: Claude analyses the file through Claude Code and writes a report with charts;
  you can ask follow-up questions and save the report as an HTML file.
* Tray icon near the clock: show/hide, sign in, start with Windows, quit.
"""
from __future__ import annotations

import json
import random
import sys
import tempfile
import threading
import uuid
from datetime import datetime, timedelta
from pathlib import Path

from PySide6.QtCore import QObject, QPoint, QPointF, QSettings, Qt, QTimer, Signal
from PySide6.QtGui import QAction, QColor, QFont, QIcon, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import (QApplication, QCheckBox, QComboBox, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QLabel,
                               QLineEdit, QMainWindow, QMenu, QMessageBox, QPushButton, QStackedWidget, QSystemTrayIcon,
                               QVBoxLayout, QWidget)

from . import claude_cli, report_html
from .engine import Dataset, compact, fmt_num, read_workbook
from .prompts import FOLLOW_UP, REPORT, SYSTEM

APP = "Excel Insight"
HERE = Path(__file__).resolve().parent
FILE_TYPES = (".xlsx", ".xlsm", ".xls", ".csv", ".tsv")
WORK = Path(tempfile.gettempdir()) / "ExcelInsight"

INK, MUT, LINE, CARD, BG, ACC, GREEN, RED = "#1b1b1b", "#6a6a66", "#e3e3de", "#ffffff", "#f6f6f3", "#1f5ad6", "#11803d", "#c4302b"
QSS = f"""
* {{ font-family: 'Segoe UI'; color: {INK}; }}
#shell {{ background: {BG}; border: 1px solid {LINE}; border-radius: 14px; }}
#bar {{ background: {CARD}; border-top-left-radius: 14px; border-top-right-radius: 14px; border-bottom: 1px solid {LINE}; }}
#title {{ font-weight: 600; font-size: 10.5pt; }}
QPushButton {{ background: {CARD}; border: 1px solid {LINE}; border-radius: 8px; padding: 8px 12px; font-size: 10pt; }}
QPushButton:hover {{ background: #efefea; }}
QPushButton#pri {{ background: {INK}; color: white; border-color: {INK}; font-weight: 600; }}
QPushButton#pri:hover {{ background: #333; }}
QPushButton#pri:disabled {{ background: #999; border-color: #999; }}
QPushButton#ico {{ border: 0; background: transparent; padding: 4px 8px; color: {MUT}; font-size: 11pt; }}
QPushButton#ico:hover {{ background: #efefea; color: {INK}; }}
QPushButton#ico[on="true"] {{ color: {ACC}; }}
QPushButton#link {{ border: 0; background: transparent; color: {ACC}; padding: 4px; }}
#drop {{ border: 2px dashed #8a94a6; border-radius: 12px; background: {CARD}; color: {MUT}; font-size: 10pt; }}
#drop[over="true"] {{ border-color: {ACC}; background: #f4f7ff; }}
#tile {{ background: {CARD}; border: 1px solid {LINE}; border-radius: 10px; }}
#tl {{ color: {MUT}; font-size: 8.5pt; }} #tv {{ font-size: 15pt; font-weight: 600; }} #ts {{ color: {MUT}; font-size: 8pt; }}
#h2 {{ font-size: 13pt; font-weight: 600; }} #mut {{ color: {MUT}; font-size: 9.5pt; }} #err {{ color: {RED}; font-size: 9.5pt; }}
QComboBox, QLineEdit {{ background: {CARD}; border: 1px solid {LINE}; border-radius: 8px; padding: 7px 8px; font-size: 10pt; }}
"""


def icon() -> QIcon:
    return QIcon(str(HERE / "icon.png"))


def settings() -> QSettings:
    return QSettings("ExcelInsight", "Widget")


# ---------------------------------------------------------------------------- start with Windows
def set_autostart(on: bool) -> None:
    if sys.platform != "win32":
        return
    import winreg
    key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Run", 0, winreg.KEY_SET_VALUE)
    try:
        if on:
            if getattr(sys, "frozen", False):
                cmd = f'"{sys.executable}"'
            else:
                pyw = Path(sys.executable).with_name("pythonw.exe")
                cmd = f'"{pyw if pyw.exists() else sys.executable}" "{HERE.parent / "excel_insight.py"}"'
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
        cost = round(rev * (0.55 + rnd.random() * 0.25 + (0.08 if region == "East" else 0)))
        rows.append([d, region, p, rnd.choice(["Asha", "Rohit", "Meera", "Kabir", "Ishaan", "Neha"]), units, up, rev, cost])
    rows.sort(key=lambda r: r[0])
    for i, r in enumerate(rows):
        ws.append([f"SO-{10001 + i}"] + r)
    wb.save(path)
    return path


# ---------------------------------------------------------------------------- small drawing widgets
class Spark(QWidget):
    def __init__(self):
        super().__init__()
        self.values: list[float] = []
        self.setMinimumHeight(48)

    def set_values(self, v):
        self.values = [x for x in v if x is not None]
        self.update()

    def paintEvent(self, _):
        if len(self.values) < 2:
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        w, h, pad = self.width(), self.height(), 4
        lo, hi = min(self.values), max(self.values)
        rng = (hi - lo) or 1
        pts = [QPointF(pad + i * (w - 2 * pad) / (len(self.values) - 1), pad + (h - 2 * pad) * (1 - (v - lo) / rng)) for i, v in enumerate(self.values)]
        area = QPainterPath(QPointF(pts[0].x(), h))
        for pt in pts:
            area.lineTo(pt)
        area.lineTo(QPointF(pts[-1].x(), h))
        p.fillPath(area, QColor(31, 90, 214, 28))
        line = QPainterPath(pts[0])
        for pt in pts[1:]:
            line.lineTo(pt)
        p.setPen(QPen(QColor(ACC), 2))
        p.drawPath(line)


class Tile(QFrame):
    def __init__(self):
        super().__init__()
        self.setObjectName("tile")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(10, 8, 10, 8)
        lay.setSpacing(0)
        self.l, self.v, self.s = QLabel(), QLabel(), QLabel()
        for w, n in ((self.l, "tl"), (self.v, "tv"), (self.s, "ts")):
            w.setObjectName(n)
            lay.addWidget(w)

    def set(self, label, value, sub, color=None):
        self.l.setText(label)
        self.v.setText(value)
        self.v.setStyleSheet(f"color:{color};" if color else "")
        self.s.setText(sub)
        self.setToolTip(f"{label}: {value}\n{sub}")


# ---------------------------------------------------------------------------- the widget
class Widget(QWidget):
    def __init__(self, app_state):
        super().__init__(None, Qt.FramelessWindowHint | Qt.Tool)
        self.state = app_state
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setAcceptDrops(True)
        self.setWindowTitle(APP)
        self.setWindowIcon(icon())
        self.setFixedSize(360, 500)
        self.setStyleSheet(QSS)
        self._drag: QPoint | None = None
        self.file: Path | None = None
        self.ds: Dataset | None = None
        self.sheets: dict | None = None

        shell = QFrame(self)
        shell.setObjectName("shell")
        shell.setGeometry(6, 6, 348, 488)
        outer = QVBoxLayout(shell)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        bar = QFrame()
        bar.setObjectName("bar")
        bl = QHBoxLayout(bar)
        bl.setContentsMargins(12, 6, 6, 6)
        t = QLabel("▮ Excel Insight")
        t.setObjectName("title")
        bl.addWidget(t)
        bl.addStretch()
        self.pin = self._ico("📌", "Keep on top", self.toggle_pin)
        self.gear = self._ico("⚙", "Settings", self.show_settings)
        bl.addWidget(self.pin)
        bl.addWidget(self.gear)
        bl.addWidget(self._ico("✕", "Hide (click the tray icon to bring it back)", self.hide))
        self.bar = bar
        outer.addWidget(bar)

        self.stack = QStackedWidget()
        outer.addWidget(self.stack)
        self.pages = {}
        for name, build in (("setup", self._page_setup), ("drop", self._page_drop), ("data", self._page_data), ("settings", self._page_settings)):
            w = QWidget()
            lay = QVBoxLayout(w)
            lay.setContentsMargins(14, 14, 14, 14)
            lay.setSpacing(8)
            build(lay)
            self.pages[name] = self.stack.addWidget(w)

        self.pinned = settings().value("pinned", True, type=bool)
        self._apply_pin()
        screen = QApplication.primaryScreen().availableGeometry()
        self.move(screen.right() - self.width() - 10, screen.bottom() - self.height() - 10)

    # ---------------- building pages
    def _ico(self, text, tip, fn):
        b = QPushButton(text)
        b.setObjectName("ico")
        b.setToolTip(tip)
        b.clicked.connect(fn)
        return b

    def _page_setup(self, lay):
        self.setup_title = QLabel()
        self.setup_title.setObjectName("h2")
        self.setup_text = QLabel()
        self.setup_text.setObjectName("mut")
        self.setup_text.setWordWrap(True)
        self.setup_text.setTextFormat(Qt.RichText)
        self.setup_text.setOpenExternalLinks(True)
        self.setup_btn = QPushButton()
        self.setup_btn.setObjectName("pri")
        self.setup_btn.clicked.connect(self.setup_action)
        self.recheck = QPushButton("I've done it - check again")
        self.recheck.clicked.connect(self.check_setup)
        self.setup_msg = QLabel()
        self.setup_msg.setObjectName("err")
        self.setup_msg.setWordWrap(True)
        for w in (self.setup_title, self.setup_text, self.setup_btn, self.recheck, self.setup_msg):
            lay.addWidget(w)
        lay.addStretch()

    def _page_drop(self, lay):
        self.drop = QLabel("⬆\n\nDrop an Excel or CSV file here\n\n.xlsx · .xls · .csv")
        self.drop.setObjectName("drop")
        self.drop.setAlignment(Qt.AlignCenter)
        self.drop.setMinimumHeight(260)
        self.drop.mousePressEvent = lambda e: self.choose_file()
        self.drop.setCursor(Qt.PointingHandCursor)
        lay.addWidget(self.drop)
        b = QPushButton("Choose a file…")
        b.clicked.connect(self.choose_file)
        lay.addWidget(b)
        s = QPushButton("No file handy? Try sample sales data")
        s.setObjectName("link")
        s.clicked.connect(lambda: self.load(make_sample()))
        lay.addWidget(s)
        self.drop_msg = QLabel()
        self.drop_msg.setObjectName("err")
        self.drop_msg.setWordWrap(True)
        lay.addWidget(self.drop_msg)
        lay.addStretch()

    def _page_data(self, lay):
        head = QHBoxLayout()
        self.fname = QLabel()
        self.fname.setStyleSheet("font-weight:600;")
        self.fmeta = QLabel()
        self.fmeta.setObjectName("mut")
        col = QVBoxLayout()
        col.setSpacing(0)
        col.addWidget(self.fname)
        col.addWidget(self.fmeta)
        head.addLayout(col, 1)
        close = self._ico("✕", "Close this file", lambda: self.goto("drop"))
        head.addWidget(close)
        lay.addLayout(head)
        self.sheet_box = QComboBox()
        self.sheet_box.currentTextChanged.connect(self.change_sheet)
        lay.addWidget(self.sheet_box)
        grid = QGridLayout()
        grid.setSpacing(6)
        self.tiles = [Tile() for _ in range(4)]
        for i, tl in enumerate(self.tiles):
            grid.addWidget(tl, i // 2, i % 2)
        lay.addLayout(grid)
        self.spark_t = QLabel()
        self.spark_t.setObjectName("mut")
        lay.addWidget(self.spark_t)
        self.spark = Spark()
        lay.addWidget(self.spark)
        lay.addStretch()
        full = QPushButton("Full report with Claude")
        full.setObjectName("pri")
        full.clicked.connect(lambda: self.open_report(False))
        ask = QPushButton("Ask a question")
        ask.clicked.connect(lambda: self.open_report(True))
        lay.addWidget(full)
        lay.addWidget(ask)

    def _page_settings(self, lay):
        h = QLabel("Settings")
        h.setObjectName("h2")
        lay.addWidget(h)
        lay.addWidget(QLabel("Claude model"))
        self.model = QComboBox()
        for label, val in (("Sonnet - fast, good value (recommended)", "sonnet"), ("Opus - deepest analysis, uses more", "opus"), ("Haiku - quickest", "haiku")):
            self.model.addItem(label, val)
        self.model.setCurrentIndex(max(0, self.model.findData(settings().value("model", "sonnet"))))
        self.model.currentIndexChanged.connect(lambda: settings().setValue("model", self.model.currentData()))
        lay.addWidget(self.model)
        self.auto = QCheckBox("Start with Windows")
        self.auto.setChecked(settings().value("autostart", False, type=bool))
        self.auto.toggled.connect(self.toggle_autostart)
        lay.addWidget(self.auto)
        acct = QPushButton("Claude sign-in status")
        acct.clicked.connect(self.show_account)
        lay.addWidget(acct)
        self.acct_msg = QLabel()
        self.acct_msg.setObjectName("mut")
        self.acct_msg.setWordWrap(True)
        lay.addWidget(self.acct_msg)
        lay.addStretch()
        done = QPushButton("Done")
        done.setObjectName("pri")
        done.clicked.connect(lambda: self.goto(self._before))
        lay.addWidget(done)

    # ---------------- navigation
    def goto(self, name):
        self.stack.setCurrentIndex(self.pages[name])

    def show_settings(self):
        cur = [k for k, v in self.pages.items() if v == self.stack.currentIndex()][0]
        if cur == "settings":
            return self.goto(self._before)
        self._before = cur if cur != "setup" else ("data" if self.ds else "drop")
        self.acct_msg.setText("")
        self.goto("settings")

    _before = "drop"

    # ---------------- Claude Code setup / sign-in
    def check_setup(self):
        self.setup_msg.setText("")
        claude = claude_cli.find_claude()
        self.state.claude = claude
        if not claude:
            self.setup_title.setText("Install Claude Code (one time)")
            self.setup_text.setText(
                "Excel Insight uses <b>Claude Code</b> to sign in with your own Claude account.<br><br>"
                "1. Open <b>PowerShell</b> and paste:<br><code>irm https://claude.ai/install.ps1 | iex</code><br>"
                "2. Close and reopen this widget, or click <i>check again</i>.<br><br>"
                "Guide: <a href='https://code.claude.com/docs/en/setup'>code.claude.com/docs/en/setup</a>")
            self.setup_btn.setText("Copy the install command")
            self.setup_btn.setProperty("action", "copy")
            self.goto("setup")
            return False
        st = claude_cli.auth_status(claude)
        if not st.get("loggedIn"):
            self.setup_title.setText("Sign in with your Claude account")
            self.setup_text.setText(
                "Click the button: a window opens and your browser asks you to log in to Claude "
                "(Pro/Max plan, or a Console account). This happens once on this computer.<br><br>"
                "Your login stays inside Claude Code - Excel Insight never sees it.")
            self.setup_btn.setText("Sign in with Claude")
            self.setup_btn.setProperty("action", "login")
            self.goto("setup")
            return False
        return True

    def setup_action(self):
        if self.setup_btn.property("action") == "copy":
            QApplication.clipboard().setText("irm https://claude.ai/install.ps1 | iex")
            self.setup_msg.setText("Copied. Paste it into PowerShell and press Enter.")
        else:
            claude_cli.open_login(self.state.claude)
            self.setup_msg.setText("Finish signing in in the browser, then click 'check again'.")

    def show_account(self):
        claude = claude_cli.find_claude()
        if not claude:
            self.acct_msg.setText("Claude Code is not installed.")
            return
        st = claude_cli.auth_status(claude)
        if st.get("loggedIn"):
            who = st.get("email") or st.get("account", {}).get("email") if isinstance(st.get("account"), dict) else st.get("email")
            self.acct_msg.setText(f"Signed in{(' as ' + who) if who else ''} ({st.get('authMethod', 'Claude')}).")
        else:
            self.acct_msg.setText("Not signed in. Close settings and open the full report to sign in.")

    # ---------------- pin / autostart
    def toggle_pin(self):
        self.pinned = not self.pinned
        settings().setValue("pinned", self.pinned)
        self._apply_pin()

    def _apply_pin(self):
        vis = self.isVisible()
        self.setWindowFlag(Qt.WindowStaysOnTopHint, self.pinned)
        self.pin.setProperty("on", "true" if self.pinned else "false")
        self.pin.style().unpolish(self.pin)
        self.pin.style().polish(self.pin)
        if vis:
            self.show()

    def toggle_autostart(self, on):
        try:
            set_autostart(on)
            settings().setValue("autostart", on)
        except OSError as e:
            self.acct_msg.setText(f"Could not change start-up setting: {e}")

    # ---------------- files
    def choose_file(self):
        f, _ = QFileDialog.getOpenFileName(self, "Open a spreadsheet", str(Path.home()), "Spreadsheets (*.xlsx *.xlsm *.xls *.csv *.tsv)")
        if f:
            self.load(Path(f))

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls() and any(u.toLocalFile().lower().endswith(FILE_TYPES) for u in e.mimeData().urls()):
            e.acceptProposedAction()
            self.drop.setProperty("over", "true")
            self.drop.style().polish(self.drop)

    def dragLeaveEvent(self, _):
        self.drop.setProperty("over", "false")
        self.drop.style().polish(self.drop)

    def dropEvent(self, e):
        self.dragLeaveEvent(None)
        for u in e.mimeData().urls():
            p = u.toLocalFile()
            if p.lower().endswith(FILE_TYPES):
                self.load(Path(p))
                return

    def load(self, path: Path):
        self.drop_msg.setText("")
        try:
            wb = read_workbook(path)
        except Exception as ex:  # show any reading problem in plain words
            self.drop_msg.setText(f"Could not read {path.name}: {ex}")
            self.goto("drop")
            return
        self.file, self.sheets = path, wb
        self.sheet_box.blockSignals(True)
        self.sheet_box.clear()
        self.sheet_box.addItems(wb["names"])
        self.sheet_box.setCurrentText(wb["best"])
        self.sheet_box.setVisible(len(wb["names"]) > 1)
        self.sheet_box.blockSignals(False)
        self.change_sheet(wb["best"])
        self.goto("data")

    def change_sheet(self, name):
        if not self.sheets or name not in self.sheets["sheets"]:
            return
        self.ds = Dataset(self.sheets["sheets"][name], self.file.name, name)
        self.render_quick()

    def render_quick(self):
        ds = self.ds
        m, g, d = ds.auto_pick()
        self.fname.setText(ds.file)
        self.fmeta.setText(f"{fmt_num(ds.n, 0)} rows · {len(ds.cols)} columns" + (" · total row skipped" if ds.dropped else ""))
        tiles = []
        metric = [{"measure": m["name"]}] if m else [{"agg": "count"}]
        if m:
            from .engine import stats
            st = stats(m["values"])
            tiles.append((f"Total {m['name']}", compact(st["sum"]), f"across {fmt_num(st['n'], 0)} rows", None))
            tiles.append((f"Average {m['name']}", compact(st["mean"]), f"median {compact(st['median'])}", None))
        else:
            tiles.append(("Rows", fmt_num(ds.n, 0), f"{len(ds.cols)} columns", None))
        if g:
            r = ds.compute({"kind": "bar", "groupBy": g["name"], "metrics": metric})
            tot = sum(x["values"][0] or 0 for x in r["rows"])
            if r["rows"]:
                top = r["rows"][0]
                tiles.append((f"Top {g['name']}", top["group"], f"{compact(top['values'][0])}" + (f" · {top['values'][0] / tot * 100:.0f}% of total" if tot else ""), None))
        spark = []
        if d:
            tr = ds.compute({"kind": "line", "groupBy": d["name"], "metrics": metric})["rows"]
            spark = [x["values"][0] for x in tr]
            full = tr[:-1] if ds.partial else tr
            if len(full) >= 2:
                a, b = full[-1]["values"][0], full[-2]["values"][0]
                ch = (a - b) / b * 100 if b else None
                tiles.append((f"Change, last full {ds.bucket}", "–" if ch is None else f"{ch:+.1f}%", f"{full[-1]['group']} vs {full[-2]['group']}",
                              GREEN if ch and ch > 0 else RED if ch and ch < 0 else None))
            self.spark_t.setText(f"{m['name'] if m else 'Rows'} by {ds.bucket} · {tr[0]['group']} → {tr[-1]['group']}" if tr else "")
        else:
            self.spark_t.setText("")
        if len(tiles) < 4:
            tiles.append(("Columns", str(len(ds.cols)), f"{sum(c['type'] == 'num' for c in ds.cols)} with numbers", None))
        for tl, data in zip(self.tiles, tiles[:4]):
            tl.set(*data)
            tl.show()
        for tl in self.tiles[len(tiles):]:
            tl.hide()
        self.spark.set_values(spark)
        self.spark.setVisible(len(spark) >= 2)

    def open_report(self, ask):
        if not self.check_setup():
            return
        self.state.open_report(self.file, self.ds.sheet, ask)

    # ---------------- dragging the frameless window by its top bar
    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton and e.position().y() < 50:
            self._drag = e.globalPosition().toPoint() - self.frameGeometry().topLeft()

    def mouseMoveEvent(self, e):
        if self._drag is not None:
            self.move(e.globalPosition().toPoint() - self._drag)

    def mouseReleaseEvent(self, _):
        self._drag = None


# ---------------------------------------------------------------------------- the report window
class Bridge(QObject):
    text = Signal(str)
    status = Signal(str)
    done = Signal(dict)


class ReportWindow(QMainWindow):
    def __init__(self, app_state):
        super().__init__()
        from PySide6.QtWebEngineWidgets import QWebEngineView  # imported late: it is the heaviest part
        self.state = app_state
        self.setWindowTitle(f"{APP} - Report")
        self.setWindowIcon(icon())
        self.resize(1040, 820)
        self.setStyleSheet(QSS)
        self.view = QWebEngineView()
        self.view.setHtml(report_html.page(""))
        self.loaded = False
        self.view.loadFinished.connect(self._on_loaded)

        bottom = QFrame()
        bottom.setStyleSheet(f"background:{CARD};border-top:1px solid {LINE};")
        bl = QHBoxLayout(bottom)
        bl.setContentsMargins(12, 10, 12, 10)
        self.input = QLineEdit()
        self.input.setPlaceholderText("Ask anything about this file, e.g. Which region has the best margin?")
        self.input.returnPressed.connect(self.send)
        self.send_btn = QPushButton("Ask")
        self.send_btn.setObjectName("pri")
        self.send_btn.clicked.connect(self.send)
        self.stop_btn = QPushButton("Stop")
        self.stop_btn.clicked.connect(self.stop)
        self.stop_btn.hide()
        self.save_btn = QPushButton("Save report")
        self.save_btn.clicked.connect(self.save)
        self.copy_btn = QPushButton("Copy text")
        self.copy_btn.clicked.connect(self.copy)
        for w in (self.input, self.send_btn, self.stop_btn, self.save_btn, self.copy_btn):
            bl.addWidget(w)
        bl.setStretch(0, 1)

        root = QWidget()
        lay = QVBoxLayout(root)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        lay.addWidget(self.view)
        lay.addWidget(bottom)
        self.setCentralWidget(root)

        self.bridge = Bridge()
        self.bridge.text.connect(self._on_text)
        self.bridge.status.connect(self._on_status)
        self.bridge.done.connect(self._on_done)
        self.items: list[dict] = []
        self.session_id = None
        self.run: claude_cli.ClaudeRun | None = None
        self.busy = False
        self._timer = QTimer(self, singleShot=True, interval=120)
        self._timer.timeout.connect(self.render)

    def _on_loaded(self, ok):
        self.loaded = True
        self.render(stick=True)

    # ---------------- starting a conversation about a file
    def start(self, file: Path, sheet: str, ask: bool):
        if self.busy:
            self.stop()
        self.file, self.sheet = Path(file), sheet
        self.ds = Dataset(read_workbook(self.file)["sheets"][sheet], self.file.name, sheet)
        self.dir = WORK / uuid.uuid4().hex[:12]
        self.run = claude_cli.ClaudeRun(self.state.claude, self.dir, str(self.file), sheet, SYSTEM, settings().value("model", "sonnet"))
        self.session_id = None
        meta = f"{fmt_num(self.ds.n, 0)} rows · {len(self.ds.cols)} columns · {sheet}" + (f" · {self.ds.dropped} total row skipped" if self.ds.dropped else "")
        self.items = [{"role": "me", "text": "" if ask else "Analyse this file and give me the key analytics, statistics and charts.",
                       "file": {"name": self.file.name, "meta": meta}}]
        self.setWindowTitle(f"{APP} - {self.file.name}")
        if ask:
            self.items.append({"role": "ai", "text": "File loaded. What would you like to know about it?"})
            self.render(stick=True)
            self.input.setFocus()
            return
        prompt = "Profile of the spreadsheet I loaded:\n" + json.dumps(self.ds.profile(), default=str) + "\n\n" + REPORT
        self.ask_claude(prompt)

    def send(self):
        q = self.input.text().strip()
        if not q or self.busy or not self.run:
            return
        self.input.clear()
        self.items.append({"role": "me", "text": q})
        if self.session_id:
            prompt = q + FOLLOW_UP
        else:  # first message of an "Ask a question" session: include the profile
            prompt = "Profile of the spreadsheet I loaded:\n" + json.dumps(self.ds.profile(), default=str) + "\n\nMy question: " + q + FOLLOW_UP
        self.ask_claude(prompt)

    def ask_claude(self, prompt):
        self.busy = True
        self._set_busy()
        self.items.append({"role": "ai", "text": "", "status": f"Studying {len(self.ds.cols)} columns and {fmt_num(self.ds.n, 0)} rows…"})
        self.render(stick=True)
        run, resume = self.run, self.session_id
        run.model = settings().value("model", "sonnet")

        def work():
            try:
                res = run.run(prompt, resume, self.bridge.text.emit, self.bridge.status.emit)
            except Exception as ex:  # report any failure to the window instead of crashing
                res = {"ok": False, "error": str(ex)}
            self.bridge.done.emit(res)
        threading.Thread(target=work, daemon=True).start()

    # ---------------- updates from the worker thread
    def _on_text(self, t):
        it = self.items[-1]
        it["text"] = t
        it["status"] = "Writing…" if t else it.get("status")
        self._timer.start()

    def _on_status(self, s):
        self.items[-1]["status"] = s
        self._timer.start()

    def _on_done(self, res):
        it = self.items[-1]
        it["status"] = None
        if res.get("ok"):
            it["text"] = res.get("text", "")
            self.session_id = res.get("session_id") or self.session_id
            cost = res.get("cost")
            it["foot"] = f"{res.get('calls', 0)} calculations on {fmt_num(self.ds.n, 0)} rows" + (f" · about ${cost:.2f} of usage" if cost else "")
        else:
            it["text"] = ""
            it["error"] = self._friendly(res.get("error", ""))
            if res.get("session_id"):
                self.session_id = res["session_id"]
        self.busy = False
        self._set_busy()
        self.render()

    @staticmethod
    def _friendly(err: str) -> str:
        e = err.lower()
        if "not logged in" in e or "/login" in e or "authentication" in e or "401" in e:
            return "You are not signed in to Claude. Open the widget and click 'Sign in with Claude'."
        if "usage limit" in e or "rate limit" in e or "429" in e:
            return "You have reached your Claude usage limit for now. Try again later."
        if "overloaded" in e or "529" in e:
            return "Claude is overloaded at the moment. Try again in a minute."
        if "credit" in e:
            return "Your Claude account is out of credit."
        if "terminated" in e or "exit code -15" in e or "exit code 15" in e:
            return "Stopped."
        return "Something went wrong: " + err[-500:]

    # ---------------- rendering
    def render(self, stick=False):
        if not self.loaded:
            return
        html = report_html.conversation_html(self.items, report_html.load_charts(getattr(self, "dir", WORK)))
        self.view.page().runJavaScript(f"setBody({json.dumps(html)}, {str(stick).lower()})")

    def _set_busy(self):
        self.send_btn.setVisible(not self.busy)
        self.stop_btn.setVisible(self.busy)
        self.input.setEnabled(not self.busy)

    def stop(self):
        if self.run:
            self.run.stop()

    def _all_text(self):
        return "\n\n".join(i.get("text", "") for i in self.items if i["role"] == "ai" and i.get("text"))

    def copy(self):
        import re
        QApplication.clipboard().setText(re.sub(r"\[\[chart:\d+\]\]\n?", "", self._all_text()))
        self.copy_btn.setText("Copied ✓")
        QTimer.singleShot(1500, lambda: self.copy_btn.setText("Copy text"))

    def save(self):
        if not self.items:
            return
        name = f"{Path(self.file.name).stem} - Excel Insight report.html"
        path, _ = QFileDialog.getSaveFileName(self, "Save report", str(Path.home() / "Documents" / name), "Web page (*.html)")
        if path:
            body = report_html.conversation_html([i for i in self.items if not i.get("status")], report_html.load_charts(self.dir))
            Path(path).write_text(report_html.page(body, f"{self.file.name} - Excel Insight", live=False), encoding="utf-8")
            QMessageBox.information(self, APP, f"Saved. You can open it in any browser or e-mail it:\n{path}")


# ---------------------------------------------------------------------------- app wiring
class AppState:
    def __init__(self, app: QApplication):
        self.app = app
        self.claude = claude_cli.find_claude()
        self.report: ReportWindow | None = None
        self.widget = Widget(self)
        self.tray = QSystemTrayIcon(icon(), app)
        self.tray.setToolTip("Excel Insight - drop an Excel file to analyse it")
        menu = QMenu()
        for text, fn in (("Show widget", self.show_widget), ("Claude sign-in…", self.sign_in), (None, None), ("Quit Excel Insight", app.quit)):
            if text is None:
                menu.addSeparator()
                continue
            a = QAction(text, menu)
            a.triggered.connect(fn)
            menu.addAction(a)
        self.tray.setContextMenu(menu)
        self.tray.activated.connect(lambda r: self.toggle_widget() if r == QSystemTrayIcon.Trigger else None)
        self.tray.show()
        self._menu = menu

    def show_widget(self):
        self.widget.show()
        self.widget.raise_()
        self.widget.activateWindow()

    def toggle_widget(self):
        if self.widget.isVisible():
            self.widget.hide()
        else:
            self.show_widget()

    def sign_in(self):
        self.show_widget()
        if self.widget.check_setup():
            self.widget.goto("settings")
            self.widget.show_account()

    def open_report(self, file: Path, sheet: str, ask: bool):
        if self.report is None:
            self.report = ReportWindow(self)
        self.report.show()
        self.report.raise_()
        self.report.activateWindow()
        try:
            self.report.start(file, sheet, ask)
        except Exception as ex:
            QMessageBox.warning(self.report, APP, f"Could not open the file: {ex}")


def run_app():
    if sys.platform == "win32":
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("ExcelInsight.Widget")
    app = QApplication(sys.argv)
    app.setApplicationName(APP)
    app.setQuitOnLastWindowClosed(False)  # keeps running in the tray
    app.setWindowIcon(icon())
    app.setFont(QFont("Segoe UI", 10))
    state = AppState(app)
    state.widget.show()
    if len(sys.argv) > 1 and Path(sys.argv[1]).suffix.lower() in FILE_TYPES:  # "Open with" an Excel file
        state.widget.load(Path(sys.argv[1]))
    sys.exit(app.exec())
