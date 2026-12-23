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
from .engine import Dataset, auto_spec, dashboard, fmt_num, group_files, read_workbook, signature
from .sources import FilesSource, FolderSource, Source, onedrive_folders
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

        self.source: Source | None = None
        self.groups: list[dict] = []
        self.group: dict | None = None
        self.fingerprint = None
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
        self.reload_timer = QTimer(self, singleShot=True, interval=2000)  # wait until Excel / sync has finished writing
        self.reload_timer.timeout.connect(self.refresh)
        self.watcher.fileChanged.connect(lambda _: self.reload_timer.start())
        self.watcher.directoryChanged.connect(lambda _: self.reload_timer.start())
        self.poll = QTimer(self)
        self.poll.timeout.connect(self.check_changes)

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
        self.drop = QLabel("Drop Excel / CSV files or a folder here\nto get a management dashboard")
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
        files = self.group["files"] if self.group else []
        latest = max((Path(f["path"]).stat().st_mtime for f in files if Path(f["path"]).exists()), default=0)
        saved = datetime.fromtimestamp(latest).strftime("%d %b %H:%M") if latest else ""
        if len(files) == 1:
            line1 = f"{Path(files[0]['path']).name} · {fmt_num(self.ds.n, 0)} rows" + (f" · saved {saved}" if saved else "")
        else:
            line1 = f"{self.source.describe() if self.source else ''} · {len(files)} files · {fmt_num(self.ds.n, 0)} rows" + (f" · latest saved {saved}" if saved else "")
        if len(self.groups) > 1:
            line1 += f" · {len(self.groups)} dashboards (right-click → Data)"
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

    # ---------------- sources and files
    def set_source(self, source: Source, design: bool = True):
        self.source = source
        settings().setValue("source", json.dumps(source.to_config()))
        self.group = None
        self.fingerprint = None
        self.refresh(design=design)
        secs = source.poll_seconds()
        if secs:
            self.poll.start(secs * 1000)
        else:
            self.poll.stop()

    def _watch(self):
        old = self.watcher.files() + self.watcher.directories()
        if old:
            self.watcher.removePaths(old)
        paths = list(self.source.watch_paths()) if self.source else []
        paths += [f["path"] for g in self.groups for f in g["files"]][:300]
        paths = [p for p in dict.fromkeys(paths) if Path(p).exists()]
        if paths:
            self.watcher.addPaths(paths)

    def _fingerprint(self, refs):
        return tuple((str(r.path), r.modified, r.size) for r in refs)

    def check_changes(self):
        """Polling for folders that do not report changes (network drives, synced cloud folders)."""
        if not self.source or self.busy:
            return
        try:
            fp = self._fingerprint(self.source.list_files())
        except Exception:  # folder temporarily unavailable: try again next time
            return
        if fp != self.fingerprint:
            self.refresh()

    def refresh(self, design: bool = False):
        """(Re)reads the source: lists files, groups same-layout files, rebuilds the current dashboard's numbers."""
        if not self.source:
            return
        try:
            refs = self.source.list_files()
        except Exception as ex:  # folder missing, SharePoint not set up yet...
            self.render_empty(str(ex))
            return
        self.fingerprint = self._fingerprint(refs)
        if not refs:
            self.groups, self.group, self.ds = [], None, None
            self.render_empty(f"No Excel or CSV files found in {self.source.describe().split(': ', 1)[-1]}.\nSave or drop files there.")
            self._watch()
            return
        self.groups = group_files([r.path for r in refs])
        if not self.groups:
            self.render_empty("None of the files could be read. Check they open in Excel.")
            return
        want = self.group["key"] if self.group else settings().value("group_key")
        self.group = next((g for g in self.groups if g["key"] == want), self.groups[0])
        self._apply_sheet_choice()
        self._watch()
        self._build(design)

    def _apply_sheet_choice(self):
        choice = json.loads(settings().value("sheet_choice", "{}") or "{}")
        for f in self.group["files"]:
            if f["path"] in choice:
                f["sheet"] = choice[f["path"]]

    def _build(self, design: bool):
        title = self.group["title"]
        try:
            self.ds = Dataset.from_files(self.group["files"], title)
        except Exception as ex:  # half-saved or locked file: show why and try again on the next change
            self.status_text = f"Could not read the data: {ex}"
            self.render() if self.ds else self.render_empty(self.status_text)
            return
        settings().setValue("group_key", self.group["key"])
        saved = load_designs().get(signature(self.ds))
        keep_status = self.busy
        if saved:
            self.spec, self.by_claude = saved, True
        elif not (self.spec and self.by_claude and self._fits(self.spec)):
            self.spec, self.by_claude = auto_spec(self.ds), False
        if not keep_status:
            self.status_text = ""
        self.render()
        if design and not saved:
            self.design()

    def _fits(self, spec) -> bool:
        try:
            dashboard(self.ds, spec)
            return True
        except ValueError:
            return False

    def choose_group(self, key: str):
        self.group = next((g for g in self.groups if g["key"] == key), self.group)
        self.spec = None
        self._apply_sheet_choice()
        self._build(design=True)

    def choose_sheet(self, sheet: str):
        f = self.group["files"][0]
        choice = json.loads(settings().value("sheet_choice", "{}") or "{}")
        choice[f["path"]] = sheet
        settings().setValue("sheet_choice", json.dumps(choice))
        f["sheet"] = sheet
        self.spec = None
        self._build(design=True)

    def load(self, path: Path, sheet: str | None = None, design: bool = True):
        """Open one file (kept for the sample and 'Open with')."""
        if sheet:
            choice = json.loads(settings().value("sheet_choice", "{}") or "{}")
            choice[str(path)] = sheet
            settings().setValue("sheet_choice", json.dumps(choice))
        self.set_source(FilesSource([path]), design)

    def choose_files(self):
        files, _ = QFileDialog.getOpenFileNames(self, "Open one or more spreadsheets", str(Path.home()),
                                                "Spreadsheets (*.xlsx *.xlsm *.xls *.csv *.tsv)")
        if files:
            self.set_source(FilesSource(files))

    def choose_folder(self):
        start = str(self.source.folder) if isinstance(self.source, FolderSource) else str((onedrive_folders() or [Path.home()])[0])
        d = QFileDialog.getExistingDirectory(self, "Choose the folder with your Excel files (a synced OneDrive / SharePoint folder works too)", start)
        if d:
            self.set_source(FolderSource(d, settings().value("subfolders", False, type=bool)))

    def toggle_subfolders(self, on):
        settings().setValue("subfolders", on)
        if isinstance(self.source, FolderSource):
            self.set_source(FolderSource(self.source.folder, on), design=False)

    def dragEnterEvent(self, e):
        urls = e.mimeData().urls() if e.mimeData().hasUrls() else []
        if any(u.toLocalFile().lower().endswith(FILE_TYPES) or Path(u.toLocalFile()).is_dir() for u in urls):
            e.acceptProposedAction()
            if self.drop:
                self.drop.setProperty("over", "true")
                self.drop.style().polish(self.drop)

    def dragLeaveEvent(self, _):
        if self.drop:
            self.drop.setProperty("over", "false")
            self.drop.style().polish(self.drop)

    def dropEvent(self, e):
        paths = [Path(u.toLocalFile()) for u in e.mimeData().urls()]
        folders = [p for p in paths if p.is_dir()]
        files = [p for p in paths if p.suffix.lower() in FILE_TYPES]
        if folders:
            self.set_source(FolderSource(folders[0], settings().value("subfolders", False, type=bool)))
        elif files:
            self.set_source(FilesSource(files))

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
        self.run = claude_cli.ClaudeRun(self.claude, out, self.group["files"], self.group["title"], SYSTEM, settings().value("model", "sonnet"))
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
        m.addAction("Open folder…", self.choose_folder)
        m.addAction("Open files…", self.choose_files)
        if isinstance(self.source, FolderSource):
            sub = m.addAction("Include subfolders")
            sub.setCheckable(True)
            sub.setChecked(self.source.subfolders)
            sub.triggered.connect(self.toggle_subfolders)
        if len(self.groups) > 1:
            dm = m.addMenu("Data")
            for g in self.groups:
                act = dm.addAction(g["title"], lambda k=g["key"]: self.choose_group(k))
                act.setCheckable(True)
                act.setChecked(self.group is not None and g["key"] == self.group["key"])
        if self.group and len(self.group["files"]) == 1:
            try:
                names = read_workbook(self.group["files"][0]["path"])["names"]
            except Exception:  # the menu still works if the file is busy
                names = []
            if len(names) > 1:
                sm = m.addMenu("Sheet")
                for n in names:
                    act = sm.addAction(n, lambda n=n: self.choose_sheet(n))
                    act.setCheckable(True)
                    act.setChecked(n == self.group["files"][0]["sheet"])
        if self.group and len(self.group["files"]) > 1:
            fm = m.addMenu(f"Files in this dashboard ({len(self.group['files'])})")
            for f in self.group["files"][:30]:
                fm.addAction(Path(f["path"]).name).setEnabled(False)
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
    menu.addAction("Open folder…", card.choose_folder)
    menu.addAction("Open files…", card.choose_files)
    menu.addSeparator()
    menu.addAction("Quit Excel Insight", app.quit)
    tray.setContextMenu(menu)
    tray.activated.connect(lambda r: (card.setVisible(not card.isVisible()), card.raise_()) if r == QSystemTrayIcon.Trigger else None)
    tray.show()

    card.show()
    args = [Path(a) for a in sys.argv[1:] if Path(a).suffix.lower() in FILE_TYPES or Path(a).is_dir()]
    saved = Source.from_config(json.loads(settings().value("source", "null") or "null"))
    if args and args[0].is_dir():
        card.set_source(FolderSource(args[0]))
    elif args:
        card.set_source(FilesSource(args))
    elif saved:  # come back to the same folder or files, with fresh numbers
        card.set_source(saved, design=False)
    sys.exit(app.exec())
