"""Excel Insight - analysis engine.

Reads Excel/CSV files, works out what each column is (number, date, category, text)
and runs exact calculations on every row. Claude never sees the raw file: it gets a
short profile and asks this engine for numbers through the MCP tools in server.py.
"""
from __future__ import annotations

import csv
import math
import re
import statistics
from datetime import datetime, date, timedelta
from pathlib import Path

# --------------------------------------------------------------------------- reading

_CACHE: dict = {}


def read_workbook(path: str | Path) -> dict:
    """Returns {"sheets": {name: rows}, "names": [...], "best": name}. Cached until the file changes."""
    path = Path(path)
    st = path.stat()
    key = (str(path), st.st_mtime, st.st_size)
    if key in _CACHE:
        return _CACHE[key]
    result = _read_workbook(path)
    if len(_CACHE) > 40:
        _CACHE.clear()
    _CACHE[key] = result
    return result


def _read_workbook(path: Path) -> dict:
    ext = path.suffix.lower()
    sheets: dict[str, list[list]] = {}
    if ext in (".csv", ".tsv", ".txt"):
        raw = path.read_bytes()
        text = None
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        try:
            dialect = csv.Sniffer().sniff(text[:5000], delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel_tab if ext == ".tsv" else csv.excel
        sheets[path.stem] = [row for row in csv.reader(text.splitlines(), dialect)]
    elif ext == ".xls":
        try:
            import xlrd  # optional, only for old .xls files
        except ImportError as e:
            raise ValueError("Old .xls files need the 'xlrd' package (pip install xlrd), or save the file as .xlsx.") from e
        book = xlrd.open_workbook(str(path))
        for sh in book.sheets():
            rows = []
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        row.append(xlrd.xldate_as_datetime(cell.value, book.datemode))
                    elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        row.append(None)
                    else:
                        row.append(cell.value)
                rows.append(row)
            sheets[sh.name] = rows
    else:
        import openpyxl
        wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
        for ws in wb.worksheets:
            sheets[ws.title] = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    names = [n for n, rows in sheets.items() if len(rows) > 1]
    if not names:
        raise ValueError("This file looks empty.")
    best = max(names, key=lambda n: len(sheets[n]))
    return {"sheets": sheets, "names": names, "best": best}


_DATE_RE = re.compile(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}|^\d{1,2}[-/ ]([A-Za-z]{3}|\d{1,2})[-/ ]\d{2,4}")
_DATE_FORMATS = ("%Y-%m-%d", "%Y/%m/%d", "%d-%m-%Y", "%d/%m/%Y", "%d-%b-%Y", "%d %b %Y", "%d-%b-%y", "%d/%m/%y", "%m/%d/%Y")


def to_num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) if math.isfinite(v) else None
    if not isinstance(v, str):
        return None
    s = re.sub(r"[,₹$€£%\s]", "", v)
    if not s:
        return None
    try:
        x = float(s)
        return x if math.isfinite(x) else None
    except ValueError:
        return None


def to_date(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, str) and _DATE_RE.match(v.strip()):
        s = v.strip().split("T")[0].split(" ")[0] if re.match(r"^\d{4}", v.strip()) else v.strip()
        for f in _DATE_FORMATS:
            try:
                return datetime.strptime(s, f)
            except ValueError:
                continue
    return None


def _empty(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


_TOTAL_RE = re.compile(r"^(grand\s*|sub\s*)?totals?:?$", re.I)
_ID_RE = re.compile(r"(^|\s)(id|code|pin|phone|zip|no\.?|number|center|centre|account|material|plant|gl|vendor|customer)$", re.I)


def key_str(v) -> str:
    """Text for a group or category: 1372003411.0 -> "1372003411", dates -> 2026-12-19."""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime):
        return f"{v.year}-{v.month:02d}-{v.day:02d}"
    return str(v).strip()


def split_header(rows: list[list]):
    """Finds the header row (skipping title lines), drops "Total" rows. Returns (header, body, dropped_count)."""
    rows = [r for r in rows if r and any(not _empty(c) for c in r)]
    hi = next((i for i, r in enumerate(rows) if sum(not _empty(c) for c in r) >= 2), 0)
    head = rows[hi] if rows else []
    head = [f"Column {i + 1}" if _empty(h) else str(h).strip() for i, h in enumerate(head)]
    body_all = [list(r) for r in rows[hi + 1:]]
    body = [r for r in body_all if not any(isinstance(c, str) and _TOTAL_RE.match(c.strip()) for c in r)]
    width = max([len(head)] + [len(r) for r in body])
    while len(head) < width:
        head.append(f"Column {len(head) + 1}")
    seen = {}
    for i, h in enumerate(head):  # make names unique
        if h.lower() in seen:
            seen[h.lower()] += 1
            head[i] = f"{h} ({seen[h.lower()]})"
        else:
            seen[h.lower()] = 1
    return head, body, len(body_all) - len(body)


def layout_key(path: str | Path) -> tuple[str, str]:
    """(key, sheet): files with the same column names share a key and are combined into one dashboard."""
    wb = read_workbook(path)
    head, _, _ = split_header(wb["sheets"][wb["best"]])
    return "|".join(sorted(h.lower() for h in head if not h.startswith("Column "))), wb["best"]


def group_files(paths: list[str | Path]) -> list[dict]:
    """Groups files by layout. Returns [{"key", "title", "files": [{"path","sheet"}], "latest", "errors"}], biggest first."""
    groups: dict[str, dict] = {}
    errors = []
    for p in paths:
        p = Path(p)
        try:
            key, sheet = layout_key(p)
        except Exception as e:  # unreadable or empty files are reported, not fatal
            errors.append(f"{p.name}: {e}")
            continue
        g = groups.setdefault(key, {"key": key, "files": [], "latest": 0.0})
        g["files"].append({"path": str(p), "sheet": sheet})
        g["latest"] = max(g["latest"], p.stat().st_mtime)
    out = []
    for g in groups.values():
        g["files"].sort(key=lambda f: Path(f["path"]).name.lower())
        stems = [Path(f["path"]).stem for f in g["files"]]
        common = _common_prefix(stems).rstrip(" _-.") if len(stems) > 1 else stems[0]
        g["title"] = (common or stems[0]) + (f" ({len(stems)} files)" if len(stems) > 1 else "")
        g["errors"] = errors
        out.append(g)
    out.sort(key=lambda g: (-len(g["files"]), -g["latest"]))
    return out


def _common_prefix(names: list[str]) -> str:
    if not names:
        return ""
    a, b = min(names), max(names)
    i = 0
    while i < len(a) and i < len(b) and a[i].lower() == b[i].lower():
        i += 1
    return a[:i]


class Dataset:
    """One table (a sheet, or several same-layout files combined), cleaned and typed."""

    def __init__(self, rows: list[list], file: str = "", sheet: str = ""):
        head, body, dropped = split_header(rows)
        self.parts = [{"file": file, "sheet": sheet, "rows": len(body)}]
        self._setup(head, body, dropped, file, sheet)

    @classmethod
    def from_files(cls, files: list[dict], title: str = "") -> "Dataset":
        """Several files with the same layout (e.g. daily dumps) become one table with a "Source File" column.
        files: [{"path", "sheet" (optional)}]. Columns missing in some files are left empty for those rows."""
        if len(files) == 1:
            f = files[0]
            wb = read_workbook(f["path"])
            sheet = f.get("sheet") if f.get("sheet") in wb["sheets"] else wb["best"]
            return cls(wb["sheets"][sheet], Path(f["path"]).name, sheet)
        heads, bodies, parts, dropped = [], [], [], 0
        for f in files:
            wb = read_workbook(f["path"])
            sheet = f.get("sheet") if f.get("sheet") in wb["sheets"] else wb["best"]
            h, b, d = split_header(wb["sheets"][sheet])
            heads.append(h); bodies.append(b); dropped += d
            parts.append({"file": Path(f["path"]).name, "sheet": sheet, "rows": len(b)})
        union, index = [], {}
        for h in heads:
            for name in h:
                if name.lower() not in index:
                    index[name.lower()] = len(union); union.append(name)
        src = "Source File" if "source file" not in index else "Source File (added)"
        body = []
        for h, b, p in zip(heads, bodies, parts):
            pos = [index[n.lower()] for n in h]
            for r in b:
                row = [None] * len(union)
                for j, k in enumerate(pos):
                    if j < len(r):
                        row[k] = r[j]
                body.append(row + [p["file"]])
        obj = cls.__new__(cls)
        obj.parts = parts
        obj._setup(union + [src], body, dropped, title or f"{len(files)} files", "")
        return obj

    def _setup(self, head, body, dropped, file, sheet):
        self.file, self.sheet, self.dropped = file, sheet, dropped
        self.n = len(body)
        self.cols = []
        for i, name in enumerate(head):
            raw = [r[i] if i < len(r) else None for r in body]
            filled = [v for v in raw if not _empty(v)]
            nums = [x for x in (to_num(v) for v in filled) if x is not None]
            dates = [x for x in (to_date(v) for v in filled) if x is not None]
            distinct = len({key_str(v) for v in filled})
            if filled and len(dates) >= len(filled) * 0.8:
                ctype, values = "date", [to_date(v) for v in raw]
            elif filled and len(nums) >= len(filled) * 0.8 and not _ID_RE.search(name):
                ctype, values = "num", [to_num(v) for v in raw]
            else:
                ctype = "cat" if distinct <= max(60, len(filled) * 0.5) else "text"
                values = [None if _empty(v) else key_str(v) for v in raw]
            self.cols.append({"name": name, "type": ctype, "values": values, "filled": len(filled), "distinct": distinct})
        # natural time bucket for trends
        self.bucket, self.last_date, self.partial = None, None, False
        dc = next((c for c in self.cols if c["type"] == "date"), None)
        if dc:
            ds = [d for d in dc["values"] if d]
            lo, hi_d = min(ds), max(ds)
            span = (hi_d - lo).days
            self.bucket = "day" if span <= 31 else "week" if span <= 120 else "month" if span <= 3 * 366 else "quarter" if span <= 6 * 366 else "year"
            self.last_date = hi_d
            self.partial = self.bucket != "day" and bucket_key(hi_d + timedelta(days=1), self.bucket) == bucket_key(hi_d, self.bucket)

    # ------------------------------------------------------------------ helpers
    def col(self, name):
        key = str(name or "").strip().lower()
        for c in self.cols:
            if c["name"].lower() == key:
                return c
        raise ValueError(f'Unknown column "{name}". Columns are: ' + ", ".join(c["name"] for c in self.cols))

    def auto_pick(self):
        """Most likely main number, breakdown and date column (for the widget's quick view)."""
        m = None
        for pat in (r"revenue|sales|amount|turnover|value|ctc|salary|spend|expense", r"actual|output|produced|net|total",
                    r"qty|quantity|units|count|volume", r"price|cost"):
            m = next((c for c in self.cols if c["type"] == "num" and re.search(pat, c["name"], re.I)), None)
            if m:
                break
        m = m or next((c for c in self.cols if c["type"] == "num"), None)
        cats = [c for c in self.cols if c["type"] == "cat" and 1 < c["distinct"] <= 40]
        g = next((c for c in cats if re.search(r"region|category|product|segment|type|branch|zone|state|city|department|channel|line|plant", c["name"], re.I)), cats[0] if cats else None)
        d = next((c for c in self.cols if c["type"] == "date"), None)
        return m, g, d

    def _passes(self, i, filters):
        for f in filters or []:
            c = self.col(f.get("column"))
            v, w, op = c["values"][i], f.get("value"), f.get("op") or "eq"
            if v is None:
                return False
            if op == "last_days":  # rows in the last N days of the data (relative to the latest date in that column)
                if c["type"] != "date":
                    raise ValueError(f"last_days needs a date column; {c['name']} is not one.")
                if v <= self._latest(c) - timedelta(days=float(w)):
                    return False
                continue
            if c["type"] == "date":
                w = to_date(w) if not isinstance(w, list) else [to_date(x) for x in w]
            elif c["type"] == "num":
                w = to_num(w) if not isinstance(w, list) else [to_num(x) for x in w]
            else:
                v = str(v).lower()
                w = [str(x).lower() for x in w] if isinstance(w, list) else str(w).lower()
            try:
                ok = {
                    "eq": (v in w) if isinstance(w, list) else v == w,
                    "in": isinstance(w, list) and v in w,
                    "neq": v != w,
                    "gt": w is not None and v > w, "lt": w is not None and v < w,
                    "gte": w is not None and v >= w, "lte": w is not None and v <= w,
                    "contains": str(w) in str(v),
                }[op]
            except (KeyError, TypeError):
                raise ValueError(f"Filter on {c['name']} could not be applied (op {op}).")
            if not ok:
                return False
        return True

    def _latest(self, c):
        key = "_max_" + c["name"]
        if key not in self.__dict__:
            self.__dict__[key] = max(d for d in c["values"] if d)
        return self.__dict__[key]

    def _getter(self, m):
        if m.get("expr"):
            expr = m["expr"]
            names = re.findall(r"\[([^\]]+)\]", expr)
            cs = [self.col(n) for n in names]

            def g(i):
                s = expr
                for n, c in zip(names, cs):
                    v = c["values"][i]
                    if v is None or not isinstance(v, float):
                        return None
                    s = s.replace(f"[{n}]", f"({v!r})")
                r = arith(s)
                return r if r is not None and math.isfinite(r) else None
            return g
        if not m.get("measure"):
            return lambda i: 1.0
        c = self.col(m["measure"])
        if c["type"] != "num":
            raise ValueError(f'"{m["measure"]}" is not a number column')
        return lambda i: c["values"][i]

    def _agg(self, idx, m):
        agg = m.get("agg") or ("sum" if (m.get("measure") or m.get("expr")) else "count")
        if agg == "count":
            return float(len(idx))
        if agg == "distinct":
            c = self.col(m.get("measure") or m.get("column"))
            return float(len({c["values"][i] for i in idx if c["values"][i] is not None}))
        if agg in ("latest", "earliest"):
            c = self.col(m.get("measure") or m.get("column"))
            if c["type"] != "date":
                raise ValueError(f"{agg} needs a date column; {c['name']} is not one.")
            ds = [c["values"][i] for i in idx if c["values"][i] is not None]
            return (max(ds) if agg == "latest" else min(ds)) if ds else None
        g = self._getter(m)
        return stats([g(i) for i in idx]).get(agg)

    def _filtered(self, idx, m):
        return [i for i in idx if self._passes(i, m.get("filters"))] if m.get("filters") else idx

    def _metric(self, idx, m):
        """A metric's own filters apply to it only; a divideBy metric has its own filters (e.g. rate = resigned / all)."""
        v = self._agg(self._filtered(idx, m), m)
        if m.get("divideBy") and not isinstance(v, datetime):
            d = self._agg(self._filtered(idx, m["divideBy"]), m["divideBy"])
            v = (v / d) if (v is not None and d) else None
        return v

    # ------------------------------------------------------------------ main calculation
    def compute(self, spec: dict) -> dict:
        metrics = (spec.get("metrics") or [{"agg": "count"}])[:6]
        base = [i for i in range(self.n) if self._passes(i, spec.get("filters"))]


        if spec.get("kind") == "kpis" or not spec.get("groupBy"):
            return {"kind": spec.get("kind"), "metrics": metrics, "isTime": False, "totalGroups": 1,
                    "rows": [{"group": "All", "values": [self._metric(base, m) for m in metrics], "rows": len(base)}]}
        gc = self.col(spec["groupBy"])
        is_time = gc["type"] == "date"
        bucket = spec.get("timeBucket") or self.bucket or "month"
        groups: dict[str, list[int]] = {}
        for i in base:
            v = gc["values"][i]
            if v is None:
                continue
            k = bucket_key(v, bucket) if is_time else key_str(v)
            groups.setdefault(k, []).append(i)
        rows = [{"group": k, "values": [self._metric(idx, m) for m in metrics], "rows": len(idx), "_idx": idx} for k, idx in groups.items()]
        if is_time:
            rows.sort(key=lambda r: r["group"])
        else:
            rows.sort(key=lambda r: (r["values"][0] if r["values"][0] is not None else 0), reverse=spec.get("sort") != "asc")
        total = len(rows)
        if is_time:
            rows = rows[-60:]
        else:
            top = min(int(spec.get("top") or 12), 40)
            rest = rows[top:]
            rows = rows[:top]
            additive = all((m.get("agg") or "sum") in ("sum", "count") and not m.get("divideBy") for m in metrics)
            if spec.get("others") and rest and additive:
                idx = [i for r in rest for i in r["_idx"]]
                rows.append({"group": "Others", "values": [self._metric(idx, m) for m in metrics], "rows": len(idx), "others": True})
        for r in rows:
            r.pop("_idx", None)
        return {"kind": spec.get("kind"), "metrics": metrics, "isTime": is_time, "bucket": bucket, "totalGroups": total, "rows": rows}

    def find_rows(self, filters=None, sortBy=None, order="desc", limit=10):
        idx = [i for i in range(self.n) if self._passes(i, filters)]
        if sortBy:
            c = self.col(sortBy)
            idx.sort(key=lambda i: (c["values"][i] is not None, c["values"][i] if c["values"][i] is not None else 0), reverse=order != "asc")
        return {"matches": len(idx), "rows": [self.row_dict(i) for i in idx[: min(int(limit or 10), 15)]]}

    def row_dict(self, i):
        out = {}
        for c in self.cols:
            v = c["values"][i]
            out[c["name"]] = bucket_key(v, "day") if isinstance(v, datetime) else (round(v, 4) if isinstance(v, float) else v)
        return out

    def profile(self) -> dict:
        cols = []
        for c in self.cols:
            o = {"name": c["name"], "type": c["type"], "filled": c["filled"]}
            if c["type"] == "num":
                s = stats(c["values"])
                o.update({k: _round(s.get(k)) for k in ("sum", "mean", "median", "min", "max")})
            elif c["type"] == "date":
                ds = [d for d in c["values"] if d]
                o["from"], o["to"] = bucket_key(min(ds), "day"), bucket_key(max(ds), "day")
            else:
                o["distinct"] = c["distinct"]
                o["examples"] = [f'{r["group"]} ({r["rows"]})' for r in self.compute({"kind": "bar", "groupBy": c["name"], "top": 6})["rows"]]
            cols.append(o)
        return {"file": self.file, "sheet": self.sheet, "rows": self.n,
                "sourceFiles": self.parts if len(self.parts) > 1 else None, "totalRowsSkipped": self.dropped,
                "suggestedTimeBucket": self.bucket, "lastDate": bucket_key(self.last_date, "day") if self.last_date else None,
                "lastPeriodIncomplete": self.partial, "columns": cols, "firstRows": [self.row_dict(i) for i in range(min(4, self.n))]}


# --------------------------------------------------------------------------- maths

def stats(vals) -> dict:
    a = sorted(v for v in vals if v is not None and isinstance(v, (int, float)) and math.isfinite(v))
    n = len(a)
    if not n:
        return {"n": 0}
    s = math.fsum(a)
    return {"n": n, "sum": s, "mean": s / n, "median": statistics.median(a), "min": a[0], "max": a[-1],
            "sd": statistics.stdev(a) if n > 1 else 0.0}


def bucket_key(d: datetime, b: str) -> str:
    y, m = d.year, d.month
    if b == "year":
        return str(y)
    if b == "quarter":
        return f"{y}-Q{(m - 1) // 3 + 1}"
    if b == "day":
        return f"{y}-{m:02d}-{d.day:02d}"
    if b == "week":
        t = datetime(y, 1, 1)
        days = (datetime(y, m, d.day) - t).total_seconds() / 86400
        return f"{y}-W{math.ceil((days + (t.weekday() + 1) % 7 + 1) / 7):02d}"
    return f"{y}-{m:02d}"


def arith(src: str):
    """Tiny calculator for + - * / and brackets (no eval)."""
    toks = re.findall(r"\d*\.?\d+(?:[eE][+-]?\d+)?|[()+\-*/]|\S", src)
    pos = 0

    def bad():
        raise ValueError("A formula can only use number columns, numbers and + - * / ( )")

    def atom():
        nonlocal pos
        if pos >= len(toks):
            bad()
        k = toks[pos]; pos += 1
        if k == "-":
            return -atom()
        if k == "+":
            return atom()
        if k == "(":
            v = add()
            if pos >= len(toks) or toks[pos] != ")":
                bad()
            pos += 1
            return v
        try:
            return float(k)
        except ValueError:
            bad()

    def mul():
        nonlocal pos
        v = atom()
        while pos < len(toks) and toks[pos] in "*/":
            op = toks[pos]; pos += 1
            r = atom()
            if op == "*":
                v *= r
            else:
                v = v / r if r else float("nan")
        return v

    def add():
        nonlocal pos
        v = mul()
        while pos < len(toks) and toks[pos] in "+-":
            op = toks[pos]; pos += 1
            v = v + mul() if op == "+" else v - mul()
        return v

    v = add()
    if pos != len(toks):
        bad()
    return v


def _round(x):
    if isinstance(x, datetime):
        return bucket_key(x, "day")
    return None if x is None else float(f"{x:.6g}")


def brief(r: dict) -> dict:
    """Compact form of a result for Claude."""
    return {"groups": r.get("totalGroups"),
            "rows": [[x["group"], *[_round(v) for v in x["values"]], x["rows"]] for x in r["rows"]]}


# --------------------------------------------------------------------------- number formatting (Indian style)

def fmt_num(x, digits=2):
    if x is None or not math.isfinite(x):
        return "–"
    neg, x = x < 0, abs(x)
    s = f"{x:.{digits}f}".rstrip("0").rstrip(".") if digits else f"{round(x):d}"
    whole, _, frac = s.partition(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        head = ",".join([head[max(0, i - 2):i] for i in range(len(head), 0, -2)][::-1])
        whole = head + "," + tail
    return ("-" if neg else "") + whole + ("." + frac if frac else "")


def compact(x):
    if x is None or not math.isfinite(x):
        return "–"
    a = abs(x)
    if a >= 1e7:
        return f"{x / 1e7:.1f}Cr".replace(".0Cr", "Cr")
    if a >= 1e5:
        return f"{x / 1e5:.1f}L".replace(".0L", "L")
    return fmt_num(x, 2 if a < 100 else 0)


def fmt_value(x, percent=False):
    if percent:
        return "–" if x is None or not math.isfinite(x) else f"{x * 100:.1f}%"
    return compact(x)


# --------------------------------------------------------------------------- dashboards

def fmt_inr(x):
    if x is None or not math.isfinite(x):
        return "–"
    a, sign = abs(x), "-" if x < 0 else ""
    if a >= 1e7:
        return f"{sign}₹{a / 1e7:.2f} Cr"
    if a >= 1e5:
        return f"{sign}₹{a / 1e5:.2f} L"
    return f"{sign}₹{fmt_num(a, 0 if a >= 100 else 2)}"


def display(v, fmt: str | None) -> str:
    """Formats a dashboard value: inr, number, percent, date or decimal."""
    if v is None:
        return "–"
    if isinstance(v, datetime) or fmt == "date":
        return v.strftime("%d %b %Y").lstrip("0") if isinstance(v, datetime) else str(v)
    if not isinstance(v, (int, float)) or not math.isfinite(v):
        return "–"
    if fmt == "inr":
        return fmt_inr(v)
    if fmt == "percent":
        return f"{v * 100:.1f}%"
    if fmt == "decimal":
        return fmt_num(v, 2)
    if abs(v) >= 1e7:
        return compact(v)
    return fmt_num(v, 0 if float(v).is_integer() or abs(v) >= 100 else 2)


def _metric_of(item: dict) -> dict:
    return {k: item[k] for k in ("measure", "column", "expr", "agg", "divideBy", "filters") if item.get(k) is not None}


def dashboard(ds: "Dataset", spec: dict) -> dict:
    """Computes every number of a dashboard spec from the data. Raises ValueError with a readable message."""
    tiles = []
    for t in (spec.get("tiles") or [])[:8]:
        m = _metric_of(t)
        r = ds.compute({"kind": "kpis", "filters": t.get("filtersAll"), "metrics": [m]})
        v = r["rows"][0]["values"][0]
        tiles.append({"label": t.get("label") or "", "value": v, "text": display(v, t.get("format"))})
    sections = []
    for sct in (spec.get("sections") or [])[:3]:
        m = _metric_of(sct)
        r = ds.compute({"kind": "bar", "groupBy": sct.get("groupBy"), "metrics": [m], "filters": sct.get("filtersAll"),
                        "top": sct.get("top") or 8, "others": sct.get("others", True), "sort": sct.get("sort")})
        rows = [{"name": x["group"], "value": x["values"][0], "text": display(x["values"][0], sct.get("format")),
                 "others": bool(x.get("others"))} for x in r["rows"]]
        sections.append({"title": sct.get("title") or "", "rows": rows})
    return {"title": spec.get("title") or ds.file, "tiles": tiles, "sections": sections}


def signature(ds: "Dataset") -> str:
    """Same columns => same dashboard design can be reused (e.g. tomorrow's dump of the same report)."""
    return "|".join(sorted(f"{c['name'].lower()}:{c['type']}" for c in ds.cols))


def auto_spec(ds: "Dataset") -> dict:
    """A simple first dashboard made without Claude, shown while Claude designs a better one."""
    m, g, d = ds.auto_pick()
    money = bool(m and re.search(r"revenue|sales|amount|value|ctc|salary|spend|cost|price|payroll", m["name"], re.I))
    fmt = "inr" if money else "number"
    tiles = [{"label": "Records", "agg": "count", "format": "number"}]
    if m:
        tiles += [{"label": f"Total {m['name']}", "measure": m["name"], "agg": "sum", "format": fmt},
                  {"label": f"Average {m['name']}", "measure": m["name"], "agg": "mean", "format": fmt},
                  {"label": f"Largest {m['name']}", "measure": m["name"], "agg": "max", "format": fmt}]
    if d:
        tiles.append({"label": f"Latest {d['name']}", "measure": d["name"], "agg": "latest", "format": "date"})
    sections = []
    if g:
        sections.append({"title": f"{m['name'] if m else 'Rows'} by {g['name']}", "groupBy": g["name"],
                         "measure": m["name"] if m else None, "agg": "sum" if m else "count", "format": fmt, "top": 8})
    return {"title": ds.file, "tiles": tiles, "sections": sections}
