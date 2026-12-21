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

def read_workbook(path: str | Path) -> dict:
    """Returns {"sheets": {name: rows}, "names": [...], "best": name}."""
    path = Path(path)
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
_ID_RE = re.compile(r"(^|\s)(id|code|pin|phone|zip|no\.?)$", re.I)


class Dataset:
    """One sheet, cleaned and typed."""

    def __init__(self, rows: list[list], file: str = "", sheet: str = ""):
        self.file, self.sheet = file, sheet
        rows = [r for r in rows if r and any(not _empty(c) for c in r)]
        hi = next((i for i, r in enumerate(rows) if sum(not _empty(c) for c in r) >= 2), 0)
        head = rows[hi] if rows else []
        head = [f"Column {i + 1}" if _empty(h) else str(h).strip() for i, h in enumerate(head)]
        body_all = rows[hi + 1:]
        body = [r for r in body_all if not any(isinstance(c, str) and _TOTAL_RE.match(c.strip()) for c in r)]
        self.dropped = len(body_all) - len(body)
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
        self.n = len(body)
        self.cols = []
        for i, name in enumerate(head):
            raw = [r[i] if i < len(r) else None for r in body]
            filled = [v for v in raw if not _empty(v)]
            nums = [x for x in (to_num(v) for v in filled) if x is not None]
            dates = [x for x in (to_date(v) for v in filled) if x is not None]
            distinct = len({str(v) for v in filled})
            if filled and len(dates) >= len(filled) * 0.8:
                ctype, values = "date", [to_date(v) for v in raw]
            elif filled and len(nums) >= len(filled) * 0.8 and not _ID_RE.search(name):
                ctype, values = "num", [to_num(v) for v in raw]
            else:
                ctype = "cat" if distinct <= max(60, len(filled) * 0.5) else "text"
                values = [None if _empty(v) else str(v).strip() for v in raw]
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
        g = self._getter(m)
        return stats([g(i) for i in idx]).get(agg)

    def _metric(self, idx, m):
        v = self._agg(idx, m)
        if m.get("divideBy"):
            d = self._agg(idx, m["divideBy"])
            v = (v / d) if (v is not None and d) else None
        return v

    # ------------------------------------------------------------------ main calculation
    def compute(self, spec: dict) -> dict:
        metrics = (spec.get("metrics") or [{"agg": "count"}])[:6]
        base = [i for i in range(self.n) if self._passes(i, spec.get("filters"))]

        def sub(idx, m):
            return [i for i in idx if self._passes(i, m.get("filters"))] if m.get("filters") else idx

        if spec.get("kind") == "kpis" or not spec.get("groupBy"):
            return {"kind": spec.get("kind"), "metrics": metrics, "isTime": False, "totalGroups": 1,
                    "rows": [{"group": "All", "values": [self._metric(sub(base, m), m) for m in metrics], "rows": len(base)}]}
        gc = self.col(spec["groupBy"])
        is_time = gc["type"] == "date"
        bucket = spec.get("timeBucket") or self.bucket or "month"
        groups: dict[str, list[int]] = {}
        for i in base:
            v = gc["values"][i]
            if v is None:
                continue
            k = bucket_key(v, bucket) if is_time else str(v)
            groups.setdefault(k, []).append(i)
        rows = [{"group": k, "values": [self._metric(sub(idx, m), m) for m in metrics], "rows": len(idx)} for k, idx in groups.items()]
        if is_time:
            rows.sort(key=lambda r: r["group"])
        else:
            rows.sort(key=lambda r: (r["values"][0] if r["values"][0] is not None else 0), reverse=spec.get("sort") != "asc")
        total = len(rows)
        rows = rows[-60:] if is_time else rows[: min(int(spec.get("top") or 12), 40)]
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
        return {"file": self.file, "sheet": self.sheet, "rows": self.n, "totalRowsSkipped": self.dropped,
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
