"""Excel Insight - MCP server that gives Claude exact calculations on the loaded sheet.

Claude Code starts this as a small helper process (see claude_cli.py). It loads the
spreadsheet once and offers three tools:
  calculate      explore the data with exact numbers
  find_rows      look at example or outlier rows
  set_dashboard  save the dashboard design; the widget computes and shows it
"""
from __future__ import annotations

import functools
import json
import sys
from pathlib import Path
from typing import Any

from .engine import Dataset, brief, dashboard, signature

try:  # mcp 2.x
    from mcp.server.mcpserver import MCPServer as _Server
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP as _Server


def _safe(fn):
    """Return problems (wrong column name, bad formula...) to Claude as a readable message it can fix."""
    @functools.wraps(fn)
    def wrapper(*a, **k):
        try:
            return fn(*a, **k)
        except (ValueError, KeyError, TypeError) as e:
            return {"error": str(e)}
    return wrapper


def build_server(dataset_file: str, out_dir: str):
    cfg = json.loads(Path(dataset_file).read_text(encoding="utf-8"))  # {"title", "files": [{"path", "sheet"}]}
    ds = Dataset.from_files(cfg["files"], cfg.get("title", ""))
    out = Path(out_dir)

    server = _Server("insight", instructions="Exact calculations over every row of the user's spreadsheet, and the dashboard it is shown in.")

    @server.tool()
    @_safe
    def calculate(groupBy: str | None = None, timeBucket: str | None = None, filters: list[dict[str, Any]] | None = None,
                  metrics: list[dict[str, Any]] | None = None, top: int | None = None, sort: str | None = None) -> dict:
        """Run an exact calculation over ALL rows of the sheet and get numbers back. Use it to explore before designing.

        groupBy: a column to break the numbers down by (a date column groups by timeBucket: day, week, month, quarter or year).
        filters: list of {column, op, value}; op is eq, neq, gt, lt, gte, lte, contains, in (value is a list) or
          last_days (value N: rows in the last N days before the latest date in that date column).
        metrics: list of {measure, agg, expr, divideBy, filters}. agg is sum, mean, median, min, max, sd, count,
          distinct (count of different values of the column in measure), latest or earliest (for a date column).
          expr is a per-row formula with column names in square brackets, e.g. "[Revenue]-[Cost]".
          divideBy is another metric, giving a ratio of the two aggregates (e.g. attrition rate = count with filter Status=Resigned
          divided by count). filters inside a metric apply to that metric only.
        top: how many groups (default 12). sort: desc (default) or asc.
        Each result row is [group, metric values..., row count]."""
        return brief(ds.compute({"kind": "table", "groupBy": groupBy, "timeBucket": timeBucket, "filters": filters,
                                 "metrics": metrics, "top": top, "sort": sort}))

    @server.tool()
    @_safe
    def find_rows(filters: list[dict[str, Any]] | None = None, sortBy: str | None = None, order: str = "desc", limit: int = 10) -> dict:
        """Return up to 15 rows (all columns) that match the filters, optionally sorted by a number column."""
        return ds.find_rows(filters, sortBy, order, limit)

    @server.tool()
    @_safe
    def set_dashboard(title: str, tiles: list[dict[str, Any]], sections: list[dict[str, Any]]) -> dict:
        """Save the dashboard the user will see. The widget recomputes every number from the data, so describe each
        number as a calculation, never as a fixed value. Returns the computed values so you can check them.

        title: short title, e.g. "HR Headcount Overview" or "Maintenance Spares Consumption - Plant 1310 (Dec 2026)".
        tiles: 4 to 8 headline numbers, shown two per row. Each tile: {label, measure, agg, expr, divideBy, filters, format}
          with the same meaning as a calculate metric. format is one of inr (rupees: shown as ₹4.53 Cr, ₹1.96 L, ₹4,238),
          number, percent (for ratios; 0.23 is shown as 23.0%), decimal or date (for latest/earliest).
          Labels are short, e.g. "Active Headcount", "Attrition Rate", "Spend - Last 7 Days".
        sections: 1 or 2 ranked bar lists. Each: {title, groupBy, measure, agg, expr, divideBy, filters, format, top, others}.
          top = how many bars (default 8); others = true adds a grey "Others" bar for the rest (only for sum or count).
          Use filtersAll on a tile or section to filter it as a whole.
        If the data was combined from several files, the "Source File" column says which file each row came from."""
        spec = {"title": title, "tiles": tiles, "sections": sections}
        result = dashboard(ds, spec)
        (out / "dashboard.json").write_text(json.dumps({"spec": spec, "signature": signature(ds)}, default=str), encoding="utf-8")
        return {"saved": True, "title": result["title"],
                "tiles": [f"{t['label']}: {t['text']}" for t in result["tiles"]],
                "sections": [{s["title"]: [f"{r['name']}: {r['text']}" for r in s["rows"]]} for s in result["sections"]]}

    return server


def main(argv: list[str]) -> None:
    args = dict(zip(argv[::2], argv[1::2]))
    build_server(args["--dataset"], args["--out"]).run()


if __name__ == "__main__":
    main(sys.argv[1:])
