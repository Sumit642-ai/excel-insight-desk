"""Excel Insight - MCP server that gives Claude exact calculations on the loaded sheet.

Claude Code starts this as a small helper process (see claude_cli.py). It loads the
spreadsheet once, then answers three tools: calculate, make_chart and find_rows.
Charts are written to charts.json in the session folder so the app can draw them.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

from .engine import Dataset, brief, read_workbook

try:  # mcp 2.x
    from mcp.server.mcpserver import MCPServer as _Server
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP as _Server


def _safe(fn):
    """Return problems (wrong column name, bad formula...) to Claude as a readable message it can fix."""
    import functools

    @functools.wraps(fn)
    def wrapper(*a, **k):
        try:
            return fn(*a, **k)
        except (ValueError, KeyError, TypeError) as e:
            return {"error": str(e)}
    return wrapper


def build_server(file: str, sheet: str, out_dir: str):
    wb = read_workbook(file)
    ds = Dataset(wb["sheets"][sheet], Path(file).name, sheet)
    out = Path(out_dir)
    charts_file = out / "charts.json"

    def load_charts() -> dict:
        try:
            return json.loads(charts_file.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}

    server = _Server("insight", instructions="Exact calculations over every row of the user's spreadsheet.")

    @server.tool()
    @_safe
    def calculate(groupBy: str | None = None, timeBucket: str | None = None, filters: list[dict[str, Any]] | None = None,
                  metrics: list[dict[str, Any]] | None = None, top: int | None = None, sort: str | None = None) -> dict:
        """Run an exact calculation over ALL rows of the sheet and get numbers back. Nothing is shown to the user.

        groupBy: a column to break the numbers down by (a date column groups by timeBucket: day, week, month, quarter or year).
        filters: list of {column, op, value}; op is eq, neq, gt, lt, gte, lte, contains or in (value is a list for in).
        metrics: list of {measure, agg, expr, divideBy, filters, label, percent}. measure is a number column; agg is sum, mean,
          median, min, max, sd or count; expr is a per-row formula with column names in square brackets such as "[Revenue]-[Cost]";
          divideBy is another metric, giving a ratio of the two aggregates (e.g. margin); filters apply to that metric only.
        top: how many groups to return (default 12). sort: desc (default) or asc.
        Each result row is [group, metric values..., row count]."""
        return brief(ds.compute({"kind": "table", "groupBy": groupBy, "timeBucket": timeBucket, "filters": filters,
                                 "metrics": metrics, "top": top, "sort": sort}))

    @server.tool()
    @_safe
    def make_chart(kind: str, metrics: list[dict[str, Any]], title: str | None = None, note: str | None = None,
                   groupBy: str | None = None, timeBucket: str | None = None, filters: list[dict[str, Any]] | None = None,
                   top: int | None = None, sort: str | None = None) -> dict:
        """Create a chart for the report from ALL rows. Returns its id and numbers. Then write [[chart:ID]] alone on its own
        line in your answer where the chart should appear.

        kind: "kpis" = headline tiles, one per metric (no groupBy; each metric may have its own filters, a label and a short
        "sub" note); "line" = trend over a date column (groupBy the date column, up to 3 metrics); "bar" = ranking of a category
        (first metric only); "table" = several metrics per group.
        title: a short title that states the finding, e.g. "North brings in a quarter of revenue".
        metrics, groupBy, timeBucket, filters, top and sort work as in calculate. Set percent true on ratio metrics."""
        spec = {"kind": kind, "title": title, "note": note, "groupBy": groupBy, "timeBucket": timeBucket,
                "filters": filters, "metrics": metrics, "top": top, "sort": sort}
        data = ds.compute(spec)
        charts = load_charts()
        cid = max([int(k) for k in charts] + [0]) + 1
        charts[str(cid)] = {"spec": spec, "data": data}
        charts_file.write_text(json.dumps(charts, default=str), encoding="utf-8")
        return {"id": cid, "placeholder": f"[[chart:{cid}]]", **brief(data)}

    @server.tool()
    @_safe
    def find_rows(filters: list[dict[str, Any]] | None = None, sortBy: str | None = None, order: str = "desc", limit: int = 10) -> dict:
        """Return up to 15 rows (all columns) that match the filters, optionally sorted by a number column.
        Use it to look at outliers or examples."""
        return ds.find_rows(filters, sortBy, order, limit)

    return server


def main(argv: list[str]) -> None:
    args = dict(zip(argv[::2], argv[1::2]))
    server = build_server(args["--file"], args["--sheet"], args["--out"])
    server.run()


if __name__ == "__main__":
    main(sys.argv[1:])
