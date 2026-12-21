# Excel Insight — dashboard widget for Windows

A small dark dashboard that sits on your desktop. Drop an Excel dump on it (HR, spares, sales, production…) and **Claude designs a one-glance management dashboard**: a title, 6–8 headline numbers and 2 ranked bar lists. Every number is calculated exactly from the file.

- **Right-click → Ask AI to change it**, e.g. "show attrition by department instead of location".
- **Tomorrow's dump of the same report** opens instantly with fresh numbers. The design is remembered per set of columns, so Claude isn't called again.
- **Edit the Excel file and save it**, and the numbers update by themselves.
- **No installer, no admin rights, no API keys.** Sign-in is through the official Claude Code CLI with each person's own Claude account.

## One-time setup

1. **Python 3.10+** from [python.org](https://www.python.org/downloads/). Tick **"Add python.exe to PATH"**.
2. **Claude Code**. In PowerShell:
   ```powershell
   irm https://claude.ai/install.ps1 | iex
   ```
3. Double-click **`run.bat`**. The first run installs the packages (a few minutes). After that it starts in seconds.
4. Drop a file on the widget. If you aren't signed in to Claude yet, it offers to open the sign-in.

## Using it

| Do this | What happens |
|---|---|
| Drop an Excel/CSV on the widget | Quick view straight away, then Claude's dashboard in about 30–60 s |
| Drag the widget | Move it anywhere; it remembers where |
| Right-click | Ask AI to change it · Redesign · Refresh · Open another file · Sheet · Keep on top · Claude model · Start with Windows · Sign-in · Hide · Quit |
| ✕ | Hide it. Click the tray icon near the clock to bring it back |

## How it works

```
Excel file ─► widget (Python, on your PC) ─► dashboard numbers, always calculated locally
                   │
                   └─► claude -p (Claude Code, your login) ── designs the dashboard by calling
                        a local calculator: calculate · find_rows · set_dashboard
```

- Claude never receives the raw file. It gets a short profile (column names and types, totals, a few example rows) and asks the local calculator for exact numbers.
- Claude Code runs with **all built-in tools switched off**. It can only use the 3 calculator tools.
- Saved designs live in `%APPDATA%\ExcelInsight\designs.json`.

## Files

```
run.bat               double-click to start (sets up on first run)
excel_insight.py      entry point
insight/ui.py         the dashboard widget, right-click menu, tray icon
insight/engine.py     reads Excel/CSV, detects column types, exact calculations, dashboard numbers
insight/server.py     local calculator Claude Code talks to (MCP)
insight/claude_cli.py runs Claude Code; sign-in status and login
insight/prompts.py    instructions given to Claude
```

## Troubleshooting

- **Nothing appears after run.bat**: open a terminal in this folder and run `.venv\Scripts\python.exe excel_insight.py` to see the error.
- **"Claude Code is needed"**: install it (step 2), then restart the widget.
- **"Not signed in"**: right-click → Claude sign-in, or run `claude auth login`.
- **"Saved design did not fit this file"**: a column was renamed. Right-click → Redesign with AI.
