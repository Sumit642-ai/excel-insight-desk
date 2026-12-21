# Excel Insight — Python widget for Windows

A small always-on-top widget for your Windows desktop. Drop an Excel or CSV file on it and you instantly see the key numbers. Click **Full report with Claude** and Claude analyses every row and writes a report with charts. You can ask follow-up questions and save the report as a web page to e-mail.

- **No installer, no admin rights.** It's a plain Python script.
- **Sign-in is handled by the official Claude Code CLI.** Each person uses their own Claude account. The script never sees a password, token or key.

## How it works

```
 your Excel file ──► widget (Python) ──► 4 headline numbers + trend   (free, on your PC)
                          │
                          └─► "Full report" ──► claude -p  (Claude Code, your own login)
                                                   │
                                                   └─► calls our calculator (MCP server, on your PC)
                                                        calculate · make_chart · find_rows
```

- Claude **never gets the raw file**. It gets a short profile (column names and types, totals, a few example rows) and asks the local calculator for exact numbers.
- Claude Code runs with **all its built-in tools switched off** (`--tools ""`). It can only use the 3 calculator tools. It can't read your files, run commands or browse.

## One-time setup (each person)

1. **Python 3.10+.** Download it from [python.org](https://www.python.org/downloads/) and tick **"Add python.exe to PATH"** during setup.
2. **Claude Code.** Open PowerShell and paste:
   ```powershell
   irm https://claude.ai/install.ps1 | iex
   ```
   (Guide: https://code.claude.com/docs/en/setup)
3. **Sign in.** The widget shows a **Sign in with Claude** button the first time. It opens Claude Code's own login in your browser. You can also run `claude auth login` yourself.
   Works with a Claude Pro/Max/Team/Enterprise plan, or an Anthropic Console account.

## Run it

Double-click **`run.bat`**.
- The first run creates a private Python environment (`.venv`) and installs the packages. This takes a few minutes and needs internet.
- After that it starts in a second or two.

The widget appears in the bottom-right corner, with an icon in the tray near the clock.

Or from a terminal:
```bash
pip install -r requirements.txt
python excel_insight.py
```

## Using it

| Do this | You get |
|---|---|
| Drag an Excel/CSV onto the widget | 4 headline numbers + trend line, instantly |
| **Full report with Claude** | Report window: summary, findings with charts, risks, actions (about 30–90 s) |
| **Ask a question** | Chat about the file, e.g. "Which line has the highest reject rate?" |
| **Save report** | An `.html` file you can open in any browser or e-mail |
| 📌 | Keep the widget on top of other windows |
| ⚙ | Model (Sonnet / Opus / Haiku), start with Windows, sign-in status |
| ✕ | Hide. Click the tray icon to bring it back |

## Files

```
run.bat               double-click to start (sets up on first run)
excel_insight.py      entry point
requirements.txt      PySide6, openpyxl, mcp (+ xlrd for old .xls)
insight/engine.py     reads Excel/CSV, detects column types, exact calculations
insight/server.py     MCP calculator that Claude Code calls (calculate, make_chart, find_rows)
insight/claude_cli.py runs `claude -p` with streaming output; sign-in status/login
insight/report_html.py turns Claude's answer + charts into the report page
insight/ui.py         the widget, report window and tray icon (PySide6)
insight/prompts.py    instructions given to Claude
```

## Troubleshooting

- **"Install Claude Code"** stays on screen: close and reopen the widget after installing, so it picks up the new PATH.
- **"You are not signed in"**: run `claude auth login` in a terminal, or use the button in the widget.
- **Usage limit reached**: reports count towards your Claude plan's usage. Wait, or switch to Haiku in settings.
- **Old .xls files**: need `xlrd` (already in requirements). Saving as .xlsx also works.
- **Nothing happens on double-click**: open a terminal in this folder and run `.venv\Scripts\python.exe excel_insight.py` to see the error.
