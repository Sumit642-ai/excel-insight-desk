# Excel Insight — Windows widget

A small widget that sits in the corner of your Windows screen. Drop any Excel or CSV dump on it (sales, plant output, HR, expenses…) and it shows the key numbers straight away. Click **Full report** and Claude analyses every row and writes a report with charts. You can then ask it follow-up questions.

![icon](build/icon.png)

## What it does

| Part | What you get |
|---|---|
| **Widget** (always on top, bottom-right) | Drop a file → 4 headline numbers + a trend sparkline, calculated instantly on your computer |
| **Full report window** | Claude explores the data with exact calculations, then writes a summary, findings, risks and actions with charts placed in the text |
| **Ask a question** | Chat about the file: "Which line has the highest reject rate?" |
| **Tray icon** | Show/hide, change API key, start with Windows, quit |
| **Shortcut** | `Ctrl + Shift + E` shows or hides the widget from anywhere |

## How Claude is used (and who pays)

Each person uses **their own Anthropic API key**:

1. Go to [console.anthropic.com](https://console.anthropic.com/settings/keys) and sign in.
2. Add some credit under **Billing** (pay per use).
3. Create an API key (starts with `sk-ant-`) and paste it into the widget once.

The key is stored **encrypted on that computer only** (Windows' built-in protection), and calls go straight from the app to Anthropic. The app never sees anyone else's key and the file never leaves the computer: Claude receives a short profile of the columns plus the results of the calculations it asks for.

## Install (for users)

1. Open the **Releases** page of this repository and download `Excel-Insight-Setup-x.y.z.exe`.
2. Run it. Windows may say *"Windows protected your PC"* because the app is not code-signed: click **More info → Run anyway**.
3. The widget appears in the bottom-right corner. Paste your API key and drop a file.

There is also a **Portable** `.exe` that runs without installing.

## Make a new release (for the maintainer)

The installer is built automatically by GitHub Actions on Windows — no need to install anything yourself.

```bash
# change "version" in package.json, commit, then:
git tag v1.0.0
git push origin v1.0.0
```

After about 5 minutes the release with both `.exe` files appears under **Releases**. Every push to `main` also builds the `.exe` and attaches it to the run under **Actions → (latest run) → Artifacts**.

## Run it from source (optional)

Needs [Node.js 20+](https://nodejs.org).

```bash
npm install
npm start        # opens the widget
npm run dist     # builds the Windows installer into dist/
```

## Project layout

```
main.js          windows, tray, shortcut, API key storage, calls to the Claude API (streaming)
preload.js       safe bridge between the pages and main.js
src/engine.js    reads Excel/CSV, detects column types, exact calculations, the tools Claude can call
src/charts.js    KPI tiles, line charts, bar charts and tables; formats Claude's text
src/widget.*     the small floating widget
src/report.*     the full report / chat window
build/icon.png   app icon
.github/workflows/build.yml   builds the Windows installer and publishes releases
```

## Settings

Open the gear icon on the widget:

- **Model** — Sonnet (default, good value), Opus (deepest analysis, costs more) or Haiku (cheapest).
- **Start with Windows** — launch the widget at login.
- **Change API key**.

## Privacy

- Files are read locally. Nothing is uploaded anywhere except what Claude needs: column names and types, summary statistics, a few example rows, and the results of calculations it requests.
- Your API key is encrypted with Windows' data protection and stored in `%APPDATA%\Excel Insight\settings.json`.
