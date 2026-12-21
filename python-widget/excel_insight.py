"""Excel Insight - start the widget.

    python excel_insight.py                 opens the widget (tray icon near the clock)
    python excel_insight.py file.xlsx       opens the widget with that file loaded
    python excel_insight.py --mcp-server …  internal: the calculation server Claude Code starts
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

if __name__ == "__main__":
    if "--mcp-server" in sys.argv:
        from insight.server import main
        args = sys.argv[sys.argv.index("--mcp-server") + 1:]
        main(args)
    else:
        from insight.ui import run_app
        run_app()
