"""Excel Insight - talks to Claude through the official Claude Code CLI (`claude`).

Sign-in is handled entirely by Claude Code (`claude auth login`): this app never sees or
stores a password, token or key. Each person uses their own Claude login on their own PC.
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

ALLOWED_TOOLS = "mcp__insight__calculate,mcp__insight__find_rows,mcp__insight__set_dashboard"
IS_WINDOWS = sys.platform == "win32"
NO_WINDOW = 0x08000000 if IS_WINDOWS else 0  # CREATE_NO_WINDOW: no black console flashing up


def find_claude() -> str | None:
    """Locate the claude executable (installer, npm or PATH)."""
    found = shutil.which("claude")
    if found:
        return found
    home = Path.home()
    candidates = [home / ".local" / "bin" / "claude.exe", home / ".local" / "bin" / "claude",
                  Path(os.environ.get("APPDATA", "")) / "npm" / "claude.cmd",
                  Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "claude" / "claude.exe"]
    return next((str(p) for p in candidates if p.is_file()), None)


def auth_status(claude: str) -> dict:
    """{"loggedIn": bool, ...} from `claude auth status`."""
    try:
        p = subprocess.run([claude, "auth", "status"], capture_output=True, text=True, timeout=30, creationflags=NO_WINDOW,
                           encoding="utf-8", errors="replace")
    except (OSError, subprocess.TimeoutExpired) as e:
        return {"loggedIn": False, "error": str(e)}
    try:
        data = json.loads(p.stdout)
    except ValueError:
        data = {}
    data["loggedIn"] = p.returncode == 0 and data.get("loggedIn", True)
    return data


def open_login(claude: str) -> None:
    """Opens Claude Code's own sign-in in a console window (it opens the browser)."""
    if IS_WINDOWS:
        subprocess.Popen([claude, "auth", "login"], creationflags=subprocess.CREATE_NEW_CONSOLE)
    else:
        subprocess.Popen([claude, "auth", "login"])


def mcp_command(dataset_file: str, out_dir: str) -> dict:
    """How Claude Code should start our calculation server."""
    if getattr(sys, "frozen", False):  # packaged .exe: the exe itself runs the server
        cmd, args = sys.executable, ["--mcp-server"]
    else:
        exe = Path(sys.executable)
        console = exe.with_name("python.exe") if exe.name.lower() == "pythonw.exe" else exe  # the server talks over stdin/stdout
        cmd, args = str(console if console.exists() else exe), [str(Path(__file__).resolve().parent.parent / "excel_insight.py"), "--mcp-server"]
    return {"command": cmd, "args": args + ["--dataset", dataset_file, "--out", out_dir]}


class ClaudeRun:
    """One `claude -p` call, streamed. Callbacks run on the calling (worker) thread."""

    def __init__(self, claude: str, session_dir: Path, files: list[dict], title: str, system_prompt: str, model: str = "sonnet"):
        """files: [{"path", "sheet"}] - one file, or several same-layout files that are combined."""
        self.claude, self.dir, self.model = claude, Path(session_dir), model
        self.dir.mkdir(parents=True, exist_ok=True)
        dataset = self.dir / "dataset.json"
        dataset.write_text(json.dumps({"title": title, "files": files}), encoding="utf-8")
        (self.dir / "mcp.json").write_text(json.dumps({"mcpServers": {"insight": mcp_command(str(dataset), str(self.dir))}}), encoding="utf-8")
        (self.dir / "system.md").write_text(system_prompt, encoding="utf-8")
        self.proc: subprocess.Popen | None = None

    def args(self, resume: str | None) -> list[str]:
        a = [self.claude, "-p",
             "--output-format", "stream-json", "--verbose", "--include-partial-messages",
             "--model", self.model,
             "--tools", "",                       # no file, shell or web tools: only our calculator
             "--mcp-config", str(self.dir / "mcp.json"), "--strict-mcp-config",
             "--allowedTools", ALLOWED_TOOLS,
             "--system-prompt-file", str(self.dir / "system.md"),
             "--max-turns", "40"]
        if resume:
            a += ["--resume", resume]
        return a

    def run(self, prompt: str, resume: str | None, on_text, on_status) -> dict:
        """Returns {"ok", "text", "session_id", "cost", "error"}."""
        env = dict(os.environ, MCP_TIMEOUT="60000")
        self.proc = subprocess.Popen(self.args(resume), cwd=self.dir, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                     stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="replace", env=env,
                                     creationflags=NO_WINDOW, bufsize=1)
        self.proc.stdin.write(prompt)          # prompt goes in on stdin: no length or quoting limits
        self.proc.stdin.close()
        text, calls, result = "", 0, None
        for line in self.proc.stdout:
            line = line.strip()
            if not line.startswith("{"):
                continue
            try:
                ev = json.loads(line)
            except ValueError:
                continue
            t = ev.get("type")
            if t == "stream_event":
                e = ev.get("event", {})
                if e.get("type") == "message_start":
                    text = ""
                elif e.get("type") == "content_block_delta" and e.get("delta", {}).get("type") == "text_delta":
                    text += e["delta"].get("text", "")
                    on_text(text)
            elif t == "assistant":
                uses = [b for b in ev.get("message", {}).get("content", []) if b.get("type") == "tool_use"]
                if uses:
                    calls += len(uses)
                    text = ""
                    on_text("")
                    on_status(f"Running calculations · {calls} done")
            elif t == "system" and ev.get("subtype") == "api_retry":
                on_status(f"Claude is busy, retrying (attempt {ev.get('attempt')})…")
            elif t == "result":
                result = ev
        err = self.proc.stderr.read()
        code = self.proc.wait()
        if result is None:
            return {"ok": False, "error": (err or "").strip()[-600:] or f"Claude Code stopped (exit code {code})."}
        if result.get("is_error"):
            return {"ok": False, "error": str(result.get("result") or result.get("subtype") or "Claude returned an error."),
                    "session_id": result.get("session_id")}
        return {"ok": True, "text": result.get("result") or text, "session_id": result.get("session_id"),
                "cost": result.get("total_cost_usd"), "calls": calls}

    def stop(self):
        if self.proc and self.proc.poll() is None:
            self.proc.terminate()
