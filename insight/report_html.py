"""Excel Insight - turns Claude's answers and charts into HTML for the report window.

Everything coming from Claude or the file is escaped before it goes into the page.
The same HTML is saved when the user clicks "Save report", so it can be e-mailed.
"""
from __future__ import annotations

import html
import json
import re
from pathlib import Path

from .engine import fmt_num, fmt_value

PAL = ["#1f5ad6", "#c26a0a", "#8a94a6"]
esc = html.escape


def load_charts(session_dir: Path) -> dict:
    try:
        return json.loads((Path(session_dir) / "charts.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def _label(m: dict) -> str:
    if m.get("label"):
        return m["label"]
    if m.get("expr"):
        return re.sub(r"[\[\]]", "", m["expr"])
    if m.get("measure"):
        agg = m.get("agg")
        return (f"{agg} " if agg and agg != "sum" else "") + m["measure"]
    return "Rows"


def chart_html(c: dict | None) -> str:
    if not c:
        return '<div class="skel"></div>'
    sp, d = c["spec"], c["data"]
    metrics, rows = d["metrics"], d["rows"]
    counted = sum(r["rows"] for r in rows)
    cap = (esc(sp["note"]) + " · " if sp.get("note") else "") + f"Calculated from {fmt_num(counted, 0)} rows"
    if d.get("totalGroups", 0) > len(rows) and not d.get("isTime"):
        cap += f" · top {len(rows)} of {d['totalGroups']}"
    title = esc(sp.get("title") or "")
    kind = sp.get("kind")
    if kind == "kpis":
        tiles = "".join(
            f'<div><div class="l">{esc(_label(m))}</div><div class="v">{esc(fmt_value(rows[0]["values"][i], m.get("percent")))}</div>'
            + (f'<div class="s">{esc(m["sub"])}</div>' if m.get("sub") else "") + "</div>"
            for i, m in enumerate(metrics))
        return f'<div class="ch">{f"<div class=cap>{title}</div>" if title else ""}<div class="kp">{tiles}</div></div>'
    head = f"<h4>{title}</h4>" if title else ""
    if kind == "line":
        return f'<div class="ch">{head}<div class="cap">{cap}</div>{line_svg(rows, metrics)}</div>'
    if kind == "bar":
        m = metrics[0]
        vals = [r["values"][0] or 0 for r in rows]
        mx = max([abs(v) for v in vals] + [1e-9])
        tot = sum(vals)
        share = not m.get("percent") and (m.get("agg") or "sum") == "sum" and not m.get("divideBy") and tot > 0
        out = []
        for r, v in zip(rows, vals):
            pct = f'<small> · {v / tot * 100:.0f}%</small>' if share and v >= 0 else ""
            color = "background:#c4302b;" if v < 0 else ""
            out.append(f'<div title="{esc(r["group"])}"><span class="n">{esc(r["group"])}</span><div class="t"><i style="{color}width:{max(0.6, abs(v) / mx * 100):.1f}%"></i></div>'
                       f'<span class="x">{esc(fmt_value(v, m.get("percent")))}{pct}</span></div>')
        return f'<div class="ch">{head}<div class="cap">{cap}</div><div class="br">{"".join(out)}</div></div>'
    th = f'<th>{esc(sp.get("groupBy") or "")}</th>' + "".join(f"<th>{esc(_label(m))}</th>" for m in metrics) + "<th>Rows</th>"
    trs = "".join("<tr><td>" + esc(r["group"]) + "</td>" + "".join(f"<td>{esc(fmt_value(v, metrics[i].get('percent')))}</td>" for i, v in enumerate(r["values"]))
                  + f"<td>{fmt_num(r['rows'], 0)}</td></tr>" for r in rows)
    return f'<div class="ch">{head}<div class="cap">{cap}</div><div class="scroll"><table><thead><tr>{th}</tr></thead><tbody>{trs}</tbody></table></div></div>'


def line_svg(rows, metrics, W=760, H=260) -> str:
    n = len(rows)
    if n < 2:
        return ""
    P = dict(l=64, r=14, t=12, b=28)
    vals = [v for r in rows for v in r["values"] if v is not None]
    if not vals:
        return ""
    mx, mn = max(vals), min([0.0] + vals)
    top = mx + (mx - mn) * 0.08 or 1
    pct = metrics[0].get("percent")
    x = lambda i: P["l"] + i * (W - P["l"] - P["r"]) / (n - 1)
    y = lambda v: P["t"] + (H - P["t"] - P["b"]) * (1 - (v - mn) / ((top - mn) or 1))
    parts = []
    for k in range(5):
        v = mn + (top - mn) * k / 4
        parts.append(f'<line x1="{P["l"]}" x2="{W - P["r"]}" y1="{y(v):.1f}" y2="{y(v):.1f}" stroke="var(--line)"/>'
                     f'<text x="{P["l"] - 8}" y="{y(v) + 4:.1f}" text-anchor="end">{esc(fmt_value(v, pct))}</text>')
    step = max(1, -(-n // max(2, (W - P["l"]) // 74)))
    for i, r in enumerate(rows):
        if i % step == 0 or i == n - 1:
            anchor = "end" if i == n - 1 else "start" if i == 0 else "middle"
            parts.append(f'<text x="{x(i):.1f}" y="{H - 8}" text-anchor="{anchor}">{esc(r["group"])}</text>')
    for j, m in enumerate(metrics[:3]):
        pts = [(x(i), r["values"][j]) for i, r in enumerate(rows) if r["values"][j] is not None]
        if not pts:
            continue
        path = "M" + "L".join(f"{px:.1f},{y(v):.1f}" for px, v in pts)
        if j == 0 and len(metrics) == 1:
            parts.append(f'<path d="{path}L{pts[-1][0]:.1f},{y(mn):.1f}L{pts[0][0]:.1f},{y(mn):.1f}Z" fill="{PAL[0]}" fill-opacity=".09"/>')
        parts.append(f'<path d="{path}" fill="none" stroke="{PAL[j]}" stroke-width="2.2" stroke-linejoin="round"/>')
        if n <= 40:
            for i, r in enumerate(rows):
                v = r["values"][j]
                if v is not None:
                    parts.append(f'<circle cx="{x(i):.1f}" cy="{y(v):.1f}" r="3" fill="{PAL[j]}"><title>{esc(r["group"])}: {esc(fmt_value(v, m.get("percent")))}</title></circle>')
    legend = ""
    if len(metrics) > 1:
        legend = '<div class="lg">' + "".join(f'<span><i style="background:{PAL[j]}"></i>{esc(_label(m))}</span>' for j, m in enumerate(metrics[:3])) + "</div>"
    return f'<svg viewBox="0 0 {W} {H}" preserveAspectRatio="none" role="img">{"".join(parts)}</svg>{legend}'


def _inline(t: str) -> str:
    t = esc(re.sub(r"\[\[chart:\d+\]\]", "", t))
    return re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", t)


def markdown(text: str, charts: dict) -> str:
    out, lst = [], None
    def close():
        nonlocal lst
        if lst:
            out.append(f"</{lst}>")
            lst = None
    for raw in (text or "").split("\n"):
        line = raw.strip()
        if not line:
            close(); continue
        m = re.match(r"^\[\[chart:(\d+)\]\]$", line)
        if m:
            close(); out.append(chart_html(charts.get(m.group(1)))); continue
        if line.startswith("|"):
            continue
        m = re.match(r"^#{1,4}\s+(.*)", line)
        if m:
            close(); out.append(f"<h3>{_inline(m.group(1))}</h3>"); continue
        m = re.match(r"^(?:[-*•]|(\d+)[.)])\s+(.*)", line)
        if m:
            kind = "ol" if m.group(1) else "ul"
            if lst != kind:
                close(); out.append(f"<{kind}>"); lst = kind
            out.append(f"<li>{_inline(m.group(2))}</li>"); continue
        close(); out.append(f"<p>{_inline(line)}</p>")
    close()
    return "".join(out)


CSS = """
:root{color-scheme:light;--bg:#f6f6f3;--card:#fff;--ink:#1b1b1b;--mut:#6a6a66;--line:#e3e3de;--soft:#efefea;--acc:#1f5ad6}
*{box-sizing:border-box;min-width:0}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.6 'Segoe UI',system-ui,sans-serif}
.col{max-width:860px;margin:0 auto;padding:24px 18px 40px}
.msg{margin:0 0 26px}
.me{display:flex;flex-direction:column;align-items:flex-end;gap:8px}
.bubble{background:var(--soft);border-radius:16px;padding:10px 16px;max-width:85%;white-space:pre-wrap}
.att{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:12px 14px;display:grid;grid-template-columns:auto 1fr;gap:2px 12px;align-items:center;max-width:460px}
.att .ic{width:40px;height:40px;border-radius:8px;background:#1d6f42;color:#fff;display:grid;place-items:center;font-size:12px;font-weight:700;grid-row:span 2}
.att .nm{font-weight:600}.att .mt{font-size:13px;color:var(--mut)}
.who{display:flex;align-items:center;gap:8px;font-size:14px;font-weight:600;margin-bottom:8px}
.who i{width:22px;height:22px;border-radius:6px;background:var(--ink);display:inline-block}
.status{font-size:14px;color:var(--mut)}
.status:before{content:"";display:inline-block;width:8px;height:8px;border-radius:50%;background:var(--acc);margin-right:8px;animation:p 1s infinite alternate}
@keyframes p{to{opacity:.25}}
h3{font-size:19px;font-weight:600;margin:24px 0 8px}
p{margin:0 0 12px}ul,ol{margin:0 0 14px;padding-left:22px}li{margin-bottom:6px}strong{font-weight:600}
.err{background:#fff3f2;border:1px solid #f3c9c6;border-radius:12px;padding:12px 14px;font-size:14px}
.foot{font-size:13px;color:var(--mut)}
.ch{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:16px 18px;margin:14px 0 18px}
.ch h4{margin:0;font-size:15px;font-weight:600}
.cap{font-size:12px;color:var(--mut);margin:2px 0 12px}
.kp{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:1px;background:var(--line);border:1px solid var(--line);border-radius:10px;overflow:hidden}
.kp>div{background:var(--card);padding:12px 14px}.kp .l{font-size:13px;color:var(--mut)}
.kp .v{font-size:26px;font-weight:600;line-height:1.25;font-variant-numeric:tabular-nums}.kp .s{font-size:12px;color:var(--mut)}
.ch svg{width:100%;height:260px;display:block}.ch svg text{font:12px 'Segoe UI',sans-serif;fill:var(--mut)}
.lg{display:flex;flex-wrap:wrap;gap:14px;font-size:13px;color:var(--mut);margin-top:6px}
.lg i{display:inline-block;width:12px;height:3px;border-radius:2px;margin-right:6px;vertical-align:middle}
.br{display:grid;gap:7px}
.br>div{display:grid;grid-template-columns:minmax(0,10em) minmax(0,1fr) auto;gap:10px;align-items:center;font-size:14px}
.br .n{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.br .t{height:18px;background:var(--soft);border-radius:4px;overflow:hidden}
.br .t i{display:block;height:100%;background:var(--acc);border-radius:4px}
.br .x{font-variant-numeric:tabular-nums;font-weight:500}.br .x small{color:var(--mut);font-weight:400}
table{border-collapse:collapse;width:100%;font-size:14px;font-variant-numeric:tabular-nums}
th,td{padding:8px 10px;text-align:right;border-bottom:1px solid var(--line);white-space:nowrap}
th{font-weight:600;color:var(--mut);font-size:13px}th:first-child,td:first-child{text-align:left}
.scroll{overflow-x:auto}.skel{height:110px;border-radius:14px;background:var(--soft);margin:14px 0}
"""


def page(body: str, title: str = "Excel Insight report", live: bool = True) -> str:
    """Full HTML page. In the app (live=True) the body is replaced through setBody()."""
    script = ("<script>function setBody(h,stick){var b=document.getElementById('c');var near=innerHeight+scrollY>=document.body.scrollHeight-160;"
              "b.innerHTML=h;if(stick||near)scrollTo(0,document.body.scrollHeight);}</script>") if live else ""
    return (f'<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
            f"<title>{esc(title)}</title><style>{CSS}</style>{script}</head><body><div class=\"col\" id=\"c\">{body}</div></body></html>")


def conversation_html(items: list[dict], charts: dict) -> str:
    """items: [{"role":"me","text","file":{...}} | {"role":"ai","text","status","error","foot"}]"""
    out = []
    for it in items:
        if it["role"] == "me":
            att = ""
            if it.get("file"):
                f = it["file"]
                att = f'<div class="att"><div class="ic">XLS</div><div class="nm">{esc(f["name"])}</div><div class="mt">{esc(f["meta"])}</div></div>'
            bubble = f'<div class="bubble">{esc(it["text"])}</div>' if it.get("text") else ""
            out.append(f'<div class="msg me">{att}{bubble}</div>')
        else:
            body = markdown(it.get("text", ""), charts)
            status = f'<div class="status">{esc(it["status"])}</div>' if it.get("status") else ""
            err = f'<div class="err">{esc(it["error"])}</div>' if it.get("error") else ""
            foot = f'<p class="foot">{esc(it["foot"])}</p>' if it.get("foot") else ""
            out.append(f'<div class="msg"><div class="who"><i></i>Analyst · Claude</div>{status}{body}{err}{foot}</div>')
    return "".join(out)
