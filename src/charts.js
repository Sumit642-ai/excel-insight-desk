// Excel Insight — draws Claude's charts and turns its text into formatted HTML (no innerHTML: all text is set safely).

const PAL = ['var(--acc)', 'var(--acc3)', 'var(--acc2)'];
const NS = 'http://www.w3.org/2000/svg';
const metricLabel = m => m.label || (m.expr ? m.expr.replace(/[\[\]]/g, '') : m.measure ? ((m.agg && m.agg !== 'sum' ? m.agg + ' ' : '') + m.measure) : 'Rows');

function chartNode(id) {
  const c = S.charts[id];
  if (!c) return el('div', null, 'skel');
  if (c.node) return c.node;
  const box = el('div', null, 'ch'), d = c.data, sp = c.spec;
  const counted = d.rows.reduce((s, r) => s + r.rows, 0);
  const cap = (sp.note ? sp.note + ' · ' : '') + 'Calculated from ' + fmt(counted, 0) + ' rows' + (d.totalGroups > d.rows.length && !d.isTime ? ' · top ' + d.rows.length + ' of ' + d.totalGroups : '');

  if (sp.kind === 'kpis') {
    if (sp.title) box.append(el('div', sp.title, 'cap'));
    const g = el('div', null, 'kp');
    d.metrics.forEach((m, i) => { const t = el('div'); t.append(el('div', metricLabel(m), 'l'), el('div', fv(d.rows[0].values[i], m.percent), 'v')); if (m.sub) t.append(el('div', m.sub, 's')); g.append(t); });
    box.append(g);
  } else {
    if (sp.title) box.append(el('h4', sp.title));
    box.append(el('div', cap, 'cap'));
    if (sp.kind === 'line') {
      const svg = document.createElementNS(NS, 'svg'); svg.setAttribute('role', 'img'); svg.setAttribute('aria-label', sp.title || 'Line chart'); box.append(svg);
      if (d.metrics.length > 1) {
        const lg = el('div', null, 'lg');
        d.metrics.forEach((m, i) => { const s = el('span'), k = el('i'); k.style.background = PAL[i % 3]; s.append(k, document.createTextNode(metricLabel(m))); lg.append(s); });
        box.append(lg);
      }
      new ResizeObserver(() => drawLine(svg, d)).observe(svg);
    } else if (sp.kind === 'bar') {
      const b = el('div', null, 'br'), m = d.metrics[0], vals = d.rows.map(r => r.values[0] ?? 0), mx = Math.max(...vals.map(Math.abs), 1e-9), tot = vals.reduce((s, x) => s + x, 0);
      d.rows.forEach(r => {
        const row = el('div'), t = el('div', null, 't'), i = el('i'), v = r.values[0] ?? 0;
        i.style.width = Math.max(.6, Math.abs(v) / mx * 100) + '%'; if (v < 0) i.style.background = 'var(--dn)'; t.append(i);
        const x = el('span', fv(v, m.percent), 'x');
        if (!m.percent && (m.agg || 'sum') === 'sum' && !m.divideBy && tot > 0 && v >= 0) x.append(el('small', ' · ' + (v / tot * 100).toFixed(0) + '%'));
        row.title = r.group; row.append(el('span', r.group, 'n'), t, x); b.append(row);
      });
      box.append(b);
    } else {
      const w = el('div', null, 'scroll'), tb = el('table'), th = el('thead'), hr = el('tr'), bd = el('tbody');
      hr.append(el('th', sp.groupBy || ''), ...d.metrics.map(m => el('th', metricLabel(m))), el('th', 'Rows')); th.append(hr);
      d.rows.forEach(r => { const tr = el('tr'); tr.append(el('td', r.group), ...r.values.map((v, i) => el('td', fv(v, d.metrics[i].percent))), el('td', fmt(r.rows, 0))); bd.append(tr); });
      tb.append(th, bd); w.append(tb); box.append(w);
    }
  }
  return c.node = box;
}

function drawLine(svg, d, opts = {}) {
  const W = svg.clientWidth || 600, H = opts.h || 260, P = opts.mini ? { l: 2, r: 2, t: 4, b: 4 } : { l: 58, r: 14, t: 12, b: 28 }, n = d.rows.length;
  svg.setAttribute('viewBox', `0 0 ${W} ${H}`); svg.replaceChildren(); if (n < 2) return;
  const mk = (t, a, txt) => { const e = document.createElementNS(NS, t); for (const k in a) e.setAttribute(k, a[k]); if (txt != null) e.textContent = txt; svg.append(e); return e; };
  const all = d.rows.flatMap(r => r.values).filter(v => v != null && isFinite(v)), pct = d.metrics[0].percent;
  const mx = Math.max(...all), mn = opts.mini ? Math.min(...all) : Math.min(0, ...all), top = mx + (mx - mn) * .08;
  const x = i => P.l + i * (W - P.l - P.r) / (n - 1), y = v => P.t + (H - P.t - P.b) * (1 - (v - mn) / ((top - mn) || 1));
  if (!opts.mini) {
    for (let k = 0; k <= 4; k++) { const v = mn + (top - mn) * k / 4; mk('line', { x1: P.l, x2: W - P.r, y1: y(v), y2: y(v), stroke: 'var(--line)' }); mk('text', { x: P.l - 8, y: y(v) + 4, 'text-anchor': 'end' }, fv(v, pct)); }
    const step = Math.ceil(n / Math.max(2, Math.floor((W - P.l) / 74)));
    d.rows.forEach((r, i) => { if (i % step === 0 || i === n - 1) mk('text', { x: x(i), y: H - 8, 'text-anchor': i === n - 1 ? 'end' : i === 0 ? 'start' : 'middle' }, r.group); });
  }
  d.metrics.forEach((m, j) => {
    const pts = d.rows.map((r, i) => [x(i), r.values[j]]).filter(p => p[1] != null); if (!pts.length) return;
    if (j === 0 && d.metrics.length === 1) mk('path', { d: 'M' + pts.map(p => p[0] + ',' + y(p[1])).join('L') + `L${pts.at(-1)[0]},${H - P.b}L${pts[0][0]},${H - P.b}Z`, fill: PAL[0], 'fill-opacity': .09 });
    mk('path', { d: 'M' + pts.map(p => p[0] + ',' + y(p[1])).join('L'), fill: 'none', stroke: PAL[j % 3], 'stroke-width': opts.mini ? 2 : 2.2, 'stroke-linejoin': 'round' });
    if (!opts.mini) d.rows.forEach((r, i) => {
      if (r.values[j] == null) return;
      const c = mk('circle', { cx: x(i), cy: y(r.values[j]), r: n > 40 ? 0 : 3, fill: PAL[j % 3] });
      const t = document.createElementNS(NS, 'title'); t.textContent = r.group + ': ' + fv(r.values[j], m.percent); c.append(t);
    });
  });
}

function inline(parent, txt) { txt.split(/\*\*(.+?)\*\*/).forEach((p, i) => parent.append(i % 2 ? el('strong', p) : document.createTextNode(p))); }
function md(box, text) {
  box.replaceChildren(); let list = null;
  for (const raw of String(text || '').split('\n')) {
    const line = raw.trim(); if (!line) { list = null; continue; }
    let m;
    if (m = line.match(/^\[\[chart:(\d+)\]\]$/)) { list = null; box.append(chartNode(+m[1])); }
    else if (/^\|/.test(line)) continue;
    else if (m = line.match(/^#{1,4}\s+(.*)/)) { list = null; const h = el('h3'); inline(h, m[1]); box.append(h); }
    else if (m = line.match(/^(?:[-*•]|\d+[.)])\s+(.*)/)) {
      const ol = /^\d/.test(line);
      if (!list || list.tagName !== (ol ? 'OL' : 'UL')) { list = el(ol ? 'ol' : 'ul'); box.append(list); }
      const li = el('li'); inline(li, m[1].replace(/\[\[chart:\d+\]\]/g, '')); list.append(li);
    }
    else { list = null; const p = el('p'); inline(p, line.replace(/\[\[chart:\d+\]\]/g, '')); box.append(p); }
  }
}
