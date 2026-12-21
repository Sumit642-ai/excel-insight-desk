// Excel Insight — analysis engine (shared by the widget and the report window).
// Reads a workbook, works out column types, and runs exact calculations on every row.
// Claude never sees the raw file: it gets a short profile and calls these functions as tools.

const S = { sheets: {}, sheetName: '', file: '', cols: [], n: 0, dropped: 0, bucket: null, lastDate: null, partial: false, charts: {}, nextId: 1 };

const el = (tag, txt, cls) => { const e = document.createElement(tag); if (txt != null) e.textContent = txt; if (cls) e.className = cls; return e; };
const fmt = (x, d = 2) => x == null || !isFinite(x) ? '–' : Number(x).toLocaleString('en-IN', { maximumFractionDigits: d });
const cmp = x => x == null || !isFinite(x) ? '–' : Math.abs(x) >= 1e5 ? new Intl.NumberFormat('en-IN', { notation: 'compact', maximumFractionDigits: 1 }).format(x) : fmt(x, Math.abs(x) < 100 ? 2 : 0);
const fv = (x, pct) => pct ? (x == null || !isFinite(x) ? '–' : (x * 100).toFixed(1) + '%') : cmp(x);

/* ---------- reading files ---------- */
function readWorkbook(buffer) {
  const wb = XLSX.read(buffer, { type: 'array', cellDates: true });
  const sheets = {};
  wb.SheetNames.forEach(n => { sheets[n] = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: null, raw: true }); });
  const names = wb.SheetNames.filter(n => sheets[n].length > 1);
  if (!names.length) throw new Error('This file looks empty.');
  return { sheets, names, best: names.reduce((a, b) => sheets[b].length > sheets[a].length ? b : a) };
}

const dateRe = /^\d{4}[-/]\d{1,2}[-/]\d{1,2}|^\d{1,2}[-/ ]([A-Za-z]{3}|\d{1,2})[-/ ]\d{2,4}/;
function toNum(v) { if (typeof v === 'number') return v; if (typeof v !== 'string') return null; const s = v.replace(/[,₹$€£%\s]/g, ''); if (s === '' || isNaN(s)) return null; return +s; }
function toDate(v) { if (v instanceof Date) return isNaN(v) ? null : v; if (typeof v === 'string' && dateRe.test(v.trim())) { const d = new Date(v); return isNaN(d) ? null : d; } return null; }

function build(aoa) {
  aoa = aoa.filter(r => r && r.some(c => c !== null && c !== ''));
  let hi = aoa.findIndex(r => r.filter(c => c !== null && c !== '').length >= 2); if (hi < 0) hi = 0;
  const head = (aoa[hi] || []).map((h, i) => h == null || h === '' ? 'Column ' + (i + 1) : String(h).trim());
  const all = aoa.slice(hi + 1);
  const isTotal = r => r.some(c => typeof c === 'string' && /^(grand\s*|sub\s*)?totals?:?$/i.test(c.trim()));
  const body = all.filter(r => !isTotal(r));
  const width = Math.max(head.length, ...body.map(r => r.length));
  while (head.length < width) head.push('Column ' + (head.length + 1));
  const cols = head.map((name, i) => {
    const raw = body.map(r => r[i] ?? null), filled = raw.filter(v => v !== null && v !== '');
    const nums = filled.map(toNum).filter(v => v !== null), dates = filled.map(toDate).filter(v => v);
    let type = 'text', values = raw;
    if (filled.length && dates.length >= filled.length * .8) { type = 'date'; values = raw.map(toDate); }
    else if (filled.length && nums.length >= filled.length * .8 && !/(^|\s)(id|code|pin|phone|zip|no\.?)$/i.test(name)) { type = 'num'; values = raw.map(toNum); }
    else { const dist = new Set(filled.map(String)).size; if (dist <= Math.max(60, filled.length * .5)) type = 'cat'; values = raw.map(v => v === null || v === '' ? null : String(v).trim()); }
    return { name, type, values, filled: filled.length, distinct: new Set(filled.map(String)).size };
  });
  return { cols, n: body.length, dropped: all.length - body.length };
}

// Loads one sheet into S and works out the natural time bucket.
function useSheet(name) {
  const b = build(S.sheets[name]);
  Object.assign(S, { sheetName: name, cols: b.cols, n: b.n, dropped: b.dropped, bucket: null, lastDate: null, partial: false, charts: {}, nextId: 1 });
  const dc = S.cols.find(c => c.type === 'date');
  if (dc) {
    const ds = dc.values.filter(Boolean).map(Number), lo = Math.min(...ds), hi = Math.max(...ds), span = (hi - lo) / 864e5;
    S.bucket = span <= 31 ? 'day' : span <= 120 ? 'week' : span <= 3 * 366 ? 'month' : span <= 6 * 366 ? 'quarter' : 'year';
    S.lastDate = new Date(hi);
    S.partial = S.bucket !== 'day' && bucketKey(new Date(hi + 864e5), S.bucket) === bucketKey(new Date(hi), S.bucket);
  }
}

// Picks the most likely main number, breakdown and date column (used by the widget's quick view).
function autoPick() {
  let m = -1;
  for (const re of [/revenue|sales|amount|turnover|value|ctc|salary|spend|expense/i, /actual|output|produced|net|total/i, /qty|quantity|units|count|volume/i, /price|cost/i]) {
    const i = S.cols.findIndex(c => c.type === 'num' && re.test(c.name)); if (i >= 0) { m = i; break; }
  }
  if (m < 0) m = S.cols.findIndex(c => c.type === 'num');
  const cats = S.cols.map((c, i) => i).filter(i => S.cols[i].type === 'cat' && S.cols[i].distinct > 1 && S.cols[i].distinct <= 40);
  const g = cats.find(i => /region|category|product|segment|type|branch|zone|state|city|department|channel|line|plant/i.test(S.cols[i].name)) ?? cats[0] ?? -1;
  const d = S.cols.findIndex(c => c.type === 'date');
  return { m, g, d };
}

/* ---------- maths ---------- */
function stats(vals) {
  const a = vals.filter(v => v != null && isFinite(v)).sort((x, y) => x - y), n = a.length; if (!n) return { n: 0 };
  const sum = a.reduce((s, x) => s + x, 0), mean = sum / n, median = n % 2 ? a[(n - 1) / 2] : (a[n / 2 - 1] + a[n / 2]) / 2;
  const sd = Math.sqrt(a.reduce((s, x) => s + (x - mean) ** 2, 0) / (n > 1 ? n - 1 : 1));
  return { n, sum, mean, median, min: a[0], max: a[n - 1], sd };
}
function bucketKey(d, b) {
  const y = d.getFullYear(), m = d.getMonth() + 1;
  if (b === 'year') return '' + y;
  if (b === 'quarter') return y + '-Q' + Math.ceil(m / 3);
  if (b === 'day') return y + '-' + String(m).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  if (b === 'week') { const t = new Date(y, 0, 1); return y + '-W' + String(Math.ceil(((d - t) / 864e5 + t.getDay() + 1) / 7)).padStart(2, '0'); }
  return y + '-' + String(m).padStart(2, '0');
}
const colIdx = name => S.cols.findIndex(c => c.name.toLowerCase() === String(name || '').trim().toLowerCase());
function col(name) { const i = colIdx(name); if (i < 0) throw new Error('Unknown column "' + name + '". Columns are: ' + S.cols.map(c => c.name).join(', ')); return S.cols[i]; }

function passes(i, filters) {
  for (const f of filters || []) {
    const c = col(f.column); let v = c.values[i], w = f.value;
    if (v == null) return false;
    if (c.type === 'date') { v = +v; w = +new Date(w); }
    else if (c.type === 'num') { w = +w; }
    else { v = String(v).toLowerCase(); w = Array.isArray(w) ? w.map(x => String(x).toLowerCase()) : String(w).toLowerCase(); }
    const ok = { eq: Array.isArray(w) ? w.includes(v) : v == w, in: Array.isArray(w) && w.includes(v), neq: v != w, gt: v > w, lt: v < w, gte: v >= w, lte: v <= w, contains: String(v).includes(String(w)) }[f.op || 'eq'];
    if (!ok) return false;
  }
  return true;
}
// Tiny calculator for + - * / and brackets (no eval, so it is safe under the app's security policy).
function arith(src) {
  const t = src.match(/\d*\.?\d+(?:[eE][+-]?\d+)?|[()+\-*/]|\S/g) || []; let p = 0;
  const bad = () => { throw new Error('A formula can only use number columns, numbers and + - * / ( )'); };
  const atom = () => { const k = t[p++]; if (k === '-') return -atom(); if (k === '+') return atom(); if (k === '(') { const v = sum(); if (t[p++] !== ')') bad(); return v; } if (k != null && !isNaN(k)) return +k; return bad(); };
  const prod = () => { let v = atom(); while (t[p] === '*' || t[p] === '/') v = t[p++] === '*' ? v * atom() : v / atom(); return v; };
  const sum = () => { let v = prod(); while (t[p] === '+' || t[p] === '-') v = t[p++] === '+' ? v + prod() : v - prod(); return v; };
  const v = sum(); if (p !== t.length) bad(); return v;
}
// A metric is a column, or a per-row formula like "[Revenue]-[Cost]".
function getter(m) {
  if (m.expr) {
    const names = [...m.expr.matchAll(/\[([^\]]+)\]/g)].map(x => x[1]), cs = names.map(col);
    return i => {
      let s = m.expr;
      for (let k = 0; k < names.length; k++) { const v = cs[k].values[i]; if (v == null || !isFinite(v)) return null; s = s.split('[' + names[k] + ']').join('(' + v + ')'); }
      const r = arith(s); return isFinite(r) ? r : null;
    };
  }
  if (!m.measure) return () => 1;
  const c = col(m.measure); if (c.type !== 'num') throw new Error('"' + m.measure + '" is not a number column');
  return i => c.values[i];
}
function aggOf(idx, m) { const g = getter(m), agg = m.agg || (m.measure || m.expr ? 'sum' : 'count'); if (agg === 'count') return idx.length; const s = stats(idx.map(g)); return s[agg] ?? null; }
function metricValue(idx, m) { let v = aggOf(idx, m); if (m.divideBy) { const d = aggOf(idx, m.divideBy); v = d ? v / d : null; } return v; }

function compute(spec) {
  const metrics = (spec.metrics && spec.metrics.length ? spec.metrics : [{ agg: 'count' }]).slice(0, 6);
  const base = []; for (let i = 0; i < S.n; i++) if (passes(i, spec.filters)) base.push(i);
  if (spec.kind === 'kpis' || !spec.groupBy) {
    return { kind: spec.kind, rows: [{ group: 'All', values: metrics.map(m => metricValue(m.filters ? base.filter(i => passes(i, m.filters)) : base, m)), rows: base.length }], metrics };
  }
  const gc = col(spec.groupBy), isTime = gc.type === 'date', bucket = spec.timeBucket || S.bucket || 'month', groups = new Map();
  for (const i of base) { const v = gc.values[i]; if (v == null) continue; const k = isTime ? bucketKey(v, bucket) : String(v); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(i); }
  let rows = [...groups].map(([k, idx]) => ({ group: k, values: metrics.map(m => metricValue(m.filters ? idx.filter(i => passes(i, m.filters)) : idx, m)), rows: idx.length }));
  if (isTime) rows.sort((a, b) => a.group < b.group ? -1 : 1);
  else rows.sort((a, b) => spec.sort === 'asc' ? (a.values[0] ?? 0) - (b.values[0] ?? 0) : (b.values[0] ?? 0) - (a.values[0] ?? 0));
  const total = rows.length;
  rows = isTime ? rows.slice(-60) : rows.slice(0, Math.min(spec.top || 12, 40));
  return { kind: spec.kind, rows, metrics, isTime, bucket, totalGroups: total };
}
const brief = r => ({ groups: r.totalGroups, rows: r.rows.map(x => [x.group, ...x.values.map(v => v == null ? null : +(+v).toPrecision(5)), x.rows]) });

/* ---------- what Claude is told about the file ---------- */
function profile() {
  const cols = S.cols.map(c => {
    const o = { name: c.name, type: c.type, filled: c.filled };
    if (c.type === 'num') { const s = stats(c.values); for (const k of ['sum', 'mean', 'median', 'min', 'max']) o[k] = +(+s[k]).toPrecision(6); }
    if (c.type === 'date') { const ds = c.values.filter(Boolean).map(Number); o.from = bucketKey(new Date(Math.min(...ds)), 'day'); o.to = bucketKey(new Date(Math.max(...ds)), 'day'); }
    if (c.type === 'cat' || c.type === 'text') { o.distinct = c.distinct; o.examples = compute({ kind: 'bar', groupBy: c.name, top: 6 }).rows.map(r => r.group + ' (' + r.rows + ')'); }
    return o;
  });
  const head = Array.from({ length: Math.min(4, S.n) }, (_, i) => Object.fromEntries(S.cols.map(c => [c.name, c.values[i] instanceof Date ? bucketKey(c.values[i], 'day') : c.values[i]])));
  return { file: S.file, sheet: S.sheetName, rows: S.n, totalRowsSkipped: S.dropped, suggestedTimeBucket: S.bucket, lastDate: S.lastDate ? bucketKey(S.lastDate, 'day') : null, lastPeriodIncomplete: S.partial, columns: cols, firstRows: head };
}

/* ---------- tools Claude can call ---------- */
const filterSchema = { type: 'array', items: { type: 'object', properties: { column: { type: 'string' }, op: { type: 'string', enum: ['eq', 'neq', 'gt', 'lt', 'gte', 'lte', 'contains', 'in'] }, value: {} }, required: ['column', 'value'] } };
const metricSchema = { type: 'array', items: { type: 'object', properties: {
  measure: { type: 'string', description: 'A number column' },
  expr: { type: 'string', description: 'Per-row formula with column names in square brackets, e.g. "[Revenue]-[Cost]"' },
  agg: { type: 'string', enum: ['sum', 'mean', 'median', 'min', 'max', 'sd', 'count'] },
  divideBy: { type: 'object', description: 'Another metric; result = this aggregate / that aggregate (e.g. margin = sum of [Revenue]-[Cost] divided by sum of Revenue)' },
  filters: filterSchema, label: { type: 'string' }, percent: { type: 'boolean' }, sub: { type: 'string', description: 'Short note under a KPI tile' } } } };

const TOOLS = [
  { name: 'calculate', description: 'Run an exact calculation over ALL rows of the sheet and get numbers back. Nothing is shown to the user. Use it to explore before writing.',
    input_schema: { type: 'object', properties: { groupBy: { type: 'string' }, timeBucket: { type: 'string', enum: ['day', 'week', 'month', 'quarter', 'year'] }, filters: filterSchema, metrics: metricSchema, top: { type: 'integer' }, sort: { type: 'string', enum: ['desc', 'asc'] } } } },
  { name: 'make_chart', description: 'Create a visual for the report from ALL rows; returns its id and numbers. Then write [[chart:ID]] alone on its own line where it should appear. kind: "kpis" = headline tiles, one per metric (no groupBy; each metric may have its own filters and a "sub" note); "line" = trend over a date column (groupBy the date column, up to 3 metrics); "bar" = ranking of a category (first metric only); "table" = several metrics per group.',
    input_schema: { type: 'object', properties: { kind: { type: 'string', enum: ['kpis', 'line', 'bar', 'table'] }, title: { type: 'string', description: 'Short title that states the finding' }, note: { type: 'string' }, groupBy: { type: 'string' }, timeBucket: { type: 'string', enum: ['day', 'week', 'month', 'quarter', 'year'] }, filters: filterSchema, metrics: metricSchema, top: { type: 'integer' }, sort: { type: 'string', enum: ['desc', 'asc'] } }, required: ['kind', 'metrics'] } },
  { name: 'find_rows', description: 'Return up to 15 rows (all columns) matching filters, optionally sorted by a number column. Use it to inspect outliers.',
    input_schema: { type: 'object', properties: { filters: filterSchema, sortBy: { type: 'string' }, order: { type: 'string', enum: ['desc', 'asc'] }, limit: { type: 'integer' } } } }
];

function runTool(name, input) {
  if (name === 'calculate') return brief(compute({ ...input, kind: 'table' }));
  if (name === 'make_chart') { const d = compute(input), id = S.nextId++; S.charts[id] = { spec: input, data: d }; return { id, placeholder: '[[chart:' + id + ']]', ...brief(d) }; }
  if (name === 'find_rows') {
    const { filters, sortBy, order = 'desc', limit = 10 } = input; let idx = [];
    for (let i = 0; i < S.n; i++) if (passes(i, filters)) idx.push(i);
    if (sortBy) { const c = col(sortBy); idx.sort((a, b) => ((c.values[a] ?? -Infinity) - (c.values[b] ?? -Infinity)) * (order === 'asc' ? 1 : -1)); }
    return { matches: idx.length, rows: idx.slice(0, Math.min(limit, 15)).map(i => Object.fromEntries(S.cols.map(c => [c.name, c.values[i] instanceof Date ? bucketKey(c.values[i], 'day') : c.values[i]]))) };
  }
  throw new Error('Unknown tool ' + name);
}

const SYSTEM = `You are a senior data analyst inside "Excel Insight", a desktop widget. The user has loaded a spreadsheet; you can see its profile and run exact calculations on every row with your tools.
Rules:
- Every number you state must come from the profile or from calculate/make_chart. Never estimate.
- Do all your calculating first and write nothing until you are ready; then write the answer in one go.
- Plain, simple English a busy manager understands; short sentences; explain any technical term in a few words.
- Format: "## " headings, short paragraphs, "- " bullets, **bold** for key figures. Never write markdown tables; use make_chart kind "table".
- Show a chart by writing [[chart:ID]] alone on its own line right after the paragraph it supports. Never mention chart ids or tools in prose.
- Use Indian number style (lakh, crore) and the ₹ sign only when values are clearly rupees.
- If lastPeriodIncomplete is true, the last period is partial: say so and never call it a fall.
- Columns that only identify rows (IDs, names) are not metrics.`;

const REPORT = `Write an analytics report on this file, like a senior analyst would.
Work first: use calculate to explore (totals, the trend, every important breakdown, cross-breakdowns, derived ratios such as margin, yield, rejection rate or cost per head where the columns allow, best and worst performers, concentration, outliers). Then build 4-6 charts with make_chart: start with a "kpis" chart of 4 headline numbers, then a "line" trend if there is a date, then the most telling "bar" and "table" views.
Then write:
## Summary — 2-3 sentences with the single most important finding first, then the headline chart.
Then 3-4 sections whose headings state the finding (e.g. "## West has the best margin"), each with 1-2 short paragraphs and its chart.
## Watch out — risks, anomalies, data-quality issues.
## Recommended actions — 3 concrete steps tied to the numbers.`;

/* ---------- sample data for a quick demo ---------- */
function sampleSheets() {
  let seed = 7; const r = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
  const regions = ['North', 'South', 'East', 'West'], products = [['Engine kit', 42000], ['E-scooter', 89000], ['Spare parts', 3500], ['Power tiller', 61000], ['Service plan', 8000]];
  const reps = ['Asha', 'Rohit', 'Meera', 'Kabir', 'Ishaan', 'Neha'], rows = [];
  for (let i = 0; i < 600; i++) {
    const dt = new Date(2026, 0, 1 + Math.floor(r() * 350)), ri = Math.floor(r() * 4), [p, price] = products[Math.floor(r() * 5)];
    const units = 1 + Math.floor(r() * (price < 10000 ? 40 : 8) * (1 + dt.getMonth() / 14)), up = Math.round(price * (0.9 + r() * 0.2)), rev = units * up, cost = Math.round(rev * (0.55 + r() * 0.25 + (ri === 2 ? 0.08 : 0)));
    rows.push([0, dt, regions[ri], p, reps[Math.floor(r() * 6)], units, up, rev, cost, rev - cost]);
  }
  rows.sort((a, b) => a[1] - b[1]); rows.forEach((x, i) => x[0] = 'SO-' + (10001 + i));
  return { Sales: [['Order ID', 'Order Date', 'Region', 'Product', 'Salesperson', 'Units', 'Unit Price', 'Revenue', 'Cost', 'Profit'], ...rows] };
}
