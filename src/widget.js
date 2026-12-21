// Excel Insight — the small floating widget.
{
const $ = id => document.getElementById(id);
const views = ['vKey', 'vDrop', 'vData', 'vSet'];
let current = 'vDrop', filePath = null, hasFile = false;
const show = v => { current = v; views.forEach(x => $(x).hidden = x !== v); };

async function init() {
  const [st, s] = await Promise.all([api.keyStatus(), api.getSettings()]);
  $('model').value = s.model; $('auto').checked = s.autostart; $('pin').classList.toggle('on', s.pinned);
  show(st.hasKey ? 'vDrop' : 'vKey');
}
api.onView(v => show(v));

/* ---- API key ---- */
$('getKey').onclick = () => api.openExternal('https://console.anthropic.com/settings/keys');
async function saveKey() {
  const k = $('key').value.trim(), msg = $('keyMsg');
  if (!k) { msg.textContent = 'Paste your key first.'; return; }
  $('saveKey').disabled = true; msg.className = 'msg ok'; msg.textContent = 'Checking the key with Anthropic…';
  const r = await api.setKey(k);
  $('saveKey').disabled = false;
  if (r.ok) { $('key').value = ''; msg.textContent = ''; show(hasFile ? 'vData' : 'vDrop'); }
  else { msg.className = 'msg'; msg.textContent = r.error; }
}
$('saveKey').onclick = saveKey;
$('key').addEventListener('keydown', e => { if (e.key === 'Enter') saveKey(); });

/* ---- window buttons & settings ---- */
$('hide').onclick = () => api.hide();
$('pin').onclick = async () => { const s = await api.setSettings({ pinned: !$('pin').classList.contains('on') }); $('pin').classList.toggle('on', s.pinned); };
let before = 'vDrop';
$('gear').onclick = () => { if (current === 'vSet') return show(before); before = current === 'vKey' ? (hasFile ? 'vData' : 'vDrop') : current; show('vSet'); };
$('back').onclick = () => show(before);
$('model').onchange = () => api.setSettings({ model: $('model').value });
$('auto').onchange = () => api.setSettings({ autostart: $('auto').checked });
$('changeKey').onclick = () => show('vKey');

/* ---- loading a file ---- */
async function loadFile(file) {
  $('dropMsg').textContent = '';
  try {
    const wb = readWorkbook(await file.arrayBuffer());
    S.sheets = wb.sheets; S.file = file.name; useSheet(wb.best);
    filePath = api.pathFor(file);
    hasFile = true; render(); show('vData');
  } catch (e) { $('dropMsg').textContent = 'Could not read ' + file.name + ': ' + (e.message || e); show('vDrop'); }
}
$('file').onchange = e => { const f = e.target.files[0]; if (f) loadFile(f); e.target.value = ''; };
const dz = $('drop');
document.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('over'); });
document.addEventListener('dragleave', e => { if (!e.relatedTarget) dz.classList.remove('over'); });
document.addEventListener('drop', e => { e.preventDefault(); dz.classList.remove('over'); const f = e.dataTransfer?.files?.[0]; if (f) loadFile(f); });
$('demo').onclick = () => { S.sheets = sampleSheets(); S.file = 'Sample_Sales_2026.xlsx'; useSheet('Sales'); filePath = null; hasFile = true; render(); show('vData'); };
$('clear').onclick = () => { hasFile = false; filePath = null; show('vDrop'); };

/* ---- quick view: 4 numbers and a sparkline, all calculated on this computer ---- */
function render() {
  const { m, g, d } = autoPick(), mc = S.cols[m], tiles = [];
  $('fname').textContent = S.file;
  $('fmeta').textContent = fmt(S.n, 0) + ' rows · ' + S.cols.length + ' columns' + (S.dropped ? ' · total row skipped' : '') + (Object.keys(S.sheets).length > 1 ? ' · sheet ' + S.sheetName : '');
  if (mc) {
    const st = stats(mc.values);
    tiles.push(['Total ' + mc.name, cmp(st.sum), 'across ' + fmt(st.n, 0) + ' rows']);
    tiles.push(['Average ' + mc.name, cmp(st.mean), 'median ' + cmp(st.median)]);
  } else tiles.push(['Rows', fmt(S.n, 0), S.cols.length + ' columns']);
  if (g >= 0) {
    const r = compute({ kind: 'bar', groupBy: S.cols[g].name, metrics: [mc ? { measure: mc.name } : { agg: 'count' }] }), tot = r.rows.reduce((s, x) => s + (x.values[0] || 0), 0), top = r.rows[0];
    if (top) tiles.push(['Top ' + S.cols[g].name, top.group, cmp(top.values[0]) + (tot ? ' · ' + (top.values[0] / tot * 100).toFixed(0) + '% of total' : '')]);
  }
  let trend = null;
  if (d >= 0) {
    trend = compute({ kind: 'line', groupBy: S.cols[d].name, metrics: [mc ? { measure: mc.name } : { agg: 'count' }] });
    const full = S.partial ? trend.rows.slice(0, -1) : trend.rows, n = full.length;
    if (n >= 2) {
      const a = full[n - 1].values[0], b = full[n - 2].values[0], ch = b ? (a - b) / b * 100 : null;
      tiles.push(['Change, last full ' + S.bucket, ch == null ? '–' : (ch > 0 ? '+' : '') + ch.toFixed(1) + '%', full[n - 1].group + ' vs ' + full[n - 2].group, ch > 0 ? 'up' : ch < 0 ? 'dn' : '']);
    }
  }
  if (tiles.length < 4) tiles.push(['Columns', String(S.cols.length), S.cols.filter(c => c.type === 'num').length + ' with numbers']);
  $('tiles').replaceChildren(...tiles.slice(0, 4).map(([l, v, s, c]) => { const t = el('div'); const vv = el('div', v, 'v' + (c ? ' ' + c : '')); vv.title = v; t.append(el('div', l, 'l'), vv, el('div', s, 's')); return t; }));
  const svg = $('spark'), box = svg.parentElement;
  if (trend && trend.rows.length >= 2) {
    box.hidden = false; $('sparkT').textContent = (mc ? mc.name : 'Rows') + ' by ' + S.bucket; $('sparkV').textContent = trend.rows[0].group + ' → ' + trend.rows.at(-1).group;
    requestAnimationFrame(() => drawLine(svg, trend, { mini: true, h: 56 }));
  } else box.hidden = true;
}

/* ---- open the full report ---- */
async function openReport(ask) {
  if (!(await api.keyStatus()).hasKey) return show('vKey');
  await api.openReport(filePath || 'sample', ask);
}
$('full').onclick = () => openReport(false);
$('ask').onclick = () => openReport(true);

init();
}
