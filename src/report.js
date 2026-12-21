// Excel Insight — the full report window: a chat with Claude about the loaded file.
{
const $ = id => document.getElementById(id);
const thread = $('thread'), msgs = $('msgs'), q = $('q');
let history = [], busy = false, stopRequested = false, lastReport = '';

/* ---------- messages ---------- */
const nearBottom = () => thread.scrollHeight - thread.scrollTop - thread.clientHeight < 140;
const toEnd = () => thread.scrollTo({ top: thread.scrollHeight });
function addMe(text, att) { const m = el('div', null, 'msg me'); if (att) m.append(att); if (text) m.append(el('div', text, 'bubble')); msgs.append(m); toEnd(); }
function addAI() {
  const m = el('div', null, 'msg ai'), who = el('div', null, 'who');
  who.append(document.querySelector('.top .mark').cloneNode(true), document.createTextNode('Analyst · Claude'));
  const st = el('div', null, 'status'); st.append(el('span', null, 'dot'), el('span', 'Reading your data…'));
  const body = el('div', null, 'body'), acts = el('div', null, 'acts'); acts.hidden = true;
  m.append(who, st, body, acts); msgs.append(m); toEnd();
  return { m, st, body, acts, set: t => { st.hidden = false; st.lastChild.textContent = t; } };
}

/* ---------- the Claude loop: Claude calls tools until it has what it needs, then writes ---------- */
async function ask(userText) {
  busy = true; stopRequested = false; setComposer();
  const ai = addAI();
  history.push({ role: 'user', content: userText });
  const mark = history.length - 1;
  let calls = 0, finalText = '';
  try {
    for (let turn = 0; turn < 30; turn++) {
      if (stopRequested) throw Object.assign(new Error('Stopped.'), { stopped: true });
      ai.set(turn === 0 ? 'Studying ' + S.cols.length + ' columns and ' + fmt(S.n, 0) + ' rows…' : 'Running calculations on ' + fmt(S.n, 0) + ' rows · ' + calls + ' done');
      let shown = '';
      const r = await api.claude({ max_tokens: 8000, system: SYSTEM, tools: TOOLS, messages: history }, t => {
        shown += t; ai.set('Writing…'); const stick = nearBottom(); md(ai.body, shown); if (stick) toEnd();
      });
      if (!r.ok) throw Object.assign(new Error(r.error), { status: r.status });
      const msg = r.message;
      history.push({ role: 'assistant', content: msg.content });
      const uses = msg.content.filter(b => b.type === 'tool_use');
      if (msg.stop_reason !== 'tool_use' || !uses.length) { finalText = msg.content.filter(b => b.type === 'text').map(b => b.text).join('\n\n'); break; }
      // Claude paused to calculate: hide any half-written text and run its tools here, on this computer.
      ai.body.replaceChildren();
      history.push({ role: 'user', content: uses.map(u => {
        calls++;
        try { return { type: 'tool_result', tool_use_id: u.id, content: JSON.stringify(runTool(u.name, u.input || {})) }; }
        catch (e) { return { type: 'tool_result', tool_use_id: u.id, content: 'Error: ' + e.message, is_error: true }; }
      }) });
    }
    ai.st.remove();
    md(ai.body, finalText || 'Claude did not return an answer. Try asking again.');
    lastReport = finalText;
    const cp = el('button', 'Copy text');
    cp.onclick = async () => { try { await navigator.clipboard.writeText(finalText.replace(/\[\[chart:\d+\]\]\n?/g, '')); cp.textContent = 'Copied'; } catch { cp.textContent = 'Copy blocked'; } };
    ai.acts.append(cp, el('span', calls + ' calculations on ' + fmt(S.n, 0) + ' rows')); ai.acts.hidden = false;
    $('copyAll').hidden = false;
  } catch (e) {
    history.length = mark; // forget the failed turn so the conversation stays valid
    ai.st.remove(); ai.body.replaceChildren();
    const box = el('div', null, 'err');
    const s = e.status;
    box.append(el('div',
      e.stopped ? 'Stopped.' :
      s === 401 ? 'Your API key was not accepted. Update it in the widget settings.' :
      s === 429 ? 'Too many requests right now. Wait a minute and try again.' :
      s === 529 || s === 503 ? 'Claude is overloaded at the moment. Try again in a minute.' :
      /credit balance/i.test(e.message) ? 'Your Anthropic account is out of credit. Add credit at console.anthropic.com → Billing.' :
      /model/i.test(e.message) && s === 404 ? 'That Claude model is not available on your account. Pick another model in the widget settings.' :
      'Something went wrong: ' + e.message));
    if (s === 401) { const b = el('button', 'Open API key settings', 'btn'); b.onclick = () => api.showKeySetup(); box.append(b); }
    ai.body.append(box);
  } finally { busy = false; setComposer(); }
}

/* ---------- opening a file ---------- */
function attCard() {
  const a = el('div', null, 'att');
  a.append(el('div', 'XLS', 'ic'), el('div', S.file, 'nm'), el('div', fmt(S.n, 0) + ' rows · ' + S.cols.length + ' columns · ' + S.sheetName + (S.dropped ? ' · ' + S.dropped + ' total row skipped' : ''), 'mt'));
  const names = Object.keys(S.sheets).filter(n => S.sheets[n].length > 1);
  if (names.length > 1) {
    const sel = el('select'); sel.setAttribute('aria-label', 'Sheet');
    names.forEach(n => { const o = el('option', 'Sheet: ' + n); o.value = n; sel.append(o); });
    sel.value = S.sheetName; sel.onchange = () => { if (!busy) start(sel.value); else sel.value = S.sheetName; };
    a.append(sel);
  }
  const d = el('details'), ul = el('ul'), lbl = { num: 'number', date: 'date', cat: 'category', text: 'text' };
  S.cols.forEach(c => { const li = el('li'); li.append(el('span', c.name), el('i', lbl[c.type] + (c.filled < S.n ? ' · ' + (S.n - c.filled) + ' empty' : ''))); ul.append(li); });
  d.append(el('summary', 'Columns detected'), ul); a.append(d);
  return a;
}
function start(sheet, focusAsk) {
  useSheet(sheet); history = []; lastReport = ''; $('copyAll').hidden = true;
  msgs.replaceChildren();
  $('fileTag').textContent = '· ' + S.file; q.placeholder = 'Ask anything about ' + S.file;
  if (focusAsk) {
    addMe(null, attCard());
    const m = el('div', null, 'msg'); m.append(el('p', 'File loaded. What would you like to know about it?', 'mut')); msgs.append(m);
    q.focus(); setComposer(); return;
  }
  addMe('Analyse this file and give me the key analytics, statistics and charts.', attCard());
  ask('Profile of the spreadsheet I loaded:\n' + JSON.stringify(profile()) + '\n\n' + REPORT);
}
function loadSheets(sheets, names, best, file, focusAsk) { S.sheets = sheets; S.file = file; start(best, focusAsk); }

async function openPath(p, focusAsk) {
  if (busy) return;
  try {
    if (p === 'sample') return loadSheets(sampleSheets(), ['Sales'], 'Sales', 'Sample_Sales_2026.xlsx', focusAsk);
    const wb = readWorkbook(await api.readFile(p));
    loadSheets(wb.sheets, wb.names, wb.best, p.split(/[\\/]/).pop(), focusAsk);
  } catch (e) { showError('Could not open the file: ' + (e.message || e)); }
}
async function openFile(f) {
  if (busy) return;
  try { const wb = readWorkbook(await f.arrayBuffer()); loadSheets(wb.sheets, wb.names, wb.best, f.name); }
  catch (e) { showError('Could not open ' + f.name + ': ' + (e.message || e)); }
}
function showError(t) { const m = el('div', null, 'msg'), b = el('div', t, 'err'); m.append(b); msgs.append(m); toEnd(); }

api.onReportFile(d => { if (d.path) openPath(d.path, d.focusAsk); });
$('file').onchange = e => { const f = e.target.files[0]; if (f) openFile(f); e.target.value = ''; };
document.addEventListener('dragover', e => { e.preventDefault(); document.body.classList.add('over'); });
document.addEventListener('dragleave', e => { if (!e.relatedTarget) document.body.classList.remove('over'); });
document.addEventListener('drop', e => { e.preventDefault(); document.body.classList.remove('over'); const f = e.dataTransfer?.files?.[0]; if (f) openFile(f); });

/* ---------- composer ---------- */
function setComposer() {
  $('send').hidden = busy; $('stop').hidden = !busy;
  $('send').disabled = !q.value.trim() || !S.cols.length;
}
function grow() { q.style.height = 'auto'; q.style.height = Math.min(q.scrollHeight, 160) + 'px'; setComposer(); }
q.addEventListener('input', grow);
function send() {
  const t = q.value.trim(); if (!t || !S.cols.length || busy) return;
  q.value = ''; grow(); addMe(t);
  ask(t + '\n\n(Use the tools for exact numbers; add a chart with make_chart if it helps. Keep it short unless I ask for detail.)');
}
$('send').onclick = send;
$('stop').onclick = () => { stopRequested = true; };
q.addEventListener('keydown', e => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); send(); } });
$('copyAll').onclick = async () => { try { await navigator.clipboard.writeText(lastReport.replace(/\[\[chart:\d+\]\]\n?/g, '')); $('copyAll').textContent = 'Copied'; setTimeout(() => $('copyAll').textContent = 'Copy report', 1500); } catch {} };
}
