// Excel Insight — main process
// Owns the windows, the tray icon, the saved API key and every call to the Claude API.
// The API key never reaches the web pages: they ask this process to make calls for them.

const { app, BrowserWindow, Tray, Menu, ipcMain, screen, safeStorage, shell, globalShortcut, nativeImage } = require('electron');
const path = require('path');
const fs = require('fs');

const API = 'https://api.anthropic.com/v1';
const API_VERSION = '2023-06-01';
const SHORTCUT = 'CommandOrControl+Shift+E';

let widget = null, report = null, tray = null, quitting = false;

/* ---------------- settings & key storage ---------------- */
const settingsFile = () => path.join(app.getPath('userData'), 'settings.json');
function readSettings() {
  try { return JSON.parse(fs.readFileSync(settingsFile(), 'utf8')); } catch { return {}; }
}
function writeSettings(s) {
  fs.mkdirSync(path.dirname(settingsFile()), { recursive: true });
  fs.writeFileSync(settingsFile(), JSON.stringify(s, null, 2));
}
function getSettings() {
  const s = readSettings();
  return { model: s.model || 'claude-sonnet-5-5', autostart: !!s.autostart, pinned: s.pinned !== false };
}
function getKey() {
  const s = readSettings();
  if (!s.key) return null;
  try {
    return s.keyEncrypted && safeStorage.isEncryptionAvailable()
      ? safeStorage.decryptString(Buffer.from(s.key, 'base64'))
      : Buffer.from(s.key, 'base64').toString('utf8');
  } catch { return null; }
}
function saveKey(key) {
  const s = readSettings();
  if (safeStorage.isEncryptionAvailable()) {
    s.key = safeStorage.encryptString(key).toString('base64'); s.keyEncrypted = true;
  } else {
    s.key = Buffer.from(key, 'utf8').toString('base64'); s.keyEncrypted = false;
  }
  writeSettings(s);
}
function clearKey() { const s = readSettings(); delete s.key; delete s.keyEncrypted; writeSettings(s); }

/* ---------------- Claude API ---------------- */
const headers = key => ({ 'x-api-key': key, 'anthropic-version': API_VERSION, 'content-type': 'application/json' });

async function apiError(res) {
  const text = await res.text();
  let message = text;
  try { message = JSON.parse(text).error.message; } catch {}
  const err = new Error(message || ('HTTP ' + res.status));
  err.status = res.status;
  return err;
}

async function checkKey(key) {
  const res = await fetch(API + '/models?limit=1', { headers: headers(key) });
  if (res.ok) return { ok: true };
  if (res.status === 401) return { ok: false, error: 'This key was not accepted. Copy it again from console.anthropic.com.' };
  const err = await apiError(res);
  return { ok: false, error: err.message };
}

// Streams one Messages API call. Text is forwarded to the page as it arrives;
// the finished message (text + tool_use blocks) is returned.
async function streamMessage(body, onText) {
  const key = getKey();
  if (!key) { const e = new Error('No API key saved.'); e.status = 401; throw e; }
  const res = await fetch(API + '/messages', { method: 'POST', headers: headers(key), body: JSON.stringify({ ...body, stream: true }) });
  if (!res.ok) throw await apiError(res);

  const reader = res.body.getReader();
  const dec = new TextDecoder();
  const msg = { content: [], stop_reason: null, usage: null };
  const json = {};
  let buf = '';
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    buf += dec.decode(value, { stream: true });
    let cut;
    while ((cut = buf.indexOf('\n\n')) >= 0) {
      const chunk = buf.slice(0, cut); buf = buf.slice(cut + 2);
      const line = chunk.split('\n').find(l => l.startsWith('data:'));
      if (!line) continue;
      let ev; try { ev = JSON.parse(line.slice(5)); } catch { continue; }
      switch (ev.type) {
        case 'content_block_start': {
          const b = { ...ev.content_block };
          if (b.type === 'text') b.text = b.text || '';
          if (b.type === 'tool_use') { b.input = {}; json[ev.index] = ''; }
          msg.content[ev.index] = b;
          break;
        }
        case 'content_block_delta': {
          const b = msg.content[ev.index];
          if (ev.delta.type === 'text_delta') { b.text += ev.delta.text; onText(ev.delta.text); }
          else if (ev.delta.type === 'input_json_delta') json[ev.index] += ev.delta.partial_json;
          break;
        }
        case 'content_block_stop':
          if (json[ev.index] != null) {
            try { msg.content[ev.index].input = json[ev.index] ? JSON.parse(json[ev.index]) : {}; } catch { msg.content[ev.index].input = {}; }
          }
          break;
        case 'message_delta':
          msg.stop_reason = ev.delta.stop_reason; msg.usage = ev.usage || msg.usage;
          break;
        case 'error':
          throw new Error(ev.error?.message || 'The connection to Claude failed.');
      }
    }
  }
  // drop empty text blocks: the API refuses them when they are sent back in the conversation
  msg.content = msg.content.filter(b => b && !(b.type === 'text' && !b.text.trim()));
  return msg;
}

/* ---------------- windows ---------------- */
const icon = () => path.join(__dirname, 'assets', 'icon.png');

function createWidget() {
  const { workArea } = screen.getPrimaryDisplay();
  const W = 360, H = 520;
  widget = new BrowserWindow({
    width: W, height: H,
    x: workArea.x + workArea.width - W - 16, y: workArea.y + workArea.height - H - 16,
    frame: false, resizable: false, maximizable: false, fullscreenable: false,
    skipTaskbar: true, show: false, transparent: true, backgroundColor: '#00000000',
    alwaysOnTop: getSettings().pinned, icon: icon(), title: 'Excel Insight',
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, sandbox: true }
  });
  widget.loadFile(path.join(__dirname, 'src', 'widget.html'));
  widget.once('ready-to-show', () => widget.show());
  widget.on('close', e => { if (!quitting) { e.preventDefault(); widget.hide(); } });
}

function toggleWidget() {
  if (!widget) return createWidget();
  if (widget.isVisible() && widget.isFocused()) widget.hide();
  else { widget.show(); widget.focus(); }
}

function openReport(filePath, focusAsk) {
  const send = () => report.webContents.send('report:file', { path: filePath, focusAsk: !!focusAsk });
  if (report && !report.isDestroyed()) {
    if (report.isMinimized()) report.restore();
    report.show(); report.focus();
    if (filePath) send();
    return;
  }
  report = new BrowserWindow({
    width: 1080, height: 820, minWidth: 560, minHeight: 500, show: false,
    title: 'Excel Insight — Report', icon: icon(), backgroundColor: '#f6f6f3', autoHideMenuBar: true,
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, sandbox: true }
  });
  report.loadFile(path.join(__dirname, 'src', 'report.html'));
  report.once('ready-to-show', () => { report.show(); if (filePath) send(); });
  report.on('closed', () => { report = null; });
}

function buildTray() {
  const img = nativeImage.createFromPath(path.join(__dirname, 'assets', 'tray.png'));
  tray = new Tray(img);
  tray.setToolTip('Excel Insight — drop an Excel file to analyse it');
  const s = getSettings();
  tray.setContextMenu(Menu.buildFromTemplate([
    { label: 'Show widget', click: () => { widget.show(); widget.focus(); } },
    { label: 'Open full report window', click: () => openReport(null) },
    { type: 'separator' },
    { label: 'Change API key…', click: () => { widget.show(); widget.webContents.send('widget:view', 'vKey'); } },
    { label: 'Start with Windows', type: 'checkbox', checked: s.autostart, click: item => setAutostart(item.checked) },
    { type: 'separator' },
    { label: 'Quit Excel Insight', click: () => { quitting = true; app.quit(); } }
  ]));
  tray.on('click', toggleWidget);
}

function setAutostart(on) {
  app.setLoginItemSettings({ openAtLogin: on });
  writeSettings({ ...readSettings(), autostart: on });
}

/* ---------------- IPC ---------------- */
ipcMain.handle('key:status', () => ({ hasKey: !!getKey() }));
ipcMain.handle('key:set', async (_e, key) => {
  key = String(key || '').trim();
  if (!/^sk-ant-/.test(key)) return { ok: false, error: 'An Anthropic API key starts with "sk-ant-".' };
  try {
    const r = await checkKey(key);
    if (r.ok) saveKey(key);
    return r;
  } catch (e) {
    return { ok: false, error: 'Could not reach Anthropic. Check your internet connection. (' + e.message + ')' };
  }
});
ipcMain.handle('key:clear', () => { clearKey(); return true; });

ipcMain.handle('settings:get', () => getSettings());
ipcMain.handle('settings:set', (_e, patch) => {
  const s = { ...readSettings() };
  if (typeof patch.model === 'string') s.model = patch.model;
  if (typeof patch.pinned === 'boolean') { s.pinned = patch.pinned; widget?.setAlwaysOnTop(patch.pinned); }
  writeSettings(s);
  if (typeof patch.autostart === 'boolean') setAutostart(patch.autostart);
  return getSettings();
});

ipcMain.handle('file:read', (_e, p) => {
  if (!p || !/\.(xlsx|xlsm|xls|csv|tsv)$/i.test(p)) throw new Error('Only Excel or CSV files can be opened.');
  return new Uint8Array(fs.readFileSync(p));
});

ipcMain.handle('report:open', (_e, { path: p, focusAsk }) => { openReport(p, focusAsk); return true; });

ipcMain.handle('claude:run', async (e, { id, body }) => {
  const s = getSettings();
  try {
    const msg = await streamMessage({ model: s.model, ...body }, text => {
      if (!e.sender.isDestroyed()) e.sender.send('claude:delta', { id, text });
    });
    return { ok: true, message: msg };
  } catch (err) {
    return { ok: false, status: err.status || 0, error: err.message };
  }
});

ipcMain.on('widget:hide', () => widget?.hide());
ipcMain.on('key:show', () => { widget?.show(); widget?.webContents.send('widget:view', 'vKey'); });
ipcMain.on('open:external', (_e, url) => {
  if (/^https:\/\/(console|platform|docs)\.(anthropic|claude)\.com\//.test(url)) shell.openExternal(url);
});

/* ---------------- app lifecycle ---------------- */
if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', () => { if (widget) { widget.show(); widget.focus(); } });
  app.whenReady().then(() => {
    app.setAppUserModelId('com.excelinsight.widget');
    createWidget();
    buildTray();
    globalShortcut.register(SHORTCUT, toggleWidget);
  });
  app.on('before-quit', () => { quitting = true; });
  app.on('will-quit', () => globalShortcut.unregisterAll());
  app.on('window-all-closed', e => e.preventDefault());
}
