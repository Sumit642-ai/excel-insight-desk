// The only bridge between the pages and the main process.
const { contextBridge, ipcRenderer, webUtils } = require('electron');

let nextId = 1;
const listeners = new Map();
ipcRenderer.on('claude:delta', (_e, { id, text }) => listeners.get(id)?.(text));

contextBridge.exposeInMainWorld('api', {
  keyStatus: () => ipcRenderer.invoke('key:status'),
  setKey: key => ipcRenderer.invoke('key:set', key),
  clearKey: () => ipcRenderer.invoke('key:clear'),
  showKeySetup: () => ipcRenderer.send('key:show'),
  getSettings: () => ipcRenderer.invoke('settings:get'),
  setSettings: patch => ipcRenderer.invoke('settings:set', patch),
  pathFor: file => { try { return webUtils.getPathForFile(file); } catch { return null; } },
  readFile: p => ipcRenderer.invoke('file:read', p),
  openReport: (p, focusAsk) => ipcRenderer.invoke('report:open', { path: p, focusAsk }),
  hide: () => ipcRenderer.send('widget:hide'),
  openExternal: url => ipcRenderer.send('open:external', url),
  onView: cb => ipcRenderer.on('widget:view', (_e, v) => cb(v)),
  onReportFile: cb => ipcRenderer.on('report:file', (_e, d) => cb(d)),
  // Runs one Claude call; onText receives text as it streams in.
  claude: async (body, onText) => {
    const id = nextId++;
    if (onText) listeners.set(id, onText);
    try { return await ipcRenderer.invoke('claude:run', { id, body }); }
    finally { listeners.delete(id); }
  }
});
