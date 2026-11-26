'use strict';
const { app, BrowserWindow, ipcMain, dialog, Menu, shell } = require('electron');
const path = require('path');
const fs = require('fs');
const { importOneFile, importOnepkg } = require('./onestore');

let win = null;
let allowClose = false;
const approvedPaths = new Set(); // only paths the user picked in a dialog may be saved to
const backedUp = new Set();
const OPENABLE = /\.(nbk|one|onepkg)$/i;

// ---- recent files (stored in the app's own user-data folder) ----
const MAX_RECENT = 10;
let recent = [];
const recentFile = () => path.join(app.getPath('userData'), 'recent.json');
function loadRecent() {
  try {
    const d = JSON.parse(fs.readFileSync(recentFile(), 'utf8'));
    recent = Array.isArray(d) ? d.filter((p) => typeof p === 'string' && OPENABLE.test(p)).slice(0, MAX_RECENT) : [];
  } catch (_) { recent = []; }
}
function saveRecent() {
  try { fs.writeFileSync(recentFile(), JSON.stringify(recent), 'utf8'); } catch (_) { /* best effort */ }
}
function addRecent(p) {
  if (!OPENABLE.test(p)) return;
  const key = path.resolve(p);
  recent = [key, ...recent.filter((x) => x.toLowerCase() !== key.toLowerCase())].slice(0, MAX_RECENT);
  saveRecent();
  buildMenu();
  try { app.addRecentDocument(key); } catch (_) { /* not supported everywhere */ }
}
function removeRecent(p) {
  recent = recent.filter((x) => x !== p);
  saveRecent();
  buildMenu();
}

function send(channel, ...args) {
  if (win && !win.isDestroyed()) win.webContents.send(channel, ...args);
}

async function loadPath(p, mode) {
  try {
    const ext = path.extname(p).toLowerCase();
    if (ext === '.nbk') {
      const text = await fs.promises.readFile(p, 'utf8');
      const data = JSON.parse(text);
      approvedPaths.add(p);
      addRecent(p);
      return { kind: 'notebook', path: p, data };
    }
    if (ext === '.one' || ext === '.onepkg') {
      const res = ext === '.one' ? await importOneFile(p) : await importOnepkg(p);
      if (mode === 'open') addRecent(p);
      return { kind: 'import', ...res };
    }
    return { error: 'Unsupported file type: ' + ext };
  } catch (err) {
    return { error: String(err && err.message ? err.message : err) };
  }
}

async function writeFileSafe(p, text) {
  try {
    if (typeof text !== 'string') throw new Error('Nothing to save.');
    if (fs.existsSync(p) && !backedUp.has(p)) {
      fs.copyFileSync(p, p + '.bak'); // one backup of the pre-session version
      backedUp.add(p);
    }
    const tmp = p + '.tmp';
    await fs.promises.writeFile(tmp, text, 'utf8');
    await fs.promises.rename(tmp, p);
    return { ok: true };
  } catch (err) {
    return { error: String(err && err.message ? err.message : err) };
  }
}

function buildMenu() {
  const cmd = (c) => () => send('menu', c);
  const template = [
    {
      label: '&File',
      submenu: [
        { label: 'New notebook', accelerator: 'CmdOrCtrl+N', click: cmd('new') },
        { label: 'Open…', accelerator: 'CmdOrCtrl+O', click: cmd('open') },
        {
          label: 'Open &recent',
          enabled: recent.length > 0,
          submenu: [
            ...recent.map((p) => ({ label: path.basename(p), sublabel: p, toolTip: p, click: () => send('menu', 'openRecent', p) })),
            { type: 'separator' },
            { label: 'Clear recent list', click: () => { recent = []; saveRecent(); buildMenu(); } },
          ],
        },
        { label: 'Close notebook', accelerator: 'CmdOrCtrl+W', click: cmd('close') },
        { label: 'Import OneNote file(s) into this notebook…', click: cmd('import') },
        { type: 'separator' },
        { label: 'Save', accelerator: 'CmdOrCtrl+S', click: cmd('save') },
        { label: 'Save as…', accelerator: 'CmdOrCtrl+Shift+S', click: cmd('saveAs') },
        { type: 'separator' },
        { label: 'Export page as HTML…', click: cmd('exportPageHtml') },
        { label: 'Export page as Markdown…', click: cmd('exportPageMd') },
        { label: 'Export notebook as HTML…', click: cmd('exportNbHtml') },
        { label: 'Export notebook as Markdown…', click: cmd('exportNbMd') },
        { type: 'separator' },
        { role: 'quit' },
      ],
    },
    {
      label: '&Edit',
      submenu: [
        { role: 'undo' }, { role: 'redo' }, { type: 'separator' },
        { role: 'cut' }, { role: 'copy' }, { role: 'paste' }, { role: 'selectAll' },
        { type: 'separator' },
        { label: 'Find in notebook', accelerator: 'CmdOrCtrl+F', click: cmd('find') },
      ],
    },
    {
      label: '&Insert',
      submenu: [
        { label: 'New page', accelerator: 'CmdOrCtrl+Alt+N', click: cmd('newPage') },
        { label: 'New section', accelerator: 'CmdOrCtrl+Alt+T', click: cmd('newSection') },
      ],
    },
    {
      label: '&View',
      submenu: [{ role: 'resetZoom' }, { role: 'zoomIn' }, { role: 'zoomOut' }, { type: 'separator' }, { role: 'togglefullscreen' }],
    },
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

function createWindow() {
  win = new BrowserWindow({
    width: 1320,
    height: 840,
    minWidth: 820,
    minHeight: 520,
    backgroundColor: '#f3f2f1',
    title: 'Notebook',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      spellcheck: true,
    },
  });
  win.loadFile(path.join(__dirname, '..', 'renderer', 'index.html'));
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  win.webContents.on('will-navigate', (e) => e.preventDefault());
  win.on('close', (e) => {
    if (!allowClose) {
      e.preventDefault();
      send('app:request-close');
    }
  });
  win.webContents.on('render-process-gone', () => { allowClose = true; });
  win.on('closed', () => { win = null; });
}

ipcMain.handle('file:open', async (_e, mode) => {
  const filters = mode === 'import'
    ? [{ name: 'OneNote files', extensions: ['one', 'onepkg'] }]
    : [
      { name: 'Notebooks and OneNote files', extensions: ['nbk', 'one', 'onepkg'] },
      { name: 'Notebook (*.nbk)', extensions: ['nbk'] },
      { name: 'OneNote (*.one, *.onepkg)', extensions: ['one', 'onepkg'] },
    ];
  const r = await dialog.showOpenDialog(win, { properties: ['openFile', ...(mode === 'import' ? ['multiSelections'] : [])], filters });
  if (r.canceled || !r.filePaths.length) return { canceled: true };
  if (mode === 'import') {
    const sections = [];
    const warnings = [];
    for (const p of r.filePaths) {
      const res = await loadPath(p, mode);
      if (res.error) return { error: path.basename(p) + ': ' + res.error };
      sections.push(...res.sections);
      warnings.push(...(res.warnings || []));
    }
    return { kind: 'import', sections, warnings };
  }
  return loadPath(r.filePaths[0], mode);
});

ipcMain.handle('file:openRecent', async (_e, p) => {
  if (typeof p !== 'string' || !recent.includes(p)) return { error: 'That file is not in the recent list.' };
  if (!fs.existsSync(p)) { removeRecent(p); return { error: 'This file no longer exists and was removed from the recent list:\n' + p }; }
  return loadPath(p, 'open');
});

ipcMain.handle('app:initial', async () => {
  const arg = process.argv.slice(1).find((a) => !a.startsWith('-') && OPENABLE.test(a) && fs.existsSync(a));
  return arg ? loadPath(path.resolve(arg), 'open') : null;
});

ipcMain.handle('file:save', async (_e, filePath, json) => {
  if (!approvedPaths.has(filePath)) return { error: 'That location was not approved for saving. Use Save as.' };
  return writeFileSafe(filePath, json);
});

ipcMain.handle('file:saveAs', async (_e, suggested, json) => {
  const base = String(suggested || 'Notebook').replace(/[\\/:*?"<>|]+/g, '_');
  const r = await dialog.showSaveDialog(win, {
    defaultPath: /\.nbk$/i.test(base) ? base : base + '.nbk',
    filters: [{ name: 'Notebook (*.nbk)', extensions: ['nbk'] }],
  });
  if (r.canceled || !r.filePath) return { canceled: true };
  const p = /\.nbk$/i.test(r.filePath) ? r.filePath : r.filePath + '.nbk';
  approvedPaths.add(p);
  const res = await writeFileSafe(p, json);
  if (!res.error) addRecent(p);
  return res.error ? res : { ...res, path: p };
});

ipcMain.handle('file:export', async (_e, suggested, ext, content) => {
  if (!['html', 'md', 'txt'].includes(ext) || typeof content !== 'string') return { error: 'Invalid export request.' };
  const base = String(suggested || 'Export').replace(/[\\/:*?"<>|]+/g, '_');
  const r = await dialog.showSaveDialog(win, {
    defaultPath: /\.[a-z]+$/i.test(base) ? base : base + '.' + ext,
    filters: [{ name: ext.toUpperCase(), extensions: [ext] }],
  });
  if (r.canceled || !r.filePath) return { canceled: true };
  try {
    await fs.promises.writeFile(r.filePath, content, 'utf8');
    return { ok: true, path: r.filePath };
  } catch (err) {
    return { error: String(err.message || err) };
  }
});

ipcMain.handle('app:openExternal', async (_e, url) => {
  try {
    const u = new URL(String(url));
    if (['http:', 'https:', 'mailto:'].includes(u.protocol)) await shell.openExternal(u.toString());
  } catch (_) { /* ignore invalid URLs */ }
});

ipcMain.on('app:confirm-close', () => {
  allowClose = true;
  if (win && !win.isDestroyed()) win.close();
});

app.whenReady().then(() => {
  loadRecent();
  buildMenu();
  createWindow();
  app.on('activate', () => { if (BrowserWindow.getAllWindows().length === 0) { allowClose = false; createWindow(); } });
});

app.on('window-all-closed', () => { app.quit(); });
