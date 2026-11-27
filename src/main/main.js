'use strict';
const { app, BrowserWindow, ipcMain, dialog, Menu, shell, nativeImage } = require('electron');
const path = require('path');
const fs = require('fs');
const { buildDocx, buildXlsx } = require('./exporters');
const os = require('os');
const { Worker } = require('worker_threads');
const { shrinkHtml, applyBudget } = require('./imagebudget');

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

// ---- importing OneNote files (in a worker thread, so the window stays responsive) ----
function resizeImage(mime, data, maxDim) {
  const img = nativeImage.createFromBuffer(data);
  if (img.isEmpty()) return null;
  const { width, height } = img.getSize();
  const scale = Math.min(1, maxDim / Math.max(width, height));
  const out = scale < 1 ? img.resize({ width: Math.round(width * scale), height: Math.round(height * scale), quality: 'better' }) : img;
  if (/png/i.test(mime)) {
    const png = out.toPNG();
    const jpg = out.toJPEG(80);
    // PNG keeps transparency; use JPEG only when it is much smaller (photos), otherwise stay lossless
    return png.length > jpg.length * 3 ? { mime: 'image/jpeg', data: jpg } : { mime: 'image/png', data: png };
  }
  return { mime: 'image/jpeg', data: out.toJPEG(80) };
}

function logImportError(file, err, stack) {
  try {
    const f = path.join(app.getPath('userData'), 'import-errors.log');
    fs.appendFileSync(f, new Date().toISOString() + '  ' + file + '\n  ' + err + '\n' + (stack || '') + '\n\n', 'utf8');
  } catch (_) { /* best effort */ }
}

function runImport(file, ext) {
  send('app:busy', 'Importing ' + path.basename(file) + '… large files can take a minute or two.');
  return new Promise((resolve, reject) => {
    const worker = new Worker(path.join(__dirname, 'import-worker.js'), {
      workerData: { file, ext },
      resourceLimits: { maxOldGenerationSizeMb: 4096 },
    });
    let done = false;
    const finish = (fn, v) => { if (!done) { done = true; send('app:busy', null); fn(v); } };
    worker.on('message', (msg) => {
      if (!msg.ok) { logImportError(file, msg.error, msg.stack); return finish(reject, new Error(msg.error)); }
      try {
        const res = msg.res;
        const stats = { shrunk: 0, savedBytes: 0 };
        const all = [];
        for (const s of res.sections) for (const pg of s.pages) { pg.html = shrinkHtml(pg.html, resizeImage, stats); all.push(pg); }
        const omitted = applyBudget(all, 0, stats);
        res.warnings = res.warnings || [];
        if (omitted) res.warnings.push(path.basename(file) + ': ' + omitted + ' very large picture(s) were left out to keep the notebook loadable.');
        if (stats.shrunk) res.warnings.push(path.basename(file) + ': ' + stats.shrunk + ' large picture(s) were reduced in size.');
        finish(resolve, res);
      } catch (err) { finish(reject, err); }
    });
    worker.on('error', (err) => { logImportError(file, err.message, err.stack); finish(reject, err); });
    worker.on('exit', (code) => { if (!done) finish(reject, new Error('The import stopped unexpectedly (code ' + code + '). The file may be too large.')); });
  });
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
      const res = await runImport(p, ext);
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

const EXPORT_FORMATS = [
  ['docx', 'Word document (.docx)'], ['pdf', 'PDF (.pdf)'], ['xlsx', 'Excel workbook (.xlsx)'],
  ['txt', 'Plain text (.txt)'], ['html', 'HTML (.html)'], ['md', 'Markdown (.md)'],
];
function exportItems(scope) {
  return EXPORT_FORMATS.map(([fmt, label]) => ({ label, click: () => send('menu', 'export', scope + ':' + fmt) }));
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
        { label: 'Export page as', submenu: exportItems('page') },
        { label: 'Export section as', submenu: exportItems('section') },
        { label: 'Export notebook as', submenu: exportItems('notebook') },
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

async function askExportPath(suggested, ext, label) {
  const base = String(suggested || 'Export').replace(/[\\/:*?"<>|]+/g, '_');
  const r = await dialog.showSaveDialog(win, {
    defaultPath: new RegExp('\\.' + ext + '$', 'i').test(base) ? base : base + '.' + ext,
    filters: [{ name: label, extensions: [ext] }],
  });
  return r.canceled || !r.filePath ? null : r.filePath;
}

async function htmlToPdf(html) {
  const tmp = path.join(os.tmpdir(), 'notebook-export-' + process.pid + '-' + Date.now() + '.html');
  await fs.promises.writeFile(tmp, html, 'utf8');
  const w = new BrowserWindow({
    show: false,
    webPreferences: { sandbox: true, contextIsolation: true, nodeIntegration: false, javascript: false, webSecurity: true },
  });
  try {
    w.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
    w.webContents.on('will-navigate', (e) => e.preventDefault());
    await w.loadFile(tmp);
    return await w.webContents.printToPDF({
      printBackground: true,
      pageSize: app.getLocale().toLowerCase().startsWith('en-us') ? 'Letter' : 'A4',
      margins: { top: 0.7, bottom: 0.7, left: 0.7, right: 0.7 },
      displayHeaderFooter: true,
      headerTemplate: '<span></span>',
      footerTemplate: '<div style="width:100%;font-size:8px;color:#777;text-align:center"><span class="pageNumber"></span> / <span class="totalPages"></span></div>',
    });
  } finally {
    if (!w.isDestroyed()) w.destroy();
    fs.promises.unlink(tmp).catch(() => {});
  }
}

ipcMain.handle('export:binary', async (_e, kind, suggested, payload) => {
  try {
    if (kind === 'docx' || kind === 'xlsx') {
      const file = await askExportPath(suggested, kind, kind === 'docx' ? 'Word document' : 'Excel workbook');
      if (!file) return { canceled: true };
      const buf = kind === 'docx' ? await buildDocx(payload) : await buildXlsx(payload);
      await fs.promises.writeFile(file, buf);
      return { ok: true, path: file };
    }
    if (kind === 'pdf') {
      if (typeof payload !== 'string') throw new Error('Invalid export request.');
      const file = await askExportPath(suggested, 'pdf', 'PDF');
      if (!file) return { canceled: true };
      await fs.promises.writeFile(file, await htmlToPdf(payload));
      return { ok: true, path: file };
    }
    return { error: 'Unsupported export format.' };
  } catch (err) {
    return { error: String(err && err.message ? err.message : err) };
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
