'use strict';
const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('api', {
  open: (mode) => ipcRenderer.invoke('file:open', mode),
  openRecent: (p) => ipcRenderer.invoke('file:openRecent', p),
  getInitial: () => ipcRenderer.invoke('app:initial'),
  save: (filePath, json) => ipcRenderer.invoke('file:save', filePath, json),
  saveAs: (suggestedName, json) => ipcRenderer.invoke('file:saveAs', suggestedName, json),
  exportBinary: (kind, suggestedName, payload) => ipcRenderer.invoke('export:binary', kind, suggestedName, payload),
  exportFile: (suggestedName, ext, content) => ipcRenderer.invoke('file:export', suggestedName, ext, content),
  openExternal: (url) => ipcRenderer.invoke('app:openExternal', url),
  confirmClose: () => ipcRenderer.send('app:confirm-close'),
  onRequestClose: (cb) => ipcRenderer.on('app:request-close', () => cb()),
  onBusy: (cb) => ipcRenderer.on('app:busy', (_e, text) => cb(text)),
  onMenu: (cb) => ipcRenderer.on('menu', (_e, cmd, arg) => cb(cmd, arg)),
});
