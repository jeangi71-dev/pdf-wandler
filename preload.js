const { contextBridge, ipcRenderer, webUtils } = require('electron');

contextBridge.exposeInMainWorld('api', {
  pathOf: (file) => webUtils.getPathForFile(file),
  pick: () => ipcRenderer.invoke('pick'),
  expand: (paths) => ipcRenderer.invoke('expand', paths),
  convert: (file, opts) => ipcRenderer.invoke('convert', file, opts),
  readPdf: (file) => ipcRenderer.invoke('read-pdf', file),
  save: (req) => ipcRenderer.invoke('save', req),
  pickFolder: () => ipcRenderer.invoke('pick-folder'),
  open: (file) => ipcRenderer.invoke('open', file),
  reveal: (file) => ipcRenderer.invoke('reveal', file),
  getSettings: () => ipcRenderer.invoke('get-settings'),
  setSettings: (s) => ipcRenderer.invoke('set-settings', s),
  print: (file) => ipcRenderer.invoke('print', file),
  printReady: (ok) => ipcRenderer.invoke('print-ready', ok),
  mail: (file, name, edit) => ipcRenderer.invoke('mail', file, name, edit),
  copyFile: (file, name, edit) => ipcRenderer.invoke('copy-file', file, name, edit),
  applyEdits: (file, edit) => ipcRenderer.invoke('apply-edits', file, edit),
  version: () => ipcRenderer.invoke('version'),
  installUpdate: () => ipcRenderer.invoke('install-update'),
  onUpdateReady: (fn) => ipcRenderer.on('update-ready', (_e, v) => fn(v)),
  onAddPaths: (fn) => ipcRenderer.on('add-paths', (_e, paths, auto) => fn(paths, auto)),
});
