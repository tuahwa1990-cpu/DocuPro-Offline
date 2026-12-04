const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('DocuProDesktop', {
  isElectron: true,
  openExternalFile: (payload) => ipcRenderer.invoke('docupro:open-external', payload),
  installUpdate: (url) => ipcRenderer.invoke('docupro:install-update', url),
  onUpdateProgress: (cb) => {
    ipcRenderer.removeAllListeners('docupro:update-progress');
    ipcRenderer.on('docupro:update-progress', (_event, pct, msg) => cb(pct, msg));
  }
});
