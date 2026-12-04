const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('DocuProDesktop', {
  isElectron: true,
  installUpdate: (url) => ipcRenderer.invoke('docupro:install-update', url),
  onUpdateProgress: (cb) => {
    ipcRenderer.removeAllListeners('docupro:update-progress');
    ipcRenderer.on('docupro:update-progress', (_event, pct, msg) => cb(pct, msg));
  }
});
