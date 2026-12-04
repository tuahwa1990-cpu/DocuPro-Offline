const { app, BrowserWindow, ipcMain, shell } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');
const { spawn } = require('child_process');

let mainWindow;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 820,
    minWidth: 960,
    minHeight: 640,
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  mainWindow.loadFile(path.join(__dirname, '..', 'dist', 'index.html'));

  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    shell.openExternal(url);
    return { action: 'deny' };
  });
}

ipcMain.handle('docupro:install-update', async (_event, downloadUrl) => {
  const send = (pct, msg) => {
    if (mainWindow && !mainWindow.isDestroyed()) {
      mainWindow.webContents.send('docupro:update-progress', pct, msg);
    }
  };

  try {
    send(0, 'Menyambung ke GitHub Releases...');
    const res = await fetch(downloadUrl, {
      headers: { 'User-Agent': 'DocuPro-Offline' },
      redirect: 'follow'
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);

    const total = Number(res.headers.get('content-length')) || 0;
    const destPath = path.join(os.tmpdir(), 'DocuPro-Offline-Setup.exe');
    const fileStream = fs.createWriteStream(destPath);
    const reader = res.body.getReader();

    let downloaded = 0;
    let lastPct = -1;

    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      if (!fileStream.write(Buffer.from(value))) {
        await new Promise((r) => fileStream.once('drain', r));
      }
      downloaded += value.length;
      if (total > 0) {
        const pct = Math.min(99, Math.round((downloaded / total) * 100));
        if (pct !== lastPct) {
          lastPct = pct;
          send(pct, `Memuat turun pemasang Windows... (${pct}%)`);
        }
      }
    }

    await new Promise((resolve, reject) => {
      fileStream.on('finish', resolve);
      fileStream.on('error', reject);
      fileStream.end();
    });

    send(100, 'Muat turun selesai. Membuka pemasang...');
    setTimeout(() => {
      const child = spawn(destPath, [], { detached: true, stdio: 'ignore' });
      child.unref();
      app.quit();
    }, 800);

    return { ok: true };
  } catch (err) {
    send(-1, `Gagal memuat turun kemaskini: ${err.message}`);
    return { ok: false, error: err.message };
  }
});


ipcMain.handle('docupro:open-external', async (_event, { filename, buffer, mode }) => {
  try {
    const outDir = path.join(app.getPath('documents'), 'DocuPro-Offline');
    fs.mkdirSync(outDir, { recursive: true });
    const safeName = (filename || 'Dokumen-DocuPro.docx').replace(/[<>:"/\\|?*]+/g, '_');
    let filePath = path.join(outDir, safeName);
    try {
      fs.writeFileSync(filePath, Buffer.from(buffer));
    } catch (e) {
      const ext = path.extname(safeName);
      const base = path.basename(safeName, ext);
      filePath = path.join(outDir, `${base}_${Date.now()}${ext}`);
      fs.writeFileSync(filePath, Buffer.from(buffer));
    }
    if (mode === 'openwith') {
      const child = spawn('rundll32.exe', ['shell32.dll,OpenAs_RunDLL', filePath], { detached: true, stdio: 'ignore' });
      child.unref();
    } else {
      const errMsg = await shell.openPath(filePath);
      if (errMsg) throw new Error(errMsg);
    }
    return { ok: true, filePath };
  } catch (err) {
    return { ok: false, error: err.message };
  }
});

app.whenReady().then(() => {
  createWindow();
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
