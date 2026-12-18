const { app, BrowserWindow, ipcMain, dialog, shell, Menu } = require('electron');
const path = require('node:path');
const fs = require('node:fs');

let mainWindow = null;

function createWindow() {
  const iconPath = path.join(__dirname, '..', 'assets', 'icon.ico');

  mainWindow = new BrowserWindow({
    width: 1320,
    height: 860,
    minWidth: 900,
    minHeight: 620,
    title: 'Sealandx — مراجعة ومطابقة الحاويات اليومية',
    icon: fs.existsSync(iconPath) ? iconPath : undefined,
    backgroundColor: '#0B192C',
    autoHideMenuBar: true,
    show: false,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });

  // Hide default Electron menu bar for a clean modern app window
  Menu.setApplicationMenu(null);

  const isDev = Boolean(process.env.VITE_DEV_SERVER_URL);
  if (isDev) {
    mainWindow.loadURL(process.env.VITE_DEV_SERVER_URL);
  } else {
    mainWindow.loadFile(path.join(__dirname, '..', 'dist', 'index.html'));
  }

  mainWindow.once('ready-to-show', () => {
    mainWindow.show();
  });

  // Open external http(s) links (such as Google Drive container photo links) in default browser
  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:\/\//i.test(url)) {
      shell.openExternal(url);
    }
    return { action: 'deny' };
  });

  mainWindow.on('closed', () => {
    mainWindow = null;
  });
}

/**
 * Recursively collect all .pdf files inside a folder (sorted cleanly by relative path).
 */
function collectPdfFilesFromDir(rootDir, maxCount = 200) {
  const results = [];
  function walk(currentDir) {
    if (results.length >= maxCount) return;
    let entries;
    try {
      entries = fs.readdirSync(currentDir, { withFileTypes: true });
    } catch {
      return;
    }
    entries.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
    for (const entry of entries) {
      if (results.length >= maxCount) break;
      const fullPath = path.join(currentDir, entry.name);
      if (entry.isDirectory()) {
        walk(fullPath);
      } else if (entry.isFile() && entry.name.toLowerCase().endsWith('.pdf')) {
        results.push({
          filePath: fullPath,
          fileName: entry.name,
        });
      }
    }
  }
  walk(rootDir);
  return results;
}

// IPC: Native Windows multi-PDF file picker (no browser multi-select count limit — supports 100+ PDFs)
ipcMain.handle('select-pdf-files', async () => {
  const { canceled, filePaths } = await dialog.showOpenDialog(mainWindow, {
    title: 'اختيار تقارير الـ PDF (يمكن اختيار حتى 100+ ملف دفعة واحدة)',
    properties: ['openFile', 'multiSelections'],
    filters: [{ name: 'PDF Reports', extensions: ['pdf'] }],
  });

  if (canceled || !filePaths || filePaths.length === 0) {
    return { canceled: true, files: [] };
  }

  const files = filePaths
    .filter((p) => p.toLowerCase().endsWith('.pdf'))
    .map((p) => ({ filePath: p, fileName: path.basename(p) }));

  return { canceled: false, files };
});

// IPC: Native Windows folder picker to import all PDFs inside a folder in 1 click
ipcMain.handle('select-pdf-folder', async () => {
  const { canceled, filePaths } = await dialog.showOpenDialog(mainWindow, {
    title: 'اختيار مجلد يحتوي على ملفات الـ PDF (حتى 100+ ملف)',
    properties: ['openDirectory'],
  });

  if (canceled || !filePaths || filePaths.length === 0) {
    return { canceled: true, folderPath: '', files: [] };
  }

  const folderPath = filePaths[0];
  const files = collectPdfFilesFromDir(folderPath, 200);
  return { canceled: false, folderPath, files };
});

// IPC: Stream-read a single local PDF file on demand so 100+ PDFs never spike RAM
ipcMain.handle('read-file-bytes', async (_event, filePath) => {
  if (!filePath || typeof filePath !== 'string' || !fs.existsSync(filePath)) {
    throw new Error('الملف غير موجود على القرص');
  }
  const buf = await fs.promises.readFile(filePath);
  return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
});

// IPC: Native Windows Save File dialog for formatted .xlsx audit reports
ipcMain.handle('save-excel-file', async (_event, byteArray, suggestedName) => {
  const defaultPath = path.join(app.getPath('documents'), suggestedName || 'Audit_Report.xlsx');
  const { canceled, filePath } = await dialog.showSaveDialog(mainWindow, {
    title: 'حفظ تقرير مراجعة الحاويات (Excel)',
    defaultPath,
    filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }],
  });

  if (canceled || !filePath) {
    return { saved: false, canceled: true };
  }

  const buffer = Buffer.from(byteArray);
  fs.writeFileSync(filePath, buffer);
  return { saved: true, canceled: false, filePath };
});

// IPC: Reveal saved report in Windows File Explorer
ipcMain.handle('reveal-file', async (_event, filePath) => {
  if (filePath && fs.existsSync(filePath)) {
    shell.showItemInFolder(filePath);
    return true;
  }
  return false;
});

app.whenReady().then(() => {
  createWindow();
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    app.quit();
  }
});
