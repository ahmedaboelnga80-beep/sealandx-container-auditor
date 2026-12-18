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
