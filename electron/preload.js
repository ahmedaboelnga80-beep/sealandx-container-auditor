const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
  isElectron: true,
  platform: process.platform,
  saveExcelFile: (byteArray, suggestedName) =>
    ipcRenderer.invoke('save-excel-file', byteArray, suggestedName),
  revealFile: (filePath) => ipcRenderer.invoke('reveal-file', filePath),
});
