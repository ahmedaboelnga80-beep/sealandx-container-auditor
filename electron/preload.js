const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
  isElectron: true,
  platform: process.platform,
  selectPdfFiles: () => ipcRenderer.invoke('select-pdf-files'),
  selectPdfFolder: () => ipcRenderer.invoke('select-pdf-folder'),
  readFileBytes: (filePath) => ipcRenderer.invoke('read-file-bytes', filePath),
  saveExcelFile: (byteArray, suggestedName) =>
    ipcRenderer.invoke('save-excel-file', byteArray, suggestedName),
  revealFile: (filePath) => ipcRenderer.invoke('reveal-file', filePath),
});
