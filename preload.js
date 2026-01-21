// Preload script runs in the renderer process before the web page is loaded
// It has access to both DOM APIs and a limited set of Node.js APIs

const { contextBridge, ipcRenderer, webUtils } = require('electron');

// Expose protected methods to the renderer process
contextBridge.exposeInMainWorld('electronAPI', {
  // File dialog operations
  openFileDialog: (filters) => ipcRenderer.invoke('dialog:openFile', filters),
  openMultipleFilesDialog: (filters) => ipcRenderer.invoke('dialog:openMultipleFiles', filters),
  saveFileDialog: (defaultPath) => ipcRenderer.invoke('dialog:saveFile', defaultPath),

  // File operations
  readFile: (filePath) => ipcRenderer.invoke('file:read', filePath),
  writeFile: (filePath, data) => ipcRenderer.invoke('file:write', filePath, data),
  createZipFile: (zipFilePath, files) => ipcRenderer.invoke('file:createZip', zipFilePath, files),
  readZipFile: (zipFilePath) => ipcRenderer.invoke('file:readZip', zipFilePath),
  mergeJSONFiles: (filePaths) => ipcRenderer.invoke('file:mergeJSONFiles', filePaths),

  // Excel operations
  parseExcelToJSON: (bufferArray) => ipcRenderer.invoke('excel:parseToJSON', bufferArray),
  convertJSONToExcel: (jsonData) => ipcRenderer.invoke('excel:convertFromJSON', jsonData),

  // Template operations
  getTemplate: () => ipcRenderer.invoke('template:get'),

  // Utility operations
  getStateCodeMap: () => ipcRenderer.invoke('util:getStateCodeMap'),
  getPathForFile: (file) => webUtils.getPathForFile(file),
  showItemInFolder: (filePath) => ipcRenderer.invoke('shell:showItemInFolder', filePath)
});
