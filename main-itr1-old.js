const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const path = require('path');
const fs = require('fs').promises;
const XLSX = require('xlsx');
const { ITR1_SCHEMA, getValueByPath, setValueByPath } = require('./src/utils/itr1Schema');

function createWindow() {
  const mainWindow = new BrowserWindow({
    width: 1200,
    height: 800,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      nodeIntegration: false,
      contextIsolation: true,
    },
  });

  mainWindow.loadFile('index.html');

  // Open DevTools in development
  // mainWindow.webContents.openDevTools();
}

function registerIpcHandlers() {
  console.log('Registering IPC handlers...');

  // Handle file open dialog
  ipcMain.handle('dialog:openFile', async (event, filters) => {
    const result = await dialog.showOpenDialog({
      properties: ['openFile'],
      filters: filters || [
        { name: 'Excel Files', extensions: ['xlsx', 'xls'] },
        { name: 'JSON Files', extensions: ['json'] },
        { name: 'All Files', extensions: ['*'] }
      ]
    });

    if (result.canceled) {
      return { canceled: true };
    }

    return { canceled: false, filePath: result.filePaths[0] };
  });

  // Handle file save dialog
  ipcMain.handle('dialog:saveFile', async (event, defaultPath) => {
    const result = await dialog.showSaveDialog({
      defaultPath: defaultPath,
      filters: [
        { name: 'Excel Files', extensions: ['xlsx'] },
        { name: 'JSON Files', extensions: ['json'] },
        { name: 'All Files', extensions: ['*'] }
      ]
    });

    if (result.canceled) {
      return { canceled: true };
    }

    return { canceled: false, filePath: result.filePath };
  });

  // Handle file read
  ipcMain.handle('file:read', async (event, filePath) => {
    try {
      const data = await fs.readFile(filePath);
      return { success: true, data: Array.from(data) };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  // Handle file write
  ipcMain.handle('file:write', async (event, filePath, data) => {
    try {
      const buffer = Buffer.from(data);
      await fs.writeFile(filePath, buffer);
      return { success: true };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  // Handle Excel to JSON parsing
  ipcMain.handle('excel:parseToJSON', async (event, bufferArray) => {
    console.log('excel:parseToJSON handler called');
    try {
      const buffer = Buffer.from(bufferArray);
      const workbook = XLSX.read(buffer, { type: 'buffer' });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

      if (jsonData.length === 0) {
        throw new Error('Excel file is empty or has no data');
      }

      const rowData = jsonData[0];
      const itrData = {};

      ITR1_SCHEMA.fields.forEach(field => {
        const value = rowData[field.label];

        if (value === '' || value === null || value === undefined) {
          if (field.default) {
            setValueByPath(itrData, field.path, field.default);
          }
          return;
        }

        let convertedValue = value;
        if (field.validation === 'number') {
          convertedValue = parseFloat(value) || 0;
        } else if (typeof value === 'string') {
          convertedValue = value.trim();
        }

        setValueByPath(itrData, field.path, convertedValue);
      });

      ITR1_SCHEMA.fields.forEach(field => {
        const currentValue = getValueByPath(itrData, field.path);
        if ((currentValue === undefined || currentValue === '') && field.default) {
          setValueByPath(itrData, field.path, field.default);
        }
      });

      return { success: true, data: itrData };
    } catch (error) {
      console.error('excel:parseToJSON error:', error);
      return { success: false, error: error.message };
    }
  });

  // Handle JSON to Excel conversion
  ipcMain.handle('excel:convertFromJSON', async (event, jsonData) => {
    console.log('excel:convertFromJSON handler called');
    try {
      const rowData = {};

      ITR1_SCHEMA.fields.forEach(field => {
        const value = getValueByPath(jsonData, field.path);
        rowData[field.label] = value !== undefined && value !== null ? value : '';
      });

      const worksheet = XLSX.utils.json_to_sheet([rowData]);

      const columnWidths = ITR1_SCHEMA.fields.map(field => ({
        wch: Math.max(field.label.length + 5, 20)
      }));
      worksheet['!cols'] = columnWidths;

      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, 'ITR-1 Data');

      const excelBuffer = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });

      return { success: true, data: Array.from(excelBuffer) };
    } catch (error) {
      console.error('excel:convertFromJSON error:', error);
      return { success: false, error: error.message };
    }
  });

  // Handle template get
  ipcMain.handle('template:get', async () => {
    console.log('template:get handler called');
    try {
      const templateData = {};
      ITR1_SCHEMA.fields.forEach(field => {
        templateData[field.label] = '';
      });

      const worksheet = XLSX.utils.json_to_sheet([templateData]);

      const columnWidths = ITR1_SCHEMA.fields.map(field => ({
        wch: Math.max(field.label.length + 5, 20)
      }));
      worksheet['!cols'] = columnWidths;

      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, 'ITR-1 Template');

      const excelBuffer = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });

      return { success: true, data: Array.from(excelBuffer) };
    } catch (error) {
      console.error('template:get error:', error);
      return { success: false, error: error.message };
    }
  });

  console.log('All IPC handlers registered successfully');
}

app.whenReady().then(() => {
  // Register all IPC handlers first
  registerIpcHandlers();

  // Then create the window
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createWindow();
    }
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    app.quit();
  }
});
