const { app, BrowserWindow, ipcMain, dialog, shell } = require('electron');
const path = require('path');
const fs = require('fs').promises;
const XLSX = require('xlsx');
const JSZip = require('jszip');
const { GSTR8_SCHEMA, extractStateCode, formatPOSForExcel, calculateNetAmount, formatFilingPeriod, validateTaxType } = require('./src/utils/gstr8Schema');
const { convertJSONToExcel, generateTemplate } = require('./src/utils/excelGenerator');

function createWindow() {
  const mainWindow = new BrowserWindow({
    width: 1400,
    height: 900,
    title: 'GST Convert',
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
  console.log('Registering GSTR-8 IPC handlers...');

  // Handle file open dialog
  ipcMain.handle('dialog:openFile', async (event, filters) => {
    const result = await dialog.showOpenDialog({
      properties: ['openFile'],
      filters: filters || [
        { name: 'Excel Files', extensions: ['xlsx', 'xls', 'xlsm'] },
        { name: 'JSON Files', extensions: ['json'] },
        { name: 'All Files', extensions: ['*'] }
      ]
    });

    if (result.canceled) {
      return { canceled: true };
    }

    return { canceled: false, filePath: result.filePaths[0] };
  });

  // Handle multiple files open dialog
  ipcMain.handle('dialog:openMultipleFiles', async (event, filters) => {
    const result = await dialog.showOpenDialog({
      properties: ['openFile', 'multiSelections'],
      filters: filters || [
        { name: 'JSON Files', extensions: ['json'] },
        { name: 'All Files', extensions: ['*'] }
      ]
    });

    if (result.canceled) {
      return { canceled: true };
    }

    return { canceled: false, filePaths: result.filePaths };
  });

  // Handle file save dialog
  ipcMain.handle('dialog:saveFile', async (event, defaultPath) => {
    // Determine file type from default path to set correct filter
    const ext = defaultPath.split('.').pop().toLowerCase();

    let filters;
    if (ext === 'json') {
      // For JSON files, put JSON filter first
      filters = [
        { name: 'JSON Files', extensions: ['json'] },
        { name: 'All Files', extensions: ['*'] }
      ];
    } else if (ext === 'xlsx' || ext === 'xls') {
      // For Excel files, put Excel filter first
      filters = [
        { name: 'Excel Files', extensions: ['xlsx'] },
        { name: 'All Files', extensions: ['*'] }
      ];
    } else {
      // Default filters
      filters = [
        { name: 'All Files', extensions: ['*'] }
      ];
    }

    const result = await dialog.showSaveDialog({
      defaultPath: defaultPath,
      filters: filters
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

  // Handle creating zip file with multiple JSON files
  ipcMain.handle('file:createZip', async (event, zipFilePath, files) => {
    try {
      const zip = new JSZip();

      // Add each file to the zip
      for (const file of files) {
        zip.file(file.fileName, file.content);
      }

      // Generate zip file
      const zipBuffer = await zip.generateAsync({
        type: 'nodebuffer',
        compression: 'DEFLATE',
        compressionOptions: { level: 9 }
      });

      // Write zip file to disk
      await fs.writeFile(zipFilePath, zipBuffer);

      return { success: true, filePath: zipFilePath };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  // Handle reading ZIP file and extracting JSON files
  ipcMain.handle('file:readZip', async (event, zipFilePath) => {
    try {
      const zipBuffer = await fs.readFile(zipFilePath);
      const zip = await JSZip.loadAsync(zipBuffer);

      const jsonFiles = [];

      // Extract all JSON files from the ZIP
      for (const [filename, file] of Object.entries(zip.files)) {
        if (filename.endsWith('.json') && !file.dir) {
          const content = await file.async('string');
          jsonFiles.push({
            fileName: filename,
            content: content
          });
        }
      }

      return { success: true, files: jsonFiles };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  // Handle merging multiple JSON files into a single dataset
  ipcMain.handle('file:mergeJSONFiles', async (event, filePaths) => {
    try {
      const allTransactions = [];
      const fileStats = {
        totalFiles: filePaths.length,
        successFiles: 0,
        failedFiles: 0,
        operators: new Set(),
        periods: new Set(),
        totalTransactions: 0
      };

      // Read and merge all JSON files
      for (const filePath of filePaths) {
        try {
          const buffer = await fs.readFile(filePath);
          const jsonText = buffer.toString('utf8');
          const jsonData = JSON.parse(jsonText);

          // Validate GSTR-8 format
          if (!jsonData.gstin || !jsonData.fp || !Array.isArray(jsonData.tcs)) {
            console.warn(`Invalid GSTR-8 format in file: ${filePath}`);
            fileStats.failedFiles++;
            continue;
          }

          // Add operator GSTIN and filing period from file-level to each transaction
          jsonData.tcs.forEach(transaction => {
            // Add _operatorGSTIN and _filingPeriod to track source
            const enrichedTransaction = {
              ...transaction,
              _operatorGSTIN: jsonData.gstin,
              _filingPeriod: jsonData.fp
            };
            allTransactions.push(enrichedTransaction);

            // Track statistics
            fileStats.operators.add(jsonData.gstin);
            fileStats.periods.add(jsonData.fp);
          });

          fileStats.successFiles++;
          fileStats.totalTransactions += jsonData.tcs.length;

        } catch (fileError) {
          console.error(`Error reading file ${filePath}:`, fileError);
          fileStats.failedFiles++;
        }
      }

      // Sort transactions by st + taperiod for consistency
      allTransactions.sort((a, b) => {
        const keyA = `${a._operatorGSTIN}_${a._filingPeriod}`;
        const keyB = `${b._operatorGSTIN}_${b._filingPeriod}`;
        return keyA.localeCompare(keyB);
      });

      // Create merged data structure
      const mergedData = {
        gstin: fileStats.operators.size > 1
          ? `[${fileStats.operators.size} operators - see transactions below]`
          : Array.from(fileStats.operators)[0],
        fp: fileStats.periods.size > 1
          ? `[${fileStats.periods.size} periods - see transactions below]`
          : Array.from(fileStats.periods)[0],
        tcs: allTransactions,
        _mergeStats: {
          totalFiles: fileStats.totalFiles,
          successFiles: fileStats.successFiles,
          failedFiles: fileStats.failedFiles,
          operators: Array.from(fileStats.operators),
          periods: Array.from(fileStats.periods),
          totalTransactions: fileStats.totalTransactions
        }
      };

      return { success: true, data: mergedData };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  // Handle Excel to JSON parsing for GSTR-8
  ipcMain.handle('excel:parseToJSON', async (event, bufferArray) => {
    console.log('excel:parseToJSON handler called for GSTR-8');
    try {
      const buffer = Buffer.from(bufferArray);
      const workbook = XLSX.read(buffer, { type: 'buffer' });

      // Find the TCS sheet
      const sheetName = GSTR8_SCHEMA.excelConfig.sheetName;
      if (!workbook.SheetNames.includes(sheetName)) {
        throw new Error(`INVALID_GSTR8_FORMAT:This doesn't appear to be a GSTR-8 Excel file. Required sheet "${sheetName}" not found.|Available sheets: ${workbook.SheetNames.join(', ')}`);
      }

      const worksheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null });

      // Extract root fields (GSTIN and FP)
      let gstin = 'GSTIN_TO_BE_FILLED';
      let fp = '';
      let isNewFormat = false;
      let columnOffset = 0; // Column offset for new format

      // Check if this is the new template format (has operator GSTIN and filing period columns)
      if (jsonData.length > 1 && jsonData[1]) {
        const headerRow = jsonData[1]; // Row 2 (0-indexed row 1)
        // Check if first two columns contain operator GSTIN and filing period (support both old and new names)
        const col1 = headerRow[0];
        const col2 = headerRow[1];
        if ((col1 === 'st' || col1 === 'My GSTIN') && (col2 === 'taperiod' || col2 === 'Tax period')) {
          isNewFormat = true;
          columnOffset = 2; // Transaction data shifted 2 columns right
          console.log('Detected new template format with operator GSTIN and filing period columns');

          // Read GSTIN and FP from first data row (row 3, index 2)
          if (jsonData.length > 2 && jsonData[2]) {
            const firstDataRow = jsonData[2];
            if (firstDataRow[0]) {
              gstin = String(firstDataRow[0]).trim(); // My GSTIN column
            }
            if (firstDataRow[1]) {
              fp = formatFilingPeriod(firstDataRow[1]); // Tax period column - converts Excel serial, MMYYYY, etc.
            }
          }
        }
      }

      // Fallback: Try reading from Home sheet (old format)
      if (!isNewFormat && workbook.SheetNames.includes('Home')) {
        const homeSheet = workbook.Sheets['Home'];
        const homeData = XLSX.utils.sheet_to_json(homeSheet, { header: 1, defval: null });

        if (homeData.length > 5) {
          const headerRow = homeData[5]; // Row 5 (0-indexed)

          // Extract GSTIN from column B (index 1)
          if (headerRow[1]) {
            gstin = String(headerRow[1]).trim();
          }

          // Extract Financial Year and Tax Period to create FP in MMYYYY format
          const taxPeriod = headerRow[4] ? String(headerRow[4]).trim() : ''; // Column E
          const financialYear = headerRow[3] ? String(headerRow[3]).trim() : ''; // Column D

          // Convert tax period and financial year to MMYYYY format
          if (taxPeriod && financialYear) {
            const monthMap = {
              'January': '01', 'February': '02', 'March': '03', 'April': '04',
              'May': '05', 'June': '06', 'July': '07', 'August': '08',
              'September': '09', 'October': '10', 'November': '11', 'December': '12'
            };

            const monthNum = monthMap[taxPeriod];
            // Extract year based on month (April-Dec = first year, Jan-Mar = second year)
            const yearParts = financialYear.split('-'); // e.g., "2025-26"
            if (yearParts.length === 2) {
              const month = parseInt(monthNum);
              const year = month >= 4 ? yearParts[0] : '20' + yearParts[1]; // Apr-Dec: 2025, Jan-Mar: 2026
              fp = monthNum + year;
            }
          }
        }
      }

      // Fallback if not found
      if (!fp) {
        fp = new Date().toISOString().slice(5, 7) + new Date().toISOString().slice(0, 4); // MMYYYY format
      }

      // Parse TCS data starting from configured row
      const tcsTransactions = [];
      const validationErrors = []; // Collect validation errors
      // For new format, data starts at row 3 (index 2); for old format, use schema config
      const startRow = isNewFormat ? 2 : GSTR8_SCHEMA.excelConfig.dataStartRow;
      let consecutiveEmptyRows = 0;
      const maxEmptyRows = 3; // Stop after 3 consecutive empty rows

      for (let i = startRow; i < jsonData.length; i++) {
        const row = jsonData[i];

        // Check if row is empty
        // For new format, GSTIN is at index 2 (column D); for old format, at index 0 (column B)
        const gstinColIndex = isNewFormat ? 2 : 0;
        if (!row || !row[gstinColIndex]) {
          consecutiveEmptyRows++;
          // Stop reading if we've hit multiple consecutive empty rows
          if (consecutiveEmptyRows >= maxEmptyRows) {
            break;
          }
          continue;
        }

        // Reset empty row counter when we find data
        consecutiveEmptyRows = 0;

        const transaction = {};

        // For new format, also store the operator GSTIN (st) and filing period (taperiod) with each transaction
        if (isNewFormat) {
          transaction._operatorGSTIN = row[0]; // st column
          transaction._filingPeriod = formatFilingPeriod(row[1]);  // taperiod column - converts Excel serial, MMYYYY, etc.
        }

        // Map Excel columns to JSON fields
        GSTR8_SCHEMA.tcsFields.forEach(field => {
          if (field.excludeFromJson) return;

          // Calculate column index with offset for new format
          // Note: sheet_to_json starts from first non-empty column (column B), so B=0, C=1, etc.
          const baseColIndex = field.excelCol.charCodeAt(0) - 66; // Convert 'B' to 0, 'C' to 1, etc. (66='B')
          const colIndex = baseColIndex + columnOffset;
          let value = row[colIndex];

          // Handle POS state code extraction
          if (field.key === 'pos') {
            value = extractStateCode(value);
          }

          // Handle flag field mapping: "Add" → "A", "Modify" → "M", "Delete" → "D"
          if (field.key === 'flag' && value) {
            const flagMap = {
              'Add': 'A',
              'Modify': 'M',
              'Delete': 'D'
            };
            value = flagMap[value] || value;
          }

          // Convert to number if needed and round to remove floating point errors
          if (field.type === 'number') {
            if (value !== null && value !== undefined && value !== '') {
              value = parseFloat(value) || 0;
              // Round to 2 decimal places for tax amounts, whole numbers for other amounts
              if (field.key === 'iamt' || field.key === 'camt' || field.key === 'samt') {
                value = Math.round(value * 100) / 100; // 2 decimal places
              } else {
                value = Math.round(value); // Whole numbers for amounts
              }
            } else {
              value = field.default !== undefined ? field.default : 0;
            }
          }

          // Use default if no value
          if ((value === null || value === undefined || value === '') && field.default !== undefined) {
            value = field.default;
          }

          transaction[field.key] = value;
        });

        // Calculate net amount if not provided
        if (!transaction.amt || transaction.amt === 0) {
          transaction.amt = Math.round(calculateNetAmount(
            transaction.supR,
            transaction.retsupR,
            transaction.supU,
            transaction.retsupU
          ));
        }

        // Validate tax type based on state codes
        const rowNumber = i + 1; // Excel rows are 1-indexed
        const errors = validateTaxType(transaction, rowNumber);
        if (errors.length > 0) {
          validationErrors.push(...errors);
        }

        tcsTransactions.push(transaction);
      }

      // For new format with multiple operators, check if there are multiple unique st/taperiod values
      if (isNewFormat && tcsTransactions.length > 0) {
        const uniqueOperators = new Set(tcsTransactions.map(t => t._operatorGSTIN));
        const uniquePeriods = new Set(tcsTransactions.map(t => t._filingPeriod));

        // If multiple unique values exist, update top-level to indicate this
        if (uniqueOperators.size > 1) {
          gstin = `[${uniqueOperators.size} operators - see transactions below]`;
        }
        if (uniquePeriods.size > 1) {
          fp = `[${uniquePeriods.size} periods - see transactions below]`;
        }
      }

      // Check if there are validation errors
      if (validationErrors.length > 0) {
        return {
          success: false,
          error: 'Validation failed',
          validationErrors: validationErrors
        };
      }

      const gstr8Data = {
        gstin: gstin,
        fp: fp,
        tcs: tcsTransactions
      };

      return { success: true, data: gstr8Data };
    } catch (error) {
      console.error('excel:parseToJSON error:', error);
      return { success: false, error: error.message };
    }
  });

  // Handle JSON to Excel conversion for GSTR-8
  ipcMain.handle('excel:convertFromJSON', async (event, jsonData) => {
    console.log('excel:convertFromJSON handler called for GSTR-8');
    try {
      const excelBuffer = await convertJSONToExcel(jsonData);
      return { success: true, data: Array.from(excelBuffer) };
    } catch (error) {
      console.error('excel:convertFromJSON error:', error);
      return { success: false, error: error.message };
    }
  });

  // Handle template get - Creates empty GSTR-8 template
  ipcMain.handle('template:get', async () => {
    console.log('template:get handler called for GSTR-8');
    try {
      const excelBuffer = await generateTemplate();
      return { success: true, data: Array.from(excelBuffer) };
    } catch (error) {
      console.error('template:get error:', error);
      return { success: false, error: error.message };
    }
  });

  // Handle utility request for state code map
  ipcMain.handle('util:getStateCodeMap', async () => {
    return GSTR8_SCHEMA.stateCodes;
  });

  // Handle show file in folder
  ipcMain.handle('shell:showItemInFolder', async (event, filePath) => {
    shell.showItemInFolder(filePath);
  });

  console.log('All GSTR-8 IPC handlers registered successfully');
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
