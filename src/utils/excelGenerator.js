// Excel generation utilities using ExcelJS for proper data validation support
const ExcelJS = require('exceljs');
const { GSTR8_SCHEMA, formatPOSForExcel, calculateNetAmount } = require('./gstr8Schema');

/**
 * Convert JSON data to Excel buffer using ExcelJS (with data validation)
 */
async function convertJSONToExcel(jsonData) {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('3 TCS');

  // Define cell styles
  const headerStyle1 = {
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9D9D9' } },
    font: { bold: true, size: 11, name: 'Calibri' },
    alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
    border: {
      top: { style: 'thin' },
      bottom: { style: 'thin' },
      left: { style: 'thin' },
      right: { style: 'thin' }
    }
  };

  const headerStyle2 = {
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } },
    font: { bold: true, size: 10, name: 'Calibri' },
    alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
    border: {
      top: { style: 'thin' },
      bottom: { style: 'thin' },
      left: { style: 'thin' },
      right: { style: 'thin' }
    }
  };

  const dataStyle = {
    alignment: { horizontal: 'left', vertical: 'middle' },
    border: {
      top: { style: 'thin' },
      bottom: { style: 'thin' },
      left: { style: 'thin' },
      right: { style: 'thin' }
    }
  };

  // Row 1: Main headers
  const row1 = worksheet.addRow([
    null, null, null, null, null,
    'Details of supplies made which attract TCS',
    null, null, null, null,
    'Amount of Tax Collected at Source',
    null, null,
    'Action *',
    'Sheet validation errors',
    'GST portal validation errors'
  ]);
  row1.height = 30;
  row1.eachCell((cell) => { cell.style = headerStyle1; });

  // Merge cells for row 1
  worksheet.mergeCells('F1:J1'); // "Details of supplies..."
  worksheet.mergeCells('K1:M1'); // "Amount of Tax Collected at Source"

  // Row 2: Field names
  const row2 = worksheet.addRow([
    'My GSTIN',
    'Tax period',
    'GSTIN of supplier *',
    'Trade name/Legal name of supplier',
    'POS*',
    'Gross value of supplies made to registered persons',
    'Value of supplies returned  by registered persons',
    'Gross value of supplies made to unregistered persons',
    'Value of supplies returned  by unregistered persons',
    'Net amount liable for TCS*',
    'Integrated tax  ',
    'Central tax  ',
    'State/UT tax  '
  ]);
  row2.height = 40;
  row2.eachCell((cell) => { cell.style = headerStyle2; });

  // Add data rows
  if (jsonData.tcs && Array.isArray(jsonData.tcs)) {
    jsonData.tcs.forEach(transaction => {
      const rowData = [];

      // Column A: My GSTIN
      rowData[0] = transaction._operatorGSTIN || jsonData.gstin || '';

      // Column B: Tax period
      rowData[1] = transaction._filingPeriod || jsonData.fp || '';

      // Map JSON fields to Excel columns (shifted by 2)
      GSTR8_SCHEMA.tcsFields.forEach(field => {
        const baseColIndex = field.excelCol.charCodeAt(0) - 66; // B=0, C=1, etc.
        const colIndex = baseColIndex + 2; // Shift right by 2
        let value = transaction[field.key];

        // Format POS for Excel display
        if (field.key === 'pos') {
          value = formatPOSForExcel(value);
        }

        // Map flag field
        if (field.key === 'flag' && value) {
          const flagMap = { 'A': 'Add', 'M': 'Modify', 'D': 'Delete' };
          value = flagMap[value] || value;
        }

        // Handle calculated field
        if (field.calculated && field.key === 'amt') {
          value = calculateNetAmount(
            transaction.supR,
            transaction.retsupR,
            transaction.supU,
            transaction.retsupU
          );
        }

        rowData[colIndex] = value !== undefined && value !== null ? value : (field.default || '');
      });

      const dataRow = worksheet.addRow(rowData);
      dataRow.eachCell((cell) => { cell.style = dataStyle; });
    });
  }

  // Set column widths
  worksheet.columns = [
    { width: 20 },  // A - My GSTIN
    { width: 12 },  // B - Tax period
    { width: 20 },  // C - GSTIN of supplier
    { width: 35 },  // D - Trade name
    { width: 25 },  // E - POS
    { width: 15 },  // F - supR
    { width: 15 },  // G - retsupR
    { width: 15 },  // H - supU
    { width: 15 },  // I - retsupU
    { width: 18 },  // J - amt
    { width: 15 },  // K - iamt
    { width: 15 },  // L - camt
    { width: 15 },  // M - samt
    { width: 10 },  // N - flag
    { width: 20 },  // O - errors
    { width: 20 }   // P - portal errors
  ];

  // Create hidden state codes sheet
  const stateCodeSheet = workbook.addWorksheet('StateCodeList', { state: 'hidden' });
  const stateCodes = Object.entries(GSTR8_SCHEMA.stateCodes).map(([code, name]) => [`${code}-${name}`]);
  stateCodes.forEach(([stateCode]) => {
    stateCodeSheet.addRow([stateCode]);
  });
  stateCodeSheet.getColumn(1).width = 30;

  // Add data validation for POS column (column E, index 5)
  const dataRowCount = jsonData.tcs ? jsonData.tcs.length : 0;
  const maxRows = Math.max(dataRowCount + 10, 1000); // Add some extra rows for future entries

  for (let row = 3; row <= maxRows; row++) {
    worksheet.getCell(`E${row}`).dataValidation = {
      type: 'list',
      allowBlank: false,
      formulae: [`StateCodeList!$A$1:$A$${stateCodes.length}`],
      showErrorMessage: true,
      errorStyle: 'error',
      errorTitle: 'Invalid State Code',
      error: 'Please select a valid state code from the dropdown list'
    };
  }

  // Generate buffer
  const buffer = await workbook.xlsx.writeBuffer();
  return buffer;
}

/**
 * Generate empty GSTR-8 template using ExcelJS (with data validation)
 */
async function generateTemplate() {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('3 TCS');

  // Define cell styles
  const headerStyle1 = {
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9D9D9' } },
    font: { bold: true, size: 11, name: 'Calibri' },
    alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
    border: {
      top: { style: 'thin' },
      bottom: { style: 'thin' },
      left: { style: 'thin' },
      right: { style: 'thin' }
    }
  };

  const headerStyle2 = {
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } },
    font: { bold: true, size: 10, name: 'Calibri' },
    alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
    border: {
      top: { style: 'thin' },
      bottom: { style: 'thin' },
      left: { style: 'thin' },
      right: { style: 'thin' }
    }
  };

  const dataStyle = {
    font: { size: 10, name: 'Calibri' },
    alignment: { horizontal: 'left', vertical: 'middle' },
    border: {
      top: { style: 'thin' },
      bottom: { style: 'thin' },
      left: { style: 'thin' },
      right: { style: 'thin' }
    }
  };

  // Row 1: Main headers
  const row1 = worksheet.addRow([
    null, null, null, null, null,
    'Details of supplies made which attract TCS',
    null, null, null, null,
    'Amount of Tax Collected at Source',
    null, null,
    'Action *'
  ]);
  row1.height = 30;
  row1.eachCell({ includeEmpty: true }, (cell, colNumber) => {
    if (colNumber <= 14) cell.style = headerStyle1;
  });

  // Merge cells for row 1
  worksheet.mergeCells('F1:J1'); // "Details of supplies..."
  worksheet.mergeCells('K1:M1'); // "Amount of Tax Collected at Source"

  // Row 2: Field names
  const row2 = worksheet.addRow([
    'My GSTIN',
    'Tax period',
    'GSTIN of supplier *',
    'Trade name/Legal name of supplier',
    'POS*',
    'Gross value of supplies made to registered persons',
    'Value of supplies returned  by registered persons',
    'Gross value of supplies made to unregistered persons',
    'Value of supplies returned  by unregistered persons',
    'Net amount liable for TCS*',
    'Integrated tax  ',
    'Central tax  ',
    'State/UT tax  '
  ]);
  row2.height = 40;
  row2.eachCell((cell) => { cell.style = headerStyle2; });

  // Row 3: Empty data row
  const row3 = worksheet.addRow(['', '', '', '', '', '', '', '', '', '', '', '', '', 'Add']);
  row3.height = 20;
  row3.eachCell({ includeEmpty: true }, (cell, colNumber) => {
    if (colNumber <= 14) cell.style = dataStyle;
  });

  // Set column widths
  worksheet.columns = [
    { width: 18 },  // A - My GSTIN
    { width: 10 },  // B - Tax period
    { width: 20 },  // C - GSTIN of supplier
    { width: 35 },  // D - Trade name
    { width: 20 },  // E - POS
    { width: 15 },  // F - supR
    { width: 15 },  // G - retsupR
    { width: 15 },  // H - supU
    { width: 15 },  // I - retsupU
    { width: 18 },  // J - amt
    { width: 15 },  // K - iamt
    { width: 15 },  // L - camt
    { width: 15 },  // M - samt
    { width: 10 }   // N - flag
  ];

  // Create hidden state codes sheet
  const stateCodeSheet = workbook.addWorksheet('StateCodeList', { state: 'hidden' });
  const stateCodes = Object.entries(GSTR8_SCHEMA.stateCodes).map(([code, name]) => [`${code}-${name}`]);
  stateCodes.forEach(([stateCode]) => {
    stateCodeSheet.addRow([stateCode]);
  });
  stateCodeSheet.getColumn(1).width = 30;

  // Add data validation for POS column (column E)
  for (let row = 3; row <= 1000; row++) {
    worksheet.getCell(`E${row}`).dataValidation = {
      type: 'list',
      allowBlank: false,
      formulae: [`StateCodeList!$A$1:$A$${stateCodes.length}`],
      showErrorMessage: true,
      errorStyle: 'error',
      errorTitle: 'Invalid State Code',
      error: 'Please select a valid state code from the dropdown list'
    };
  }

  // Generate buffer
  const buffer = await workbook.xlsx.writeBuffer();
  return buffer;
}

module.exports = {
  convertJSONToExcel,
  generateTemplate
};
