// GSTR-8 Schema Definition
// Goods and Services Tax Return for E-Commerce Operators

const GSTR8_SCHEMA = {
  // Root level fields
  rootFields: {
    gstin: { label: 'GSTIN of E-Commerce Operator', required: true },
    fp: { label: 'Filing Period (MMYYYY)', required: true }
  },

  // TCS transaction fields (array items)
  // Field order matches government JSON format
  tcsFields: [
    { key: 'stin', label: 'GSTIN of supplier', excelCol: 'B', required: true },
    { key: 'tradeName', label: 'Trade name/Legal name of supplier', excelCol: 'C', required: false, excludeFromJson: true },
    { key: 'pos', label: 'POS', excelCol: 'D', required: true, type: 'stateCode', format: 'codeOnly' },
    { key: 'amt', label: 'Net amount liable for TCS', excelCol: 'I', required: true, type: 'number', calculated: true },
    { key: 'supR', label: 'Gross value to registered', excelCol: 'E', required: true, type: 'number', default: 0 },
    { key: 'retsupR', label: 'Value returned by registered', excelCol: 'F', required: true, type: 'number', default: 0 },
    { key: 'supU', label: 'Gross value to unregistered', excelCol: 'G', required: true, type: 'number', default: 0 },
    { key: 'retsupU', label: 'Value returned by unregistered', excelCol: 'H', required: true, type: 'number', default: 0 },
    { key: 'iamt', label: 'Integrated tax', excelCol: 'J', required: true, type: 'number', default: 0 },
    { key: 'camt', label: 'Central tax', excelCol: 'K', required: true, type: 'number', default: 0 },
    { key: 'samt', label: 'State/UT tax', excelCol: 'L', required: true, type: 'number', default: 0 },
    { key: 'flag', label: 'Action', excelCol: 'M', required: true, default: 'A' }
  ],

  // Excel sheet configuration
  excelConfig: {
    sheetName: '3 TCS',
    headerRow: 0, // Headers are in row 1 (0-indexed: row 0)
    dataStartRow: 2 // Data starts from row 3 (0-indexed: row 2)
  },

  // State code mappings
  stateCodes: {
    '01': 'Jammu and Kashmir',
    '02': 'Himachal Pradesh',
    '03': 'Punjab',
    '04': 'Chandigarh',
    '05': 'Uttarakhand',
    '06': 'Haryana',
    '07': 'Delhi',
    '08': 'Rajasthan',
    '09': 'Uttar Pradesh',
    '10': 'Bihar',
    '11': 'Sikkim',
    '12': 'Arunachal Pradesh',
    '13': 'Nagaland',
    '14': 'Manipur',
    '15': 'Mizoram',
    '16': 'Tripura',
    '17': 'Meghalaya',
    '18': 'Assam',
    '19': 'West Bengal',
    '20': 'Jharkhand',
    '21': 'Odisha',
    '22': 'Chhattisgarh',
    '23': 'Madhya Pradesh',
    '24': 'Gujarat',
    '25': 'Daman and Diu',
    '26': 'Dadra and Nagar Haveli',
    '27': 'Maharashtra',
    '28': 'Andhra Pradesh (Old)',
    '29': 'Karnataka',
    '30': 'Goa',
    '31': 'Lakshadweep',
    '32': 'Kerala',
    '33': 'Tamil Nadu',
    '34': 'Puducherry',
    '35': 'Andaman and Nicobar',
    '36': 'Telangana',
    '37': 'Andhra Pradesh',
    '38': 'Ladakh'
  }
};

// Helper function to extract state code from POS string (e.g., "02-Himachal Pradesh" -> "02")
function extractStateCode(posValue) {
  if (!posValue) return '';
  if (typeof posValue === 'number') return posValue.toString().padStart(2, '0');
  const match = posValue.toString().match(/^(\d{1,2})/);
  return match ? match[1].padStart(2, '0') : posValue;
}

// Helper function to format POS for Excel display (e.g., "02" -> "02-Himachal Pradesh")
function formatPOSForExcel(stateCode) {
  const code = stateCode.toString().padStart(2, '0');
  const stateName = GSTR8_SCHEMA.stateCodes[code];
  return stateName ? `${code}-${stateName}` : code;
}

// Calculate net amount liable for TCS
function calculateNetAmount(supR, retsupR, supU, retsupU) {
  const netR = (supR || 0) - (retsupR || 0);
  const netU = (supU || 0) - (retsupU || 0);
  return netR + netU;
}

// Convert filing period to MMYYYY format
// Handles: Excel date serials, string dates, and already formatted MMYYYY
function formatFilingPeriod(value) {
  if (!value) return '';

  const strValue = String(value).trim();

  // Already in MMYYYY format (6 digits)
  if (/^\d{6}$/.test(strValue)) {
    return strValue;
  }

  // Check if it's an Excel date serial (number > 1000)
  const numValue = Number(value);
  if (!isNaN(numValue) && numValue > 1000) {
    // Convert Excel date serial to JavaScript Date
    // Excel epoch: December 30, 1899 (corrects for Excel's leap year bug)
    const excelEpoch = new Date(1899, 11, 30);
    const date = new Date(excelEpoch.getTime() + numValue * 24 * 60 * 60 * 1000);

    const month = String(date.getMonth() + 1).padStart(2, '0');
    const year = String(date.getFullYear());
    return month + year;
  }

  // Handle 5-digit format (like 12026 -> 012026)
  if (strValue.length === 5 && /^\d{5}$/.test(strValue)) {
    return '0' + strValue;
  }

  // Return as-is if we can't convert
  return strValue;
}

// Validate tax type based on state codes (GSTIN vs POS)
// Intra-state: Same state codes -> CGST + SGST (camt, samt)
// Inter-state: Different state codes -> IGST (iamt)
// Also validates tax amounts: 0.25% each for CGST/SGST or 0.5% for IGST
// Also validates net amount calculation
function validateTaxType(transaction, rowNumber) {
  const errors = [];

  // Validation 3: Net amount calculation
  // amt = (supR - retsupR) + (supU - retsupU)
  const expectedNetAmount = (transaction.supR - transaction.retsupR) + (transaction.supU - transaction.retsupU);
  if (transaction.amt !== expectedNetAmount) {
    errors.push({
      row: rowNumber,
      field: 'amt',
      message: `Row ${rowNumber}: Net amount liable for TCS (amt) should equal (supR - retsupR) + (supU - retsupU). Expected: ${expectedNetAmount}, Found: ${transaction.amt}. Formula: (${transaction.supR} - ${transaction.retsupR}) + (${transaction.supU} - ${transaction.retsupU}) = ${expectedNetAmount}`
    });
  }

  // Extract state codes
  const stinStateCode = transaction.stin.substring(0, 2);
  const posStateCode = extractStateCode(transaction.pos);

  // Calculate expected tax amounts (0.5% total)
  const expectedCGST = Math.round((transaction.amt * 0.0025) * 100) / 100; // 0.25% rounded to 2 decimals
  const expectedSGST = Math.round((transaction.amt * 0.0025) * 100) / 100; // 0.25% rounded to 2 decimals
  const expectedIGST = Math.round((transaction.amt * 0.005) * 100) / 100;  // 0.5% rounded to 2 decimals

  // Allow small tolerance for rounding differences between Excel and JavaScript
  const tolerance = 0.01;

  if (stinStateCode === posStateCode) {
    // Intra-state: must have CGST + SGST, no IGST
    if (transaction.iamt > 0) {
      errors.push({
        row: rowNumber,
        field: 'iamt',
        message: `Row ${rowNumber}: Intra-state transaction (GSTIN state: ${stinStateCode}, POS: ${posStateCode}) should not have Integrated tax (iamt). Found: ${transaction.iamt}`
      });
    }
    if (transaction.camt === 0 || transaction.camt === undefined || transaction.camt === null) {
      errors.push({
        row: rowNumber,
        field: 'camt',
        message: `Row ${rowNumber}: Intra-state transaction (GSTIN state: ${stinStateCode}, POS: ${posStateCode}) must have Central tax (camt). Found: ${transaction.camt}`
      });
    } else {
      // Validate CGST amount (0.25% of net amount) - allow small tolerance
      const camtDiff = Math.abs(transaction.camt - expectedCGST);
      if (camtDiff > tolerance) {
        errors.push({
          row: rowNumber,
          field: 'camt',
          message: `Row ${rowNumber}: Central tax (camt) should be 0.25% of net amount (${transaction.amt}). Expected: ${expectedCGST}, Found: ${transaction.camt}`
        });
      }
    }
    if (transaction.samt === 0 || transaction.samt === undefined || transaction.samt === null) {
      errors.push({
        row: rowNumber,
        field: 'samt',
        message: `Row ${rowNumber}: Intra-state transaction (GSTIN state: ${stinStateCode}, POS: ${posStateCode}) must have State/UT tax (samt). Found: ${transaction.samt}`
      });
    } else {
      // Validate SGST amount (0.25% of net amount) - allow small tolerance
      const samtDiff = Math.abs(transaction.samt - expectedSGST);
      if (samtDiff > tolerance) {
        errors.push({
          row: rowNumber,
          field: 'samt',
          message: `Row ${rowNumber}: State/UT tax (samt) should be 0.25% of net amount (${transaction.amt}). Expected: ${expectedSGST}, Found: ${transaction.samt}`
        });
      }
    }

    // Validation 4: Central tax should equal State/UT tax
    if (transaction.camt !== transaction.samt) {
      errors.push({
        row: rowNumber,
        field: 'camt,samt',
        message: `Row ${rowNumber}: Central tax (camt) should be equal to State/UT tax (samt). Found: camt=${transaction.camt}, samt=${transaction.samt}`
      });
    }
  } else {
    // Inter-state: must have IGST, no CGST/SGST
    if (transaction.iamt === 0 || transaction.iamt === undefined || transaction.iamt === null) {
      errors.push({
        row: rowNumber,
        field: 'iamt',
        message: `Row ${rowNumber}: Inter-state transaction (GSTIN state: ${stinStateCode}, POS: ${posStateCode}) must have Integrated tax (iamt). Found: ${transaction.iamt}`
      });
    } else {
      // Validate IGST amount (0.5% of net amount) - allow small tolerance
      const iamtDiff = Math.abs(transaction.iamt - expectedIGST);
      if (iamtDiff > tolerance) {
        errors.push({
          row: rowNumber,
          field: 'iamt',
          message: `Row ${rowNumber}: Integrated tax (iamt) should be 0.5% of net amount (${transaction.amt}). Expected: ${expectedIGST}, Found: ${transaction.iamt}`
        });
      }
    }
    if (transaction.camt > 0) {
      errors.push({
        row: rowNumber,
        field: 'camt',
        message: `Row ${rowNumber}: Inter-state transaction (GSTIN state: ${stinStateCode}, POS: ${posStateCode}) should not have Central tax (camt). Found: ${transaction.camt}`
      });
    }
    if (transaction.samt > 0) {
      errors.push({
        row: rowNumber,
        field: 'samt',
        message: `Row ${rowNumber}: Inter-state transaction (GSTIN state: ${stinStateCode}, POS: ${posStateCode}) should not have State/UT tax (samt). Found: ${transaction.samt}`
      });
    }
  }

  return errors;
}

module.exports = {
  GSTR8_SCHEMA,
  extractStateCode,
  formatPOSForExcel,
  calculateNetAmount,
  formatFilingPeriod,
  validateTaxType
};
