# GST Convert

**GST Convert** is a desktop application for converting GST Return for E-Commerce Operators (GSTR-8) data between Excel and JSON formats.

## What is GSTR-8?

GSTR-8 is the GST return filed by **e-commerce operators** who are required to collect Tax Collected at Source (TCS) on supplies made through their platform. This tool helps convert data between:
- **Excel format** (GSTR-8 Offline Utility)
- **JSON format** (Government portal upload format)

## Features

- **Bidirectional Conversion**: Convert Excel files to JSON and JSON files to Excel
- **Drag & Drop Support**: Simply drag files onto the application window
- **Data Preview**: Visual tree view of your GSTR-8 data structure
- **Template Download**: Get a pre-formatted Excel template matching government format
- **Automatic Calculations**: Calculates net TCS amount automatically
- **State Code Handling**: Properly formats Place of Supply (POS) codes

## Installation & Usage

### Prerequisites
Node.js and npm installed on your system

### Run the Application

```bash
npm install  # First time only
npm start
```

## How to Use

### 1. Load Your Data
- **Drag & Drop**: Drag an Excel (.xlsx, .xls, .xlsm) or JSON (.json) file onto the drop zone
- **File Picker**: Click "Open Excel File" or "Open JSON File" buttons

### 2. View Data
The data will be displayed in a tree view showing:
- `gstin`: E-commerce operator's GSTIN
- `fp`: Filing period (MMYYYY format)
- `tcs`: Array of TCS transactions

### 3. Convert
- **Excel → JSON**: Click "Convert to JSON" to save in government portal format
- **JSON → Excel**: Click "Convert to Excel" to generate Excel file

### 4. Download Template
Click "Download Template" to get a blank Excel file with correct GSTR-8 structure

## Excel File Structure

The application works with the **"3 TCS"** sheet from the GSTR-8 Offline Utility.

### Columns Mapping:

| Excel Column | Field Name | JSON Key | Description |
|--------------|------------|----------|-------------|
| B | GSTIN of supplier * | `stin` | 15-digit GSTIN |
| C | Trade name | - | Not in JSON |
| D | POS * | `pos` | State code (02-37) |
| E | Gross value to registered | `supR` | Supplies to registered persons |
| F | Value returned by registered | `retsupR` | Returns from registered |
| G | Gross value to unregistered | `supU` | Supplies to unregistered persons |
| H | Value returned by unregistered | `retsupU` | Returns from unregistered |
| I | Net amount liable for TCS * | `amt` | Auto-calculated |
| J | Integrated tax | `iamt` | IGST amount |
| K | Central tax | `camt` | CGST amount |
| L | State/UT tax | `samt` | SGST/UTGST amount |
| M | Action * | `flag` | A=Add, M=Modify, D=Delete |

**Note:** Fields marked with * are mandatory

## JSON Structure

```json
{
  "gstin": "13AAACO4007A1CP",
  "fp": "012026",
  "tcs": [
    {
      "stin": "13AABCI2726B1ZB",
      "pos": "13",
      "amt": 3560,
      "supR": 0,
      "retsupR": 0,
      "supU": 3560,
      "retsupU": 0,
      "iamt": 0,
      "camt": 8.9,
      "samt": 8.9,
      "flag": "A"
    }
  ]
}
```

### Field Descriptions:

- **gstin**: GSTIN of e-commerce operator (15 characters)
- **fp**: Filing period in MMYYYY format (e.g., "012026" = January 2026)
- **tcs**: Array of Tax Collected at Source transactions

### TCS Transaction Fields:

- **stin**: Supplier's GSTIN (15 characters)
- **pos**: Place of Supply (2-digit state code: "01" to "38")
- **amt**: Net amount liable for TCS (calculated automatically)
- **supR**: Gross value of supplies to registered persons
- **retsupR**: Value of supplies returned by registered persons
- **supU**: Gross value of supplies to unregistered persons
- **retsupU**: Value of supplies returned by unregistered persons
- **iamt**: Integrated GST (IGST) amount collected
- **camt**: Central GST (CGST) amount collected
- **samt**: State/UT GST (SGST/UTGST) amount collected
- **flag**: Action flag ("A" = Add, "M" = Modify, "D" = Delete)

## State Codes (Place of Supply)

| Code | State |
|------|-------|
| 02 | Himachal Pradesh |
| 03 | Punjab |
| 05 | Uttarakhand |
| 06 | Haryana |
| 07 | Delhi |
| 08 | Rajasthan |
| 09 | Uttar Pradesh |
| 13 | Nagaland |
| 24 | Gujarat |
| 27 | Maharashtra |
| ... | (and others 01-38) |

## Calculation Logic

### Net Amount Liable for TCS:
```
amt = (supR - retsupR) + (supU - retsupU)
```

This represents the net value of supplies after accounting for returns.

## Testing

A sample GSTR-8 JSON file is included: `sample-gstr8.json`

Try it out:
1. Run `npm start`
2. Drag `sample-gstr8.json` onto the app
3. View the data in the tree preview
4. Click "Convert to Excel" to see the Excel output
5. Try loading the generated Excel file back

## Project Structure

```
gstr8-converter/
├── main.js                     # Main process (Electron)
├── preload.js                  # IPC bridge
├── index.html                  # UI
├── src/
│   ├── renderer/
│   │   ├── app-simple.js      # Main app logic
│   │   └── styles.css         # Styles
│   └── utils/
│       └── gstr8Schema.js     # GSTR-8 field definitions
├── docs/                       # Real sample files from CA
├── sample-gstr8.json          # Sample data file
└── package.json
```

## Development

To enable developer tools, uncomment this line in `main.js`:

```javascript
mainWindow.webContents.openDevTools();
```

## Important Notes

1. **Government Format Compliance**: This tool follows the official GSTR-8 Offline Utility format (v7.6)
2. **Data Validation**: The application does not perform extensive validation. Ensure data accuracy before uploading to GST portal
3. **State Codes**: Use correct 2-digit state codes (01-38)
4. **GSTIN Format**: All GSTINs must be exactly 15 characters
5. **Filing Period**: Use MMYYYY format (e.g., "012026" for January 2026)

## For CA Professionals

This tool is designed to work with real GSTR-8 data. The included sample files in the `docs/` folder demonstrate the exact structure used by CAs working with e-commerce operators.

### Common Use Cases:
- Converting Excel worksheets to JSON for batch uploads
- Converting portal JSON downloads back to Excel for analysis
- Creating templates for clients
- Validating data structure before portal submission

## Troubleshooting

**Issue**: "Sheet '3 TCS' not found"
- **Solution**: Ensure you're using a GSTR-8 Offline Utility Excel file with the correct sheet name

**Issue**: Data not showing after loading Excel
- **Solution**: Check that data starts from row 6 (after headers) and GSTIN column (B) is populated

**Issue**: State codes not displaying correctly
- **Solution**: Verify POS values are 2-digit codes (01-38) or formatted as "02-Himachal Pradesh"

## License

ISC

## Support

For issues or questions, check the GSTR-8 Offline Utility documentation from the GST portal.
