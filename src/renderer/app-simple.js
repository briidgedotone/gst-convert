// ============================================================================
// ITR-1 SCHEMA DEFINITION
// ============================================================================

const ITR1_SCHEMA = {
  fields: [
    // Form Info
    { path: 'ITR.Form_ITR1.FormName', label: 'Form Name', default: 'ITR-1' },
    { path: 'ITR.Form_ITR1.Description', label: 'Description', default: 'For Individuals having income from Salary, One House Property, Other Sources' },
    { path: 'ITR.Form_ITR1.AssessmentYear', label: 'Assessment Year', required: true },
    { path: 'ITR.Form_ITR1.SchemaVer', label: 'Schema Version', default: '1.0' },
    { path: 'ITR.Form_ITR1.FormVer', label: 'Form Version', default: '1.0' },

    // Personal Info
    { path: 'ITR.PersonalInfo.PAN', label: 'PAN', required: true },
    { path: 'ITR.PersonalInfo.Name.FirstName', label: 'First Name', required: true },
    { path: 'ITR.PersonalInfo.Name.MiddleName', label: 'Middle Name' },
    { path: 'ITR.PersonalInfo.Name.LastName', label: 'Last Name', required: true },
    { path: 'ITR.PersonalInfo.DOB', label: 'Date of Birth', required: true },
    { path: 'ITR.PersonalInfo.Gender', label: 'Gender', required: true },
    { path: 'ITR.PersonalInfo.Status', label: 'Status', default: 'Individual' },
    { path: 'ITR.PersonalInfo.ResidentialStatus', label: 'Residential Status', required: true },
    { path: 'ITR.PersonalInfo.MobileNo', label: 'Mobile Number', required: true },
    { path: 'ITR.PersonalInfo.EmailAddress', label: 'Email', required: true },

    // Address
    { path: 'ITR.Address.ResidenceNo', label: 'Residence No', required: true },
    { path: 'ITR.Address.LocalityOrArea', label: 'Locality/Area', required: true },
    { path: 'ITR.Address.CityOrTown', label: 'City/Town', required: true },
    { path: 'ITR.Address.StateCode', label: 'State Code', required: true },
    { path: 'ITR.Address.CountryCode', label: 'Country Code', default: '91' },
    { path: 'ITR.Address.PinCode', label: 'Pin Code', required: true },

    // Filing Status
    { path: 'ITR.FilingStatus.ReturnFileSec', label: 'Return File Section', required: true },
    { path: 'ITR.FilingStatus.OrigRetFiledDate', label: 'Original Return Filed Date' },
    { path: 'ITR.FilingStatus.AadhaarLinked', label: 'Aadhaar Linked', required: true },

    // Income Details - Salary
    { path: 'ITR.IncomeDetails.Salary.GrossSalary', label: 'Gross Salary', required: true },
    { path: 'ITR.IncomeDetails.Salary.StandardDeduction', label: 'Standard Deduction' },
    { path: 'ITR.IncomeDetails.Salary.NetSalary', label: 'Net Salary' },

    // Income Details - House Property
    { path: 'ITR.IncomeDetails.HouseProperty.IncomeFromHP', label: 'Income from House Property' },

    // Income Details - Other Sources
    { path: 'ITR.IncomeDetails.OtherSources.InterestIncome', label: 'Interest Income' },

    // Gross Total Income
    { path: 'ITR.IncomeDetails.GrossTotalIncome', label: 'Gross Total Income' },

    // Deductions
    { path: 'ITR.Deductions.Section80C', label: 'Section 80C Deduction' },
    { path: 'ITR.Deductions.Section80D', label: 'Section 80D Deduction' },
    { path: 'ITR.Deductions.TotalDeductions', label: 'Total Deductions' },

    // Tax Computation
    { path: 'ITR.TaxComputation.TotalIncome', label: 'Total Income' },
    { path: 'ITR.TaxComputation.TaxOnTotalIncome', label: 'Tax on Total Income' },
    { path: 'ITR.TaxComputation.Rebate87A', label: 'Rebate under Section 87A' },
    { path: 'ITR.TaxComputation.NetTaxLiability', label: 'Net Tax Liability' },

    // Taxes Paid
    { path: 'ITR.TaxesPaid.TDS.EmployerTDS', label: 'TDS by Employer' },
    { path: 'ITR.TaxesPaid.TotalTaxesPaid', label: 'Total Taxes Paid' },

    // Refund
    { path: 'ITR.Refund.RefundAmount', label: 'Refund Amount' },
    { path: 'ITR.Refund.BankAccountNo', label: 'Bank Account Number', required: true },
    { path: 'ITR.Refund.IFSC', label: 'IFSC Code', required: true },

    // Verification
    { path: 'ITR.Verification.AssesseeName', label: 'Assessee Name', required: true },
    { path: 'ITR.Verification.FatherName', label: 'Father Name', required: true },
    { path: 'ITR.Verification.Place', label: 'Place', required: true },
    { path: 'ITR.Verification.Date', label: 'Verification Date', required: true },
    { path: 'ITR.Verification.Capacity', label: 'Capacity', default: 'Self' }
  ]
};

// Helper functions for nested paths
function getValueByPath(obj, path) {
  return path.split('.').reduce((current, key) => current?.[key], obj);
}

// ============================================================================
// MAIN APPLICATION
// ============================================================================

let currentData = null;
let currentFileType = null;
let currentFilePath = null;

const dropZone = document.getElementById('dropZone');
const fileInfo = document.getElementById('fileInfo');
const actionsSection = document.getElementById('actionsSection');
const previewSection = document.getElementById('previewSection');
const tabContainer = document.getElementById('tabContainer');
const groupSelector = document.getElementById('groupSelector');
const groupSearch = document.getElementById('groupSearch');
const btnClearSearch = document.getElementById('btnClearSearch');
const groupCount = document.getElementById('groupCount');
const groupList = document.getElementById('groupList');
const dataPreview = document.getElementById('dataPreview');
const statusText = document.getElementById('statusText');

// Store all groups for search/filter
let allGroups = [];
let activeGroupKey = null;

const btnOpenExcel = document.getElementById('btnOpenExcel');
const btnOpenJSON = document.getElementById('btnOpenJSON');
const btnConvertToJSON = document.getElementById('btnConvertToJSON');
const btnConvertToExcel = document.getElementById('btnConvertToExcel');
const btnDownloadTemplate = document.getElementById('btnDownloadTemplate');
const btnCollapseAll = document.getElementById('btnCollapseAll');
const btnExpandAll = document.getElementById('btnExpandAll');

const errorModal = document.getElementById('errorModal');
const errorModalTitle = document.getElementById('errorModalTitle');
const errorModalMessage = document.getElementById('errorModalMessage');
const errorModalDetails = document.getElementById('errorModalDetails');
const btnDownloadTemplateModal = document.getElementById('btnDownloadTemplateModal');
const btnCloseModal = document.getElementById('btnCloseModal');

function initializeEventListeners() {
  btnOpenExcel.addEventListener('click', () => openFile(['xlsx', 'xls', 'xlsm']));
  btnOpenJSON.addEventListener('click', openJSONFiles);

  dropZone.addEventListener('dragover', handleDragOver);
  dropZone.addEventListener('dragleave', handleDragLeave);
  dropZone.addEventListener('drop', handleDrop);

  btnConvertToJSON.addEventListener('click', convertToJSON);
  btnConvertToExcel.addEventListener('click', convertToExcel);
  btnDownloadTemplate.addEventListener('click', downloadTemplate);

  btnCollapseAll.addEventListener('click', () => toggleAllNodes(false));
  btnExpandAll.addEventListener('click', () => toggleAllNodes(true));

  btnCloseModal.addEventListener('click', closeErrorModal);
  btnDownloadTemplateModal.addEventListener('click', () => {
    closeErrorModal();
    downloadTemplate();
  });

  // Close modal on backdrop click
  errorModal.addEventListener('click', (e) => {
    if (e.target === errorModal) {
      closeErrorModal();
    }
  });
}

function handleDragOver(e) {
  e.preventDefault();
  dropZone.classList.add('drag-over');
}

function handleDragLeave(e) {
  e.preventDefault();
  dropZone.classList.remove('drag-over');
}

async function handleDrop(e) {
  e.preventDefault();
  dropZone.classList.remove('drag-over');

  const files = e.dataTransfer.files;
  if (files.length > 0) {
    const file = files[0];
    const ext = file.name.split('.').pop().toLowerCase();

    if (['xlsx', 'xls', 'xlsm', 'json', 'zip'].includes(ext)) {
      try {
        const filePath = window.electronAPI.getPathForFile(file);

        // Handle ZIP files separately
        if (ext === 'zip') {
          await handleZIPFile(filePath);
        } else {
          await loadFile(filePath);
        }
      } catch (error) {
        // Error handling is now in loadFile function
        console.error('Drop error:', error);
      }
    } else {
      showErrorModal(
        'Unsupported File Type',
        'Please use Excel files (.xlsx, .xls, .xlsm), JSON files (.json), or ZIP files (.zip).',
        '',
        false
      );
    }
  }
}

async function openFile(extensions) {
  try {
    const filters = extensions.map(ext => {
      if (ext === 'xlsx' || ext === 'xls' || ext === 'xlsm') {
        return { name: 'Excel Files', extensions: ['xlsx', 'xls', 'xlsm'] };
      } else if (ext === 'json') {
        return { name: 'JSON Files', extensions: ['json'] };
      }
    }).filter((f, i, arr) => {
      // Remove duplicate filters (since xlsx, xls, xlsm all map to the same filter)
      return i === arr.findIndex(t => t && f && t.name === f.name);
    });

    const result = await window.electronAPI.openFileDialog(filters);

    if (!result.canceled) {
      await loadFile(result.filePath);
    }
  } catch (error) {
    showStatus(`Error opening file: ${error.message}`, 'error');
  }
}

async function openJSONFiles() {
  try {
    showStatus('Select JSON file(s) or ZIP file...', 'info');

    const filters = [
      { name: 'JSON & ZIP Files', extensions: ['json', 'zip'] },
      { name: 'All Files', extensions: ['*'] }
    ];
    const result = await window.electronAPI.openMultipleFilesDialog(filters);

    if (!result.canceled && result.filePaths && result.filePaths.length > 0) {
      const filePath = result.filePaths[0];
      const ext = filePath.split('.').pop().toLowerCase();

      // Handle ZIP files
      if (ext === 'zip') {
        await handleZIPFile(filePath);
        return;
      }

      // Handle single JSON file
      if (result.filePaths.length === 1) {
        await loadFile(filePath);
        return;
      }

      // Handle multiple JSON files - merge them
      showStatus(`Merging ${result.filePaths.length} JSON files...`, 'info');

      const mergeResult = await window.electronAPI.mergeJSONFiles(result.filePaths);

      if (!mergeResult.success) {
        throw new Error(mergeResult.error);
      }

      currentData = mergeResult.data;
      currentFileType = 'json-merged';
      currentFilePath = `${result.filePaths.length} files merged`;

      const stats = currentData._mergeStats;
      showFileInfo(
        `Merged ${stats.successFiles} JSON files`,
        'json'
      );

      showStatus(
        `Merged ${stats.totalFiles} files: ${stats.operators.length} operators, ${stats.periods.length} periods, ${stats.totalTransactions} transactions total`,
        'success'
      );

      showActions();
      renderPreview(currentData);
    }
  } catch (error) {
    showStatus(`Error opening files: ${error.message}`, 'error');
    showErrorModal(
      'File Error',
      error.message,
      'Please ensure all files are valid GSTR-8 JSON format.',
      false
    );
  }
}

async function handleZIPFile(filePath) {
  try {
    showStatus('Extracting JSON files from ZIP...', 'info');

    const zipResult = await window.electronAPI.readZipFile(filePath);

    if (!zipResult.success) {
      throw new Error(zipResult.error);
    }

    if (zipResult.files.length === 0) {
      throw new Error('No JSON files found in the ZIP archive');
    }

    showStatus(`Found ${zipResult.files.length} JSON files. Merging...`, 'info');

      // Parse JSON content from each file
      const allTransactions = [];
      const fileStats = {
        totalFiles: zipResult.files.length,
        successFiles: 0,
        failedFiles: 0,
        operators: new Set(),
        periods: new Set(),
        totalTransactions: 0
      };

      for (const file of zipResult.files) {
        try {
          const jsonData = JSON.parse(file.content);

          // Validate GSTR-8 format
          if (!jsonData.gstin || !jsonData.fp || !Array.isArray(jsonData.tcs)) {
            console.warn(`Invalid GSTR-8 format in file: ${file.fileName}`);
            fileStats.failedFiles++;
            continue;
          }

          // Add operator GSTIN and filing period to each transaction
          jsonData.tcs.forEach(transaction => {
            const enrichedTransaction = {
              ...transaction,
              _operatorGSTIN: jsonData.gstin,
              _filingPeriod: jsonData.fp
            };
            allTransactions.push(enrichedTransaction);

            fileStats.operators.add(jsonData.gstin);
            fileStats.periods.add(jsonData.fp);
          });

          fileStats.successFiles++;
          fileStats.totalTransactions += jsonData.tcs.length;

        } catch (parseError) {
          console.error(`Error parsing file ${file.fileName}:`, parseError);
          fileStats.failedFiles++;
        }
      }

      // Sort transactions
      allTransactions.sort((a, b) => {
        const keyA = `${a._operatorGSTIN}_${a._filingPeriod}`;
        const keyB = `${b._operatorGSTIN}_${b._filingPeriod}`;
        return keyA.localeCompare(keyB);
      });

      // Create merged data
      currentData = {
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

    currentFileType = 'json-merged';
    currentFilePath = filePath;

    showFileInfo(`ZIP: ${filePath.split('/').pop()}`, 'zip');

    showStatus(
      `Extracted ${fileStats.successFiles} files: ${fileStats.operators.size} operators, ${fileStats.periods.size} periods, ${fileStats.totalTransactions} transactions`,
      'success'
    );

    showActions();
    renderPreview(currentData);
  } catch (error) {
    showStatus(`Error loading ZIP file: ${error.message}`, 'error');
    showErrorModal(
      'ZIP Error',
      error.message,
      'Please ensure the ZIP file contains valid GSTR-8 JSON files.',
      false
    );
  }
}

async function loadFile(filePath) {
  try {
    showStatus('Loading file...', 'info');

    const ext = filePath.split('.').pop().toLowerCase();
    const readResult = await window.electronAPI.readFile(filePath);

    if (!readResult.success) {
      throw new Error(readResult.error);
    }

    if (ext === 'json') {
      const buffer = new Uint8Array(readResult.data);
      const jsonText = new TextDecoder().decode(buffer);
      currentData = JSON.parse(jsonText);
      currentFileType = 'json';
    } else if (ext === 'xlsx' || ext === 'xls' || ext === 'xlsm') {
      const parseResult = await window.electronAPI.parseExcelToJSON(readResult.data);

      if (!parseResult.success) {
        // Check if there are validation errors
        if (parseResult.validationErrors && parseResult.validationErrors.length > 0) {
          const errorMessages = parseResult.validationErrors
            .map(err => `  • ${err.message}`)
            .join('\n');

          throw new Error(`Validation failed:\n\n${errorMessages}\n\nPlease fix these errors in your Excel file and try again.`);
        }
        throw new Error(parseResult.error);
      }

      currentData = parseResult.data;
      currentFileType = 'excel';
    }

    currentFilePath = filePath;

    showFileInfo(filePath, ext);
    showActions();
    renderPreview(currentData);
    showStatus('File loaded successfully!', 'success');

  } catch (error) {
    console.error('Load file error:', error);

    // Check if this is a GSTR-8 format error
    if (error.message.startsWith('INVALID_GSTR8_FORMAT:')) {
      const parts = error.message.split('|');
      const mainMessage = parts[0].replace('INVALID_GSTR8_FORMAT:', '');
      const details = parts[1] || '';
      showErrorModal(
        'Invalid File Format',
        mainMessage + '\n\nThis app works with GSTR-8 Excel files only. Please use the correct template or download one using the button below.',
        details,
        true // Show download template button
      );
    } else {
      showStatus(`Error loading file: ${error.message}`, 'error');
    }
  }
}

function showFileInfo(filePath, ext) {
  const fileName = filePath.split('/').pop();
  fileInfo.innerHTML = `
    <strong>${fileName}</strong> • ${ext.toUpperCase()}
  `;
  fileInfo.classList.add('show');
}

function showActions() {
  if (currentFileType === 'excel') {
    btnConvertToJSON.disabled = false;
    btnConvertToExcel.disabled = true;
  } else if (currentFileType === 'json' || currentFileType === 'json-merged') {
    btnConvertToJSON.disabled = true;
    btnConvertToExcel.disabled = false;
  }
}

function renderPreview(data) {
  previewSection.classList.remove('hidden');
  dataPreview.innerHTML = '';
  tabContainer.innerHTML = '';
  groupSelector.classList.add('hidden');
  allGroups = [];
  activeGroupKey = null;

  // Check if this is merged data
  if (data._mergeStats && data.tcs && Array.isArray(data.tcs)) {
    // Group transactions by operator + period
    const groups = {};
    data.tcs.forEach(transaction => {
      const key = `${transaction._operatorGSTIN}_${transaction._filingPeriod}`;
      if (!groups[key]) {
        groups[key] = {
          key: key,
          operator: transaction._operatorGSTIN,
          period: transaction._filingPeriod,
          transactions: []
        };
      }
      groups[key].transactions.push(transaction);
    });

    const groupKeys = Object.keys(groups).sort();

    if (groupKeys.length > 1) {
      // Store groups for search
      allGroups = groupKeys.map(key => groups[key]);

      // Threshold: 10 groups or less = tabs, more = dropdown
      if (groupKeys.length <= 10) {
        // Use tabs
        tabContainer.classList.remove('hidden');
        renderTabs(groups, groupKeys);
      } else {
        // Use dropdown with search
        groupSelector.classList.remove('hidden');
        renderGroupSelector(groups, groupKeys);
      }
    } else {
      // Only one group, no need for tabs or dropdown
      const tree = createTreeNode(data, 'GSTR8');
      dataPreview.appendChild(tree);
    }
  } else {
    // Single file - no tabs or dropdown
    const tree = createTreeNode(data, 'GSTR8');
    dataPreview.appendChild(tree);
  }
}

function renderTabs(groups, groupKeys) {
  groupKeys.forEach((key, index) => {
    const group = groups[key];
    const tab = document.createElement('div');
    tab.className = 'tab-item' + (index === 0 ? ' active' : '');
    tab.dataset.groupKey = key;

    // Format operator GSTIN (first 2 digits + last 5 chars)
    const operatorShort = group.operator.length > 7
      ? `${group.operator.substring(0, 2)}...${group.operator.slice(-5)}`
      : group.operator;

    // Create tab label
    const labelSpan = document.createElement('span');
    labelSpan.className = 'tab-item-label';
    labelSpan.innerHTML = `
      <span>${operatorShort} - ${group.period}</span>
      <span class="tab-count">(${group.transactions.length})</span>
    `;

    // Create close button
    const closeBtn = document.createElement('button');
    closeBtn.className = 'tab-close';
    closeBtn.innerHTML = '×';
    closeBtn.title = 'Remove this group';

    // Handle tab click (switch view)
    labelSpan.addEventListener('click', () => {
      // Remove active from all tabs
      tabContainer.querySelectorAll('.tab-item').forEach(t => t.classList.remove('active'));
      // Add active to clicked tab
      tab.classList.add('active');
      // Render this group's data
      renderGroupData(group);
    });

    // Handle close button click (remove group)
    closeBtn.addEventListener('click', (e) => {
      e.stopPropagation(); // Don't trigger tab click
      removeGroup(key);
    });

    tab.appendChild(labelSpan);
    tab.appendChild(closeBtn);
    tabContainer.appendChild(tab);
  });

  // Render first group by default
  renderGroupData(groups[groupKeys[0]]);
}

function removeGroup(groupKey) {
  // Remove transactions for this group from currentData
  if (currentData && currentData.tcs) {
    currentData.tcs = currentData.tcs.filter(t => {
      const key = `${t._operatorGSTIN}_${t._filingPeriod}`;
      return key !== groupKey;
    });

    // Update merge stats
    if (currentData._mergeStats) {
      const remainingOperators = new Set();
      const remainingPeriods = new Set();

      currentData.tcs.forEach(t => {
        remainingOperators.add(t._operatorGSTIN);
        remainingPeriods.add(t._filingPeriod);
      });

      currentData._mergeStats.operators = Array.from(remainingOperators);
      currentData._mergeStats.periods = Array.from(remainingPeriods);
      currentData._mergeStats.totalTransactions = currentData.tcs.length;
      currentData._mergeStats.successFiles = remainingOperators.size;

      // Update top-level gstin and fp
      if (remainingOperators.size > 1) {
        currentData.gstin = `[${remainingOperators.size} operators - see transactions below]`;
      } else if (remainingOperators.size === 1) {
        currentData.gstin = Array.from(remainingOperators)[0];
      }

      if (remainingPeriods.size > 1) {
        currentData.fp = `[${remainingPeriods.size} periods - see transactions below]`;
      } else if (remainingPeriods.size === 1) {
        currentData.fp = Array.from(remainingPeriods)[0];
      }
    }

    // Re-render preview
    if (currentData.tcs.length === 0) {
      // No data left - show empty state
      dataPreview.innerHTML = '<div style="padding: 20px; text-align: center; color: #80848e;">No data to display</div>';
      tabContainer.classList.add('hidden');
      showStatus('All groups removed', 'info');
    } else {
      renderPreview(currentData);
      showStatus(`Group removed. ${currentData.tcs.length} transactions remaining`, 'success');
    }
  }
}

function renderGroupSelector(groups, groupKeys) {
  // Setup search functionality
  groupSearch.value = '';
  btnClearSearch.classList.add('hidden');

  groupSearch.addEventListener('input', filterGroups);
  btnClearSearch.addEventListener('click', () => {
    groupSearch.value = '';
    btnClearSearch.classList.add('hidden');
    filterGroups();
  });

  // Render all groups initially
  renderGroupList(allGroups);

  // Render first group by default
  activeGroupKey = groupKeys[0];
  renderGroupData(groups[groupKeys[0]]);
}

function filterGroups() {
  const searchTerm = groupSearch.value.toLowerCase().trim();

  if (searchTerm) {
    btnClearSearch.classList.remove('hidden');
    const filtered = allGroups.filter(group =>
      group.operator.toLowerCase().includes(searchTerm) ||
      group.period.toLowerCase().includes(searchTerm)
    );
    renderGroupList(filtered);
  } else {
    btnClearSearch.classList.add('hidden');
    renderGroupList(allGroups);
  }
}

function renderGroupList(groups) {
  groupList.innerHTML = '';

  // Update count
  groupCount.textContent = `Showing ${groups.length} of ${allGroups.length} groups`;

  // Render groups (with simple virtualization for very large lists)
  const maxVisible = 100; // Only render first 100 visible
  const visibleGroups = groups.slice(0, maxVisible);

  visibleGroups.forEach(group => {
    const item = document.createElement('div');
    item.className = 'group-item' + (group.key === activeGroupKey ? ' active' : '');
    item.dataset.groupKey = group.key;

    const operatorShort = group.operator.length > 7
      ? `${group.operator.substring(0, 2)}...${group.operator.slice(-5)}`
      : group.operator;

    item.innerHTML = `
      <span class="group-item-label">${operatorShort} - ${group.period}</span>
      <span class="group-item-count">${group.transactions.length}</span>
    `;

    item.addEventListener('click', () => {
      // Remove active from all items
      groupList.querySelectorAll('.group-item').forEach(i => i.classList.remove('active'));
      // Add active to clicked item
      item.classList.add('active');
      activeGroupKey = group.key;
      // Render this group's data
      renderGroupData(group);
    });

    groupList.appendChild(item);
  });

  if (groups.length > maxVisible) {
    const moreItem = document.createElement('div');
    moreItem.className = 'group-item';
    moreItem.style.pointerEvents = 'none';
    moreItem.style.opacity = '0.6';
    moreItem.innerHTML = `
      <span class="group-item-label">... and ${groups.length - maxVisible} more (refine your search)</span>
    `;
    groupList.appendChild(moreItem);
  }
}

function renderGroupData(group) {
  dataPreview.innerHTML = '';

  // Create a GSTR8 structure for this group
  const groupData = {
    gstin: group.operator,
    fp: group.period,
    tcs: group.transactions.map(t => {
      // Remove internal fields for display
      const cleanTransaction = { ...t };
      delete cleanTransaction._operatorGSTIN;
      delete cleanTransaction._filingPeriod;
      return cleanTransaction;
    })
  };

  const tree = createTreeNode(groupData, 'GSTR8');
  dataPreview.appendChild(tree);
}

function createTreeNode(obj, key, level = 0) {
  const node = document.createElement('div');
  node.className = 'tree-node';

  // Handle arrays
  if (Array.isArray(obj)) {
    const keySpan = document.createElement('span');
    keySpan.className = 'tree-key tree-expandable expanded';
    keySpan.textContent = `${key} [${obj.length} items]`;

    const children = document.createElement('div');
    children.className = 'tree-children expanded';

    obj.forEach((item, index) => {
      const childNode = createTreeNode(item, `[${index}]`, level + 1);
      children.appendChild(childNode);
    });

    keySpan.addEventListener('click', () => {
      keySpan.classList.toggle('expanded');
      children.classList.toggle('expanded');
    });

    node.appendChild(keySpan);
    node.appendChild(children);
  }
  // Handle objects
  else if (typeof obj === 'object' && obj !== null) {
    const keySpan = document.createElement('span');
    keySpan.className = 'tree-key tree-expandable expanded';
    keySpan.textContent = key;

    const children = document.createElement('div');
    children.className = 'tree-children expanded';

    Object.keys(obj).forEach(childKey => {
      const childNode = createTreeNode(obj[childKey], childKey, level + 1);
      children.appendChild(childNode);
    });

    keySpan.addEventListener('click', () => {
      keySpan.classList.toggle('expanded');
      children.classList.toggle('expanded');
    });

    node.appendChild(keySpan);
    node.appendChild(children);
  }
  // Handle primitive values
  else {
    const keySpan = document.createElement('span');
    keySpan.className = 'tree-key';
    keySpan.textContent = key + ':';

    const valueSpan = document.createElement('span');
    valueSpan.className = 'tree-value';
    valueSpan.textContent = obj !== null && obj !== undefined ? obj : 'null';

    node.appendChild(keySpan);
    node.appendChild(valueSpan);
  }

  return node;
}

function toggleAllNodes(expand) {
  const expandables = dataPreview.querySelectorAll('.tree-expandable');
  const children = dataPreview.querySelectorAll('.tree-children');

  expandables.forEach(el => {
    if (expand) {
      el.classList.add('expanded');
    } else {
      el.classList.remove('expanded');
    }
  });

  children.forEach(el => {
    if (expand) {
      el.classList.add('expanded');
    } else {
      el.classList.remove('expanded');
    }
  });
}

async function convertToJSON() {
  try {
    // Disable button and show loading state
    btnConvertToJSON.disabled = true;
    const originalText = btnConvertToJSON.textContent;
    btnConvertToJSON.textContent = 'Saving...';

    showStatus('Converting to JSON...', 'info');

    // Check if data has multiple operators (based on st + taperiod combination)
    const operatorGroups = {};

    if (currentData.tcs && Array.isArray(currentData.tcs)) {
      currentData.tcs.forEach(transaction => {
        // Use operator GSTIN and filing period from st/taperiod columns if available
        const operatorGSTIN = transaction._operatorGSTIN || currentData.gstin;
        const filingPeriod = transaction._filingPeriod || currentData.fp;

        // Create a unique key combining both st and taperiod
        const groupKey = `${operatorGSTIN}_${filingPeriod}`;

        if (operatorGSTIN && filingPeriod) {
          if (!operatorGroups[groupKey]) {
            operatorGroups[groupKey] = {
              gstin: operatorGSTIN,
              fp: filingPeriod,
              transactions: []
            };
          }

          // Remove internal fields before adding to output
          const cleanTransaction = { ...transaction };
          delete cleanTransaction._operatorGSTIN;
          delete cleanTransaction._filingPeriod;

          operatorGroups[groupKey].transactions.push(cleanTransaction);
        }
      });
    }

    const operators = Object.keys(operatorGroups);

    // If only one operator, save as single file
    if (operators.length === 1) {
      const result = await window.electronAPI.saveFileDialog('gstr8-data.json');

      if (!result.canceled) {
        const operatorData = operatorGroups[operators[0]];
        const outputData = {
          gstin: operatorData.gstin,
          fp: operatorData.fp,
          tcs: operatorData.transactions
        };

        const jsonString = JSON.stringify(outputData, null, 2);
        const buffer = new TextEncoder().encode(jsonString);

        const writeResult = await window.electronAPI.writeFile(result.filePath, Array.from(buffer));

        if (writeResult.success) {
          showStatus('JSON file saved successfully!', 'success');
          // Open file location
          await window.electronAPI.showItemInFolder(result.filePath);
        } else {
          throw new Error(writeResult.error);
        }
      }
    } else {
      // Multiple operators - create a zip file with separate JSON files
      showStatus(`Detected ${operators.length} operators. Creating zip file...`, 'info');

      // Get the state code map
      const stateCodeMap = await window.electronAPI.getStateCodeMap();

      // Ask user for zip file location (change extension to .zip)
      const result = await window.electronAPI.saveFileDialog('gstr8-data.zip');

      if (!result.canceled) {
        const zipFilePath = result.filePath.replace(/\.json$/, '.zip');
        const files = [];

        // Prepare all JSON files for the zip
        for (const groupKey of operators) {
          const operatorData = operatorGroups[groupKey];

          // Extract state code from operator GSTIN (first 2 digits)
          const stateCode = operatorData.gstin.substring(0, 2);
          const stateName = stateCodeMap[stateCode] || `State-${stateCode}`;

          const splitData = {
            gstin: operatorData.gstin,
            fp: operatorData.fp,
            tcs: operatorData.transactions
          };

          const jsonString = JSON.stringify(splitData, null, 2);

          // Include filing period in filename for uniqueness
          const fileName = `gstr8-${stateCode}-${stateName.replace(/\s+/g, '-')}-${operatorData.fp}.json`;

          files.push({
            fileName: fileName,
            content: jsonString
          });
        }

        // Create zip file with all JSON files
        const zipResult = await window.electronAPI.createZipFile(zipFilePath, files);

        if (zipResult.success) {
          showStatus(`Successfully created zip file with ${files.length} JSON files`, 'success');

          // Open folder containing the zip file
          await window.electronAPI.showItemInFolder(zipResult.filePath);
        } else {
          throw new Error(`Failed to create zip file: ${zipResult.error}`);
        }
      }
    }
  } catch (error) {
    showStatus(`Error converting to JSON: ${error.message}`, 'error');
  } finally {
    // Restore button state
    btnConvertToJSON.disabled = false;
    btnConvertToJSON.textContent = 'Save as JSON';
  }
}

async function convertToExcel() {
  try {
    // Disable button and show loading state
    btnConvertToExcel.disabled = true;
    const originalText = btnConvertToExcel.textContent;
    btnConvertToExcel.textContent = 'Saving...';

    showStatus('Converting to Excel...', 'info');

    const result = await window.electronAPI.saveFileDialog('gstr8-data.xlsx');

    if (!result.canceled) {
      const convertResult = await window.electronAPI.convertJSONToExcel(currentData);

      if (!convertResult.success) {
        throw new Error(convertResult.error);
      }

      const writeResult = await window.electronAPI.writeFile(result.filePath, convertResult.data);

      if (writeResult.success) {
        showStatus('Excel file saved successfully!', 'success');
        // Open file location
        await window.electronAPI.showItemInFolder(result.filePath);
      } else {
        throw new Error(writeResult.error);
      }
    }
  } catch (error) {
    showStatus(`Error converting to Excel: ${error.message}`, 'error');
  } finally {
    // Restore button state
    btnConvertToExcel.disabled = false;
    btnConvertToExcel.textContent = 'Save as Excel';
  }
}

async function downloadTemplate() {
  try {
    // Disable button and show loading state
    btnDownloadTemplate.disabled = true;
    const originalText = btnDownloadTemplate.textContent;
    btnDownloadTemplate.textContent = 'Downloading...';

    showStatus('Generating template...', 'info');

    const result = await window.electronAPI.saveFileDialog('gstr8-template.xlsx');

    if (!result.canceled) {
      const templateResult = await window.electronAPI.getTemplate();

      if (templateResult.success) {
        const writeResult = await window.electronAPI.writeFile(
          result.filePath,
          templateResult.data
        );

        if (writeResult.success) {
          showStatus('Template downloaded successfully!', 'success');
          // Open file location
          await window.electronAPI.showItemInFolder(result.filePath);
        } else {
          throw new Error(writeResult.error);
        }
      } else {
        throw new Error(templateResult.error);
      }
    }
  } catch (error) {
    showStatus(`Error downloading template: ${error.message}`, 'error');
  } finally {
    // Restore button state
    btnDownloadTemplate.disabled = false;
    btnDownloadTemplate.textContent = 'Download Template';
  }
}

function showStatus(message, type = 'info') {
  statusText.textContent = message;

  statusText.style.color =
    type === 'success' ? '#38a169' :
    type === 'error' ? '#e53e3e' :
    type === 'info' ? '#3182ce' : '#4a5568';
}

function showErrorModal(title, message, details = '', showDownloadButton = false) {
  errorModalTitle.textContent = title;
  errorModalMessage.textContent = message;

  if (details) {
    errorModalDetails.textContent = details;
    errorModalDetails.classList.remove('hidden');
  } else {
    errorModalDetails.textContent = '';
    errorModalDetails.classList.add('hidden');
  }

  if (showDownloadButton) {
    btnDownloadTemplateModal.classList.remove('hidden');
  } else {
    btnDownloadTemplateModal.classList.add('hidden');
  }

  errorModal.classList.remove('hidden');
}

function closeErrorModal() {
  errorModal.classList.add('hidden');
}

document.addEventListener('DOMContentLoaded', () => {
  initializeEventListeners();
  showStatus('Ready - Load a file to get started');
});
