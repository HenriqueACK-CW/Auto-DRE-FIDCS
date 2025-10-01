
/**
 * Simple attachment copier: each qualifying Excel attachment becomes
 * its own tab in the active spreadsheet.
 */

const SIMPLE_COPY_CONFIG = {
  DEFAULT_LOOKBACK_DAYS: 4,
  MAX_THREADS: 500,
  SOURCE_LABEL: 'antecipation',
  NAVIGATION_SHEET: 'File Navigation',
  MANUAL_SHEET: 'Manual Consolidation',
};

const SENDERS = {
  BTG: 'funding.reports@cloudwalk.io',
  GENIAL: 'custodia.fidc@genial.com.vc',
};

const EXCEL_REGEX = /\.(xlsx|xlsm|xls)$/i;
const PDF_REGEX = /\.pdf$/i;

const NAV_RUN_BUTTON_CELL = 'B3';
const NAV_RUN_BUTTON_LABEL = 'Run Simple Copy';

let TOAST_ENABLED = false;

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Simple Copy')
    .addItem('Add Files Custom', 'addFilesCustom')
    .addItem('Clean', 'clearGeneratedTabs')
    .addItem('Update Nativagtion', 'updateNavigation')
    .addToUi();
}

function copyAllFiles(options = {}) {
  TOAST_ENABLED = true;
  const { targetDateIso, fundCode, typeCode, runGenialOnly } = options;
  const adminLabel = runGenialOnly ? 'genial-only' : 'all';
  log_('=== SIMPLE COPY START ===');
  log_(`Filters -> date: ${targetDateIso || 'auto'}, fund: ${fundCode || 'all'}, type: ${typeCode || 'all'}, admin: ${adminLabel}`);

  const master = SpreadsheetApp.getActiveSpreadsheet();
  ensureManualSheet_(master);

  let result = { messages: 0, files: 0 };
  let hadError = false;

  try {
    const threads = fetchCandidateThreads_(options);
    result = processThreads_(threads, master, options);
    log_(`Processed ${result.messages} messages, copied ${result.files} files`);
  } catch (error) {
    hadError = true;
    logError_('copyAllFiles', error);
    throw error;
  } finally {
    try {
      updateNavigation();
    } catch (navError) {
      logError_('updateNavigation', navError);
    }

    if (hadError) {
      log_('=== SIMPLE COPY ENDED WITH ERRORS ===');
    } else {
      log_('=== SIMPLE COPY COMPLETE ===');
      
      // Automatically run BTG Extrato filter after copying files
      try {
        log_('Running BTG Extrato filter...');
        filterBtgExtratoFiles();
        log_('BTG Extrato filter completed successfully');
      } catch (btgError) {
        logError_('BTG Extrato filter failed', btgError);
        // Don't fail the entire operation if BTG filter fails
      }
      
      try {
        const active = SpreadsheetApp.getActive();
        if (active) {
          active.toast(`Simple Copy finished: ${result.files} file(s) from ${result.messages} message(s). BTG Extrato filter applied.`, 'Simple Copy', 5);
        }
      } catch (toastErr) {
        // Ignore toast errors
      }
    }
    TOAST_ENABLED = false;
  }
}

function addFilesCustom() {
  const ui = SpreadsheetApp.getUi();

  const dateResponse = ui.prompt(
    'Add Files - Date',
    'Enter report date (YYYY-MM-DD) or number of days to look back (e.g., 7 for last 7 days). Leave blank to use default lookback window.',
    ui.ButtonSet.OK_CANCEL
  );
  if (dateResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const dateInput = (dateResponse.getResponseText() || '').trim();
  let targetDateIso = null;
  let customLookbackDays = null;
  
  if (dateInput) {
    // Check if it's a valid date format (YYYY-MM-DD)
    if (/^\d{4}-\d{2}-\d{2}$/.test(dateInput)) {
      targetDateIso = dateInput;
    }
    // Check if it's a number (lookback days)
    else if (/^\d+$/.test(dateInput)) {
      const days = parseInt(dateInput);
      if (days > 0 && days <= 365) {
        customLookbackDays = days;
      } else {
        ui.alert('Invalid lookback days', 'Please enter a number between 1 and 365 days.', ui.ButtonSet.OK);
        return;
      }
    } else {
      ui.alert('Invalid input', 'Please use YYYY-MM-DD format, a number of days (1-365), or leave blank.', ui.ButtonSet.OK);
      return;
    }
  }

  const fundResponse = ui.prompt(
    'Add Files - Fund',
    'Enter fund code (AK, B1, B2, B3, B4, KA, PI, AI). Use B1-B4 for Big Picture classes I-IV. Leave blank to include all funds.',
    ui.ButtonSet.OK_CANCEL
  );
  if (fundResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const fundInput = (fundResponse.getResponseText() || '').trim().toUpperCase();
  const allowedFunds = ['AK', 'B1', 'B2', 'B3', 'B4', 'KA', 'PI', 'AI', ''];
  if (!allowedFunds.includes(fundInput)) {
    ui.alert('Invalid fund', 'Valid options: AK, B1, B2, B3, B4, KA, PI, AI, or leave blank.', ui.ButtonSet.OK);
    return;
  }

  const typeResponse = ui.prompt(
    'Add Files - File Type',
    'Enter file type code (C, S, E, ES). Leave blank to include all file types.',
    ui.ButtonSet.OK_CANCEL
  );
  if (typeResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const typeInput = (typeResponse.getResponseText() || '').trim().toUpperCase();
  const allowedTypes = ['C', 'S', 'E', 'ES', ''];
  if (!allowedTypes.includes(typeInput)) {
    ui.alert('Invalid file type', 'Valid options: C, S, E, ES, or leave blank.', ui.ButtonSet.OK);
    return;
  }

  const runGenialOnly = false;

  const options = {};
  if (targetDateIso) options.targetDateIso = targetDateIso;
  if (customLookbackDays) options.customLookbackDays = customLookbackDays;
  if (fundInput) options.fundCode = fundInput;
  if (typeInput) options.typeCode = typeInput;
  if (runGenialOnly) options.runGenialOnly = true;

  copyAllFiles(options);
}

function fetchCandidateThreads_(options = {}) {
  const { targetDateIso, customLookbackDays } = options;
  const queryParts = [
    `label:${SIMPLE_COPY_CONFIG.SOURCE_LABEL}`,
    '-in:inbox',
    '-is:unread',
  ];

  if (targetDateIso) {
    const display = formatDisplayDate_(targetDateIso, '/');
    const displayDash = formatDisplayDate_(targetDateIso, '-');
    queryParts.push(`subject:"${display}" OR subject:"${displayDash}"`);
  } else {
    const lookbackDays = customLookbackDays || SIMPLE_COPY_CONFIG.DEFAULT_LOOKBACK_DAYS;
    queryParts.push(`newer_than:${lookbackDays}d`);
  }

  const query = queryParts.join(' ');
  log_(`Searching Gmail with query: ${query}`);
  return GmailApp.search(query, 0, Math.min(SIMPLE_COPY_CONFIG.MAX_THREADS, 500));
}

function processThreads_(threads, master, options = {}) {
  const { targetDateIso, fundCode: fundFilter, typeCode: typeFilter, fundCodes: multiFundFilters, runGenialOnly } = options;

  const requestedFunds = Array.isArray(multiFundFilters)
    ? multiFundFilters.map(code => (code || '').toUpperCase()).filter(Boolean)
    : [];
  if (fundFilter) {
    requestedFunds.push(fundFilter.toUpperCase());
  }
  const filterSet = requestedFunds.length ? new Set(requestedFunds) : null;
  const bigPictureCodes = ['B1', 'B2', 'B3', 'B4'];

  let messageCount = 0;
  let fileCount = 0;

  threads.forEach(thread => {
    thread.getMessages().forEach(message => {
      const meta = classifyMessage_(message);
      if (!meta) return;
      if (runGenialOnly && meta.type !== 'GENIAL') return;

      const subjectDate = extractIsoDate_(meta.subject);
      if (targetDateIso && subjectDate !== targetDateIso) return;

      const subjectFundCode = mapFundToCode_(meta.subject);
      const subjectFundCandidates = subjectFundCode === 'BP' ? bigPictureCodes : [subjectFundCode];
      if (filterSet && !subjectFundCandidates.some(code => filterSet.has(code))) return;

      const attachments = message.getAttachments({ includeInlineImages: false });
      const pdfSet = meta.type === 'GENIAL' ? buildPdfSet_(attachments) : null;

      attachments.forEach(att => {
        if (!EXCEL_REGEX.test(att.getName())) return;
        if (meta.type === 'GENIAL' && !hasMatchingPdf_(att, pdfSet)) return;

        const attachmentTypeCode = mapFileToType_(meta, message, att.getName());
        if (typeFilter && attachmentTypeCode !== typeFilter) return;

        try {
          const tabName = buildTabName_(meta, subjectDate, att.getName(), subjectFundCode, attachmentTypeCode);
          if (copyAttachmentToSheet_(att, tabName, master)) {
            fileCount++;
          }
        } catch (err) {
          logError_('Attachment copy failed', err);
        }
      });

      messageCount++;
    });
  });

  return { messages: messageCount, files: fileCount };
}


function classifyMessage_(message) {
  const subject = (message.getSubject() || '').trim();
  const sender = (message.getFrom() || '').toLowerCase();
  const subjectLower = subject.toLowerCase();
  const subjectUpper = subject.toUpperCase();

  if (sender.includes('genial') || subjectLower.includes('genial')) {
    return { type: 'GENIAL', subject };
  }

  const btgPrefixes = [
    'CLOUDWALK PI FIDC',
    'FIDC CLOUDWALK AI',
  ];

  if (btgPrefixes.some(prefix => subjectUpper.startsWith(prefix))) {
    return { type: 'BTG', subject };
  }

  return null;
}


function buildTabName_(meta, subjectDate, fileName, fundCodeOverride, typeCodeOverride) {
  const fundCode = fundCodeOverride || mapFundToCode_(meta.subject);
  const typeCode = typeCodeOverride || mapFileToType_(meta, { getSubject: () => meta.subject || '' }, fileName);
  const datePart = buildDateCode_(subjectDate);
  const sourceCode = meta.type === 'BTG' ? 'B' : 'G';
  return sanitizeSheetName_(sourceCode + '_' + fundCode + '_' + typeCode + '_' + datePart);
}

function copyAttachmentToSheet_(attachment, tabName, master) {
  const tempFile = DriveApp.createFile(attachment.copyBlob());
  const converted = convertToSheet_(tempFile);

  try {
    const tempSpreadsheet = SpreadsheetApp.openById(converted.getId());
    const sourceSheet = tempSpreadsheet.getSheets()[0];
    return replaceSheet_(master, sourceSheet, tabName);
  } finally {
    cleanupFile_(tempFile);
    cleanupFile_(converted);
  }
}

function convertToSheet_(file) {
  const resource = {
    name: file.getName(),
    mimeType: MimeType.GOOGLE_SHEETS,
  };

  const blob = file.getBlob();
  const parentId = DriveApp.getRootFolder().getId();

  if (Drive.Files && typeof Drive.Files.create === 'function') {
    const response = Drive.Files.create({
      name: resource.name,
      mimeType: resource.mimeType,
      parents: [parentId],
    }, blob, { fields: 'id', supportsAllDrives: true, supportsTeamDrives: true });
    return DriveApp.getFileById(response.id);
  }

  if (Drive.Files && typeof Drive.Files.insert === 'function') {
    const response = Drive.Files.insert({
      title: resource.name,
      mimeType: resource.mimeType,
      parents: [{ id: parentId }],
    }, blob, { convert: true, ocr: false, fields: 'id' });
    return DriveApp.getFileById(response.id);
  }

  throw new Error('Drive advanced service unavailable. Enable Drive API.');
}

function replaceSheet_(master, sourceSheet, tabName) {
  if (tabName === SIMPLE_COPY_CONFIG.MANUAL_SHEET) {
    throw new Error('Tab name is reserved for manual consolidation.');
  }

  const existing = master.getSheetByName(tabName);
  if (existing) {
    log_(`Skipping ${tabName} (already exists)`);
    return false;
  }

  const copied = sourceSheet.copyTo(master);
  master.setActiveSheet(copied);
  copied.setName(tabName);

  const tabParts = tabName.split('_');
  const adminToken = (tabParts[0] || '').toUpperCase();
  const typeToken = (tabParts[2] || '').toUpperCase();
  
  // Determine column width based on admin and type
  let preferredWidth;
  let wrapStrategy = SpreadsheetApp.WrapStrategy.WRAP;
  
  if (adminToken === 'B') { // BTG
    switch (typeToken) {
      case 'E': // Extrato
        preferredWidth = 100;
        break;
      case 'ES': // Extrato Subordinada
        preferredWidth = 150;
        break;
      case 'S': // Subordinada
      case 'C': // Classe
        preferredWidth = 110;
        break;
      default:
        preferredWidth = 10;
    }
  } else if (adminToken === 'G') { // Genial
    switch (typeToken) {
      case 'E': // Extrato
      case 'ES': // Extrato Subordinada
        preferredWidth = 63;
        wrapStrategy = SpreadsheetApp.WrapStrategy.WRAP;
        break;
      case 'S': // Subordinada
        preferredWidth = 110; // Same as BTG S
        wrapStrategy = SpreadsheetApp.WrapStrategy.OVERFLOW;
        break;
      case 'C': // Classe
        preferredWidth = 15;
        wrapStrategy = SpreadsheetApp.WrapStrategy.OVERFLOW;
        break;
      default:
        preferredWidth = 10;
    }
  } else {
    // Default fallback
    preferredWidth = typeToken === 'E' || typeToken === 'ES' ? 30 : 10;
  }

  try {
    const range = copied.getRange(1, 1, copied.getMaxRows(), copied.getMaxColumns());
    range.breakApart();
    copied.showColumns(1, copied.getMaxColumns());
    copied.setColumnWidths(1, copied.getMaxColumns(), preferredWidth);
    range.setNumberFormat('@');
    range.setWrapStrategy(wrapStrategy);
  } catch (mergeErr) {
    logError_(`Unmerge ${tabName}`, mergeErr);
  }

  master.moveActiveSheet(master.getSheets().length);
  return true;
}


function cleanupFile_(file) {
  if (!file) return;
  try {
    file.setTrashed(true);
  } catch (err) {
    logError_('cleanupFile_', err);
  }
}

function clearGeneratedTabs() {
  const master = SpreadsheetApp.getActiveSpreadsheet();
  const protectedNames = new Set([
    SIMPLE_COPY_CONFIG.NAVIGATION_SHEET,
    SIMPLE_COPY_CONFIG.MANUAL_SHEET,
  ]);

  master.getSheets().forEach(sheet => {
    if (!protectedNames.has(sheet.getName())) {
      master.deleteSheet(sheet);
    }
  });

  ensureManualSheet_(master);
  updateNavigation();
}

function ensureManualSheet_(master) {
  if (!master.getSheetByName(SIMPLE_COPY_CONFIG.MANUAL_SHEET)) {
    master.insertSheet(SIMPLE_COPY_CONFIG.MANUAL_SHEET);
  }
}
function ensureNavigationSheet_(master) {
  let nav = master.getSheetByName(SIMPLE_COPY_CONFIG.NAVIGATION_SHEET);
  if (nav) {
    return nav;
  }

  nav = master.insertSheet(SIMPLE_COPY_CONFIG.NAVIGATION_SHEET, 0);
  const buttonCell = nav.getRange(NAV_RUN_BUTTON_CELL);
  buttonCell.insertCheckboxes();
  buttonCell.setValue(false);
  buttonCell.setNote('Check to run Simple Copy with default filters.');
  return nav;
}


function updateNavigation() {
  const master = SpreadsheetApp.getActiveSpreadsheet();
  ensureManualSheet_(master);

  const nav = ensureNavigationSheet_(master);

  const totalRows = nav.getMaxRows();
  if (totalRows > 0) {
    const columnRange = nav.getRange(1, 1, totalRows, 1);
    columnRange.clearContent();
    columnRange.setNumberFormat('@');
    columnRange.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  }

  nav.getRange(1, 1).setValue('FILE PROCESSING SUMMARY')
    .setFontSize(16)
    .setFontWeight('bold')
    .setBackground('#4285f4')
    .setFontColor('#ffffff');

  nav.getRange(2, 1).setValue('');
  nav.getRange(3, 1).setValue(NAV_RUN_BUTTON_LABEL).setFontWeight('bold');
  nav.getRange(4, 1).setValue('');

  const instructions = [
    'Each Excel attachment (Genial emails require a matching PDF) becomes its own tab.',
    'Tabs follow the ADMIN_FUND_TYPE_DATE naming pattern (Big Picture classes appear as B1-B4).',
    'Use "Add Files Custom" to filter by report date, fund, or file type.',
    'The Manual Consolidation tab is reserved for custom analysis.',
  ];

  let row = 5;
  nav.getRange(row++, 1).setValue('INSTRUCTIONS:').setFontWeight('bold');
  instructions.forEach(line => nav.getRange(row++, 1).setValue(line));
  nav.getRange(row++, 1).setValue('');

  nav.getRange(row++, 1).setValue('Available tabs:').setFontWeight('bold');

  const sheetInfos = master.getSheets()
    .filter(sheet => {
      const name = sheet.getName();
      return name !== SIMPLE_COPY_CONFIG.NAVIGATION_SHEET && name !== SIMPLE_COPY_CONFIG.MANUAL_SHEET;
    })
    .map(sheet => {
      const name = sheet.getName();
      const match = name.match(/^([GB])_([^_]+)_([^_]+)_([0-9]{4})$/);
      let sortDate = -Infinity;
      let sortFund = name;
      if (match) {
        const dd = match[4].slice(0, 2);
        const mm = match[4].slice(2, 4);
        sortDate = parseInt(mm + dd, 10);
        sortFund = match[2];
      }
      return { sheet, name, sortDate, sortFund };
    });

  sheetInfos.sort((a, b) => {
    if (b.sortDate !== a.sortDate) return b.sortDate - a.sortDate;
    const fundCompare = a.sortFund.localeCompare(b.sortFund);
    if (fundCompare !== 0) return fundCompare;
    return a.name.localeCompare(b.name);
  });

  sheetInfos.forEach(info => {
    const name = info.name.replace('"', '""');
    const formula = '=HYPERLINK("#gid=' + info.sheet.getSheetId() + '", "' + name + '")';
    nav.getRange(row++, 1).setFormula(formula);
  });

  nav.autoResizeColumns(1, 1);
}


function buildPdfSet_(attachments) {
  const set = new Set();
  attachments.forEach(att => {
    const name = att.getName();
    if (PDF_REGEX.test(name)) {
      set.add(name.replace(PDF_REGEX, '').toLowerCase());
    }
  });
  return set;
}

function hasMatchingPdf_(attachment, pdfSet) {
  if (!pdfSet) return true;
  const base = attachment.getName().replace(EXCEL_REGEX, '').toLowerCase();
  return pdfSet.has(base);
}

function sanitizeSheetName_(name) {
  const cleaned = name.replace(/[\/?*\[\]:]/g, ' ').replace(/\s+/g, ' ').trim();
  return cleaned.substring(0, 95) || 'Imported Data';
}

function buildDateCode_(isoDate) {
  const target = isoDate || formatDate_(new Date());
  if (!target || target.length < 10) return '0000';
  const day = target.slice(8, 10);
  const month = target.slice(5, 7);
  return day + month;
}

function mapFundToCode_(subject) {
  const text = (subject || '').toUpperCase();

  if (/AKIRA/.test(text)) return 'AK';

  const romanToCode = { I: 'B1', II: 'B2', III: 'B3', IV: 'B4' };
  const digitToCode = { '1': 'B1', '2': 'B2', '3': 'B3', '4': 'B4' };

  // Check for IV first (before I), then other patterns
  const beforeMatch = text.match(/(IV|I{1,3}|[1-4])\s*[- ]*\s*BIG\s+PICTURE/);
  const afterMatch = text.match(/BIG\s+PICTURE\s*[- ]*\s*(IV|I{1,3}|[1-4])/);
  const key = beforeMatch ? beforeMatch[1] : afterMatch ? afterMatch[1] : null;

  if (key) {
    if (romanToCode[key]) return romanToCode[key];
    if (digitToCode[key]) return digitToCode[key];
  }

  if (/KICK\s*ASS/.test(text)) return 'KA';
  if (/\bPI\b/.test(text)) return 'PI';
  if (/\bAI\b/.test(text)) return 'AI';
  return 'XX';
}


function mapFileToType_(classification, message, fileName) {
  const sourceType = (classification && classification.type) || classification || '';
  const subject = ((message && typeof message.getSubject === 'function') ? message.getSubject() : (classification && classification.subject) || '').toUpperCase();
  const nameUpper = (fileName || '').toUpperCase();
  const nameLower = nameUpper.toLowerCase();
  const isExtrato = nameLower.includes('extrato');
  const hasCarteira = nameUpper.includes('CARTEIRA');
  const hasSubJunior = nameUpper.includes('SUB JR');
  const isSubFile = nameLower.includes('sub') || nameLower.includes('jun') || nameLower.includes('jr');
  const isSubEmail = subject.includes('SUBCLASSE') || subject.includes('SUBORDINADA');

  if (sourceType === 'BTG') {
    if (isExtrato) {
      return hasSubJunior || isSubFile ? 'ES' : 'E';
    }
    if (hasCarteira) {
      return hasSubJunior || isSubFile ? 'S' : 'C';
    }
    if (hasSubJunior || isSubFile) {
      return 'S';
    }
    return 'C';
  }

  if (isExtrato) {
    if (sourceType === 'GENIAL') return isSubEmail ? 'ES' : 'E';
    if (sourceType === 'BTG' && isSubFile) return 'ES';
    return 'E';
  }

  if (sourceType === 'GENIAL') {
    return isSubEmail ? 'S' : 'C';
  }

  if (isSubFile) return 'S';
  return 'C';
}

function extractIsoDate_(text) {
  const match = text.match(/(\d{2})[\/-](\d{2})[\/-](\d{4})/);
  if (!match) return '';
  const day = match[1];
  const month = match[2];
  const year = match[3];
  return year + '-' + month + '-' + day;
}

function formatDate_(dateObj) {
  const y = dateObj.getFullYear();
  const m = ('0' + (dateObj.getMonth() + 1)).slice(-2);
  const d = ('0' + dateObj.getDate()).slice(-2);
  return y + '-' + m + '-' + d;
}

function formatDisplayDate_(isoDate, separator) {
  const [y, m, d] = isoDate.split('-');
  return [d, m, y].join(separator);
}

function cleanupOrphanedTemps_() {
  const files = DriveApp.searchFiles("title contains 'temp_sheet_' or title contains 'temp_'");
  let count = 0;
  while (files.hasNext()) {
    const file = files.next();
    try {
      file.setTrashed(true);
      count++;
    } catch (err) {
      logError_('cleanupOrphanedTemps_', err);
    }
  }
  log_(`Temp cleanup complete. Deleted ${count} files.`);
}

function log_(msg) {
  console.log('[' + new Date().toISOString() + '] ' + msg);

  if (TOAST_ENABLED) {
    try {
      const active = SpreadsheetApp.getActive();
      if (active) {
        active.toast(msg, 'Simple Copy', 5);
      }
    } catch (toastErr) {
      // Ignore toast errors
    }
  }
}

function logError_(context, err) {
  console.error('[' + new Date().toISOString() + '] ERROR in ' + context + ':', err);
}

function onEdit(e) {
  try {
    handleRunButtonEdit_(e);
  } catch (error) {
    logError_('onEdit', error);
  }
}

function handleRunButtonEdit_(e) {
  if (!e || !e.range || e.value !== 'TRUE') return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== SIMPLE_COPY_CONFIG.SHEET_NAVIGATION) return;
  if (e.range.getA1Notation() !== NAV_RUN_BUTTON_CELL) return;

  e.range.setValue(false);
  SpreadsheetApp.flush();
  copyAllFiles({});
}

/**
 * Convert Financeiro column (E) to numbers for all BTG _E sheets
 */
function convertFinanceiroToNumbers() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = spreadsheet.getSheets();
  
  // Find all BTG _E sheets
  const btgESheets = sheets.filter(sheet => {
    const sheetName = sheet.getName();
    return sheetName.includes('B') && sheetName.includes('_E_');
  });
  
  log_(`Found ${btgESheets.length} BTG _E sheets: ${btgESheets.map(s => s.getName()).join(', ')}`);
  
  btgESheets.forEach(sheet => {
    try {
      log_(`Processing sheet: ${sheet.getName()}`);
      
      // Get the data range for column E starting from row 3
      const lastRow = sheet.getLastRow();
      if (lastRow < 3) {
        log_(`Sheet ${sheet.getName()} has no data rows, skipping`);
        return;
      }
      
      log_(`Found ${lastRow - 2} rows in column E for ${sheet.getName()}`);
      
      // Use column G (7) for numeric conversion
      const targetCol = 7; // Column G
      
      // Add header (will override existing content)
      sheet.getRange(2, targetCol).setValue('Financeiro_Numeric');
      
      // Limit to maximum rows to avoid range issues
      const maxRows = Math.min(lastRow, sheet.getMaxRows());
      const actualDataRows = maxRows - 2; // Subtract header rows
      
      log_(`Processing ${actualDataRows} rows (limited to sheet max: ${maxRows})`);
      
      // Create simple ABS formulas for each row starting from row 3
      const formulas = [];
      for (let row = 3; row <= maxRows; row++) {
        // Simple ABS formula
        const formula = `=ABS(E${row})`;
        formulas.push([formula]);
      }
      
      // Write all formulas at once (will override existing content)
      if (formulas.length > 0) {
        const formulaRange = sheet.getRange(3, targetCol, formulas.length, 1);
        formulaRange.setValues(formulas);
      }
      
      log_(`Created numeric column G for ${sheet.getName()}`);
      
    } catch (error) {
      logError_(`Error processing sheet ${sheet.getName()}`, error);
    }
  });
  
  log_('Financeiro column conversion completed!');
}

/**
 * Filter BTG Extrato files to show only rows matching the tab's date
 */
function filterBtgExtratoFiles() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  let processedCount = 0;
  
  log_('=== FILTERING BTG EXTRATO FILES ===');
  
  sheets.forEach(sheet => {
    const sheetName = sheet.getName();
    
    // Check if it's a BTG Extrato file (B_*_E_*)
    if (sheetName.startsWith('B_') && sheetName.includes('_E_')) {
      try {
        // Get the date from tab name (last 4 digits DDMM)
        const tabDate = sheetName.slice(-4);
        const day = parseInt(tabDate.slice(0, 2));
        const month = parseInt(tabDate.slice(2, 4));
        
        // Convert to M/D format
        const targetDate = `${month}/${day}`;
        
        log_(`Processing ${sheetName}: looking for date ${targetDate}`);
        
        // Find Data column dynamically
        const headerRow = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0];
        let dataColumnIndex = -1;
        
        for (let i = 0; i < headerRow.length; i++) {
          if (headerRow[i] && headerRow[i].toString().toLowerCase().includes('data')) {
            dataColumnIndex = i + 1; // +1 because getRange is 1-indexed
            break;
          }
        }
        
        if (dataColumnIndex === -1) {
          log_(`No Data column found in ${sheetName}, skipping`);
        } else {
        
        log_(`Found Data column at index ${dataColumnIndex} in ${sheetName}`);
        
        // Get data from the Data column
        const dataRange = sheet.getRange(3, dataColumnIndex, sheet.getLastRow() - 2, 1);
        const dataValues = dataRange.getValues();
        
        // Count matching rows
        let matchingRows = 0;
        dataValues.forEach((row, index) => {
          const cellValue = row[0];
          if (cellValue && typeof cellValue === 'string') {
            // Remove year part (e.g., "9/1/2025" -> "9/1")
            const datePart = cellValue.replace(/\/\d{4}$/, '');
            if (datePart === targetDate) {
              matchingRows++;
            }
          }
        });
        
        log_(`Found ${matchingRows} matching rows for date ${targetDate} in ${sheetName}`);
        
        // Delete rows where Data column doesn't contain the target date
        // Start from the bottom to avoid index shifting issues
        for (let row = sheet.getLastRow(); row >= 3; row--) {
          const cellValue = sheet.getRange(row, dataColumnIndex).getValue();
          if (cellValue && typeof cellValue === 'string') {
            const datePart = cellValue.replace(/\/\d{4}$/, '');
            if (datePart !== targetDate) {
              sheet.deleteRow(row);
            }
          } else if (cellValue === '' || cellValue === null) {
            // Delete empty rows too
            sheet.deleteRow(row);
          }
        }
        
          log_(`Deleted non-matching rows from ${sheetName}: kept only rows with date ${targetDate}`);
          processedCount++;
        }
        
      } catch (error) {
        logError_(`Error filtering ${sheetName}`, error);
      }
    }
  });
  
  log_(`=== FILTERING COMPLETE: Processed ${processedCount} BTG Extrato files ===`);
  
  // Convert Financeiro columns to numbers for all BTG _E sheets
  if (processedCount > 0) {
    log_('=== CONVERTING FINANCEIRO COLUMNS TO NUMBERS ===');
    try {
      convertFinanceiroToNumbers();
      log_('=== FINANCEIRO CONVERSION COMPLETE ===');
    } catch (conversionError) {
      logError_('convertFinanceiroToNumbers', conversionError);
    }
  }
  
  // Show completion message
  try {
    SpreadsheetApp.getActive().toast(`Filtered ${processedCount} BTG Extrato files and converted Financeiro columns`, 'Filter Complete', 3);
  } catch (toastErr) {
    // Ignore toast errors
  }
}









