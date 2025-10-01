/**
 * Helper Functions for FIDC Email Processing
 * Contains all utility and helper functions
 */

// ================= SPREADSHEET HELPERS =================
/**
 * Get or create the master spreadsheet
 */
function getOrCreateMasterSpreadsheet() {
  // First try to use configured ID
  if (MAIN_CONFIG.MASTER_SPREADSHEET_ID) {
    try {
      return SpreadsheetApp.openById(MAIN_CONFIG.MASTER_SPREADSHEET_ID);
    } catch (e) {
      log_('Could not open configured spreadsheet, creating new one');
    }
  }
  
  // Try to use active spreadsheet
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) {
      // Update config with this ID
      MAIN_CONFIG.MASTER_SPREADSHEET_ID = active.getId();
      return active;
    }
  } catch (e) {
    // No active spreadsheet
  }
  
  // Create new spreadsheet
  const ss = SpreadsheetApp.create('FIDC Email Processing Data');
  MAIN_CONFIG.MASTER_SPREADSHEET_ID = ss.getId();
  log_('Created new spreadsheet with ID:', ss.getId());
  return ss;
}

/**
 * Ensure a sheet exists with proper headers
 */
function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    log_(`Created new sheet: ${name}`);
  }
  
  // Check if headers exist
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
    log_(`Added headers to sheet: ${name}`);
  }
  
  return sheet;
}

/**
 * Get existing "Fonte" values to avoid duplicates
 */
function getExistingFonteSet_(sheet, fonteColIndex) {
  const set = new Set();
  const lastRow = sheet.getLastRow();
  
  if (lastRow < 2) return set;
  
  const values = sheet.getRange(2, fonteColIndex, lastRow - 1, 1).getValues();
  for (const [value] of values) {
    const str = String(value || '').trim();
    if (str) set.add(str);
  }
  
  log_(`Loaded ${set.size} existing fonte values from ${sheet.getName()}`);
  return set;
}

/**
 * Append rows to sheet with proper formatting
 */
function appendRowsToSheet_(sheet, rows) {
  if (!rows || rows.length === 0) return;
  
  const startRow = sheet.getLastRow() + 1;
  const numCols = rows[0].length;
  
  // Write data
  sheet.getRange(startRow, 1, rows.length, numCols).setValues(rows);
  
  // Format as strings to preserve values
  sheet.getRange(startRow, 1, rows.length, numCols).setNumberFormat('@');
  
  // Sort by first column (date) ascending
  sortByColAsc_(sheet, 1);
  
  log_(`Appended ${rows.length} rows to ${sheet.getName()}`);
}

/**
 * Sort sheet by column ascending
 */
function sortByColAsc_(sheet, columnIndex) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  if (lastRow <= 1 || columnIndex > lastCol) return;
  
  // Sort everything except header row
  sheet.getRange(2, 1, lastRow - 1, lastCol).sort([{
    column: columnIndex,
    ascending: true
  }]);
}

/**
 * Update CLASSE sheet with ajuste value from EXTRATO
 */
function updateClasseAjuste_(ss, fund, reportDateISO, ajusteStr, fonteSrc, administrator) {
  if (!ajusteStr) return;
  
  const sheetName = administrator === 'BTG' ? MAIN_CONFIG.SHEET_BTG_CLASS : MAIN_CONFIG.SHEET_GENIAL_CLASS;
  const sheet = ensureSheet_(ss, sheetName, [
    'Subject Date', 'Report Date', 'Fund', 'Fundo DI Bruto', 'Direito Creditório', 
    'Total Liquidação', 'Ajuste', 'Fees Detectados', 'Fonte', 'Processed At'
  ]);
  
  const lastRow = sheet.getLastRow();
  
  // Look for existing row with same date and fund
  for (let r = 2; r <= lastRow; r++) {
    const dateCell = String(sheet.getRange(r, 2).getDisplayValue() || '').trim();
    const fundCell = String(sheet.getRange(r, 3).getDisplayValue() || '').trim();
    
    if (dateCell === reportDateISO && fundCell === fund) {
      sheet.getRange(r, 7).setValue(ajusteStr); // Update Ajuste column
      log_(`${administrator} updated Ajuste for ${fund} on ${reportDateISO}`);
      return;
    }
  }
  
  // If not found, create new row
  const row = [
    reportDateISO,
    reportDateISO,
    fund,
    '',
    '',
    '',
    ajusteStr,
    '',
    fonteSrc,
    new Date().toISOString()
  ];
  
  const startRow = lastRow + 1;
  sheet.getRange(startRow, 1, 1, row.length).setValues([row]);
  sheet.getRange(startRow, 1, 1, row.length).setNumberFormat('@');
  sortByColAsc_(sheet, 1);
  
  log_(`${administrator} added new CLASSE row with Ajuste for ${fund} on ${reportDateISO}`);
}

// ================= DRIVE/FILE HELPERS =================
/**
 * Import XLSX attachment as Google Sheets file with multiple fallback methods
 */
function importXlsxToSheetFile_(attachment) {
  const blob = attachment.copyBlob();
  const title = `tmp_xlsx_${new Date().toISOString()}_${attachment.getName()}`;
  
  log_(`Importing XLSX: ${title}`);
  
  // Method 1: Try Drive v3 API
  if (Drive && Drive.Files && typeof Drive.Files.create === 'function') {
    try {
      const resource = {
        name: title,
        mimeType: 'application/vnd.google-apps.spreadsheet'
      };
      
      const file = Drive.Files.create(resource, blob, {
        convert: true,
        supportsAllDrives: true
      });
      
      log_('Drive v3 success');
      return file;
    } catch (e) {
      log_('Drive v3 failed, trying v2:', e.message);
    }
  }
  
  // Method 2: Try Drive v2 API with different parameters
  if (Drive && Drive.Files && typeof Drive.Files.insert === 'function') {
    try {
      const file = Drive.Files.insert({
        title: title,
        mimeType: 'application/vnd.google-apps.spreadsheet'
      }, blob, {
        convert: true,
        uploadType: 'multipart'
      });
      
      log_('Drive v2 success');
      return file;
    } catch (e) {
      log_('Drive v2 failed, trying DriveApp:', e.message);
    }
  }
  
  // Method 3: Try DriveApp (basic method)
  try {
    // Create temporary file first
    const tempFile = DriveApp.createFile(blob.setName(title));
    
    // Try to convert using Drive API if available
    if (Drive && Drive.Files && typeof Drive.Files.copy === 'function') {
      try {
        const convertedFile = Drive.Files.copy({
          title: title + '_converted',
          mimeType: 'application/vnd.google-apps.spreadsheet'
        }, tempFile.getId());
        
        // Delete original temp file
        tempFile.setTrashed(true);
        
        log_('DriveApp + conversion success');
        return convertedFile;
      } catch (e) {
        log_('DriveApp conversion failed:', e.message);
      }
    }
    
    // Return the basic file (might not be converted)
    log_('DriveApp basic file created (not converted)');
    return { id: tempFile.getId(), name: tempFile.getName() };
    
  } catch (e) {
    log_('DriveApp failed:', e.message);
  }
  
  // Method 4: Last resort - create empty spreadsheet and try manual import
  try {
    const ss = SpreadsheetApp.create(title);
    const sheet = ss.getActiveSheet();
    
    // Try to parse as CSV if it's a simple format
    const content = blob.getDataAsString();
    if (content && content.length < 50000) { // Avoid huge files
      const lines = content.split('\n').slice(0, 100); // First 100 lines only
      const csvData = lines.map(line => line.split(',').slice(0, 20)); // First 20 columns
      
      if (csvData.length > 0 && csvData[0].length > 0) {
        sheet.getRange(1, 1, csvData.length, csvData[0].length).setValues(csvData);
        log_('Manual CSV import success');
        return { id: ss.getId(), name: title };
      }
    }
    
    // Just return empty spreadsheet
    log_('Created empty spreadsheet as fallback');
    return { id: ss.getId(), name: title };
    
  } catch (e) {
    log_('Last resort failed:', e.message);
  }
  
  throw new Error('All import methods failed - Drive API may not be enabled');
}

/**
 * Move file to trash
 */
function trashFile_(fileId) {
  try {
    // Try v3 API
    if (Drive && Drive.Files && typeof Drive.Files.update === 'function') {
      Drive.Files.update({ trashed: true }, fileId);
    }
    // Try v2 API
    else if (Drive && Drive.Files && typeof Drive.Files.trash === 'function') {
      Drive.Files.trash(fileId);
    }
  } catch (e) {
    // Ignore errors when trashing temp files
    log_('Could not trash file:', e.message);
  }
}

// ================= PARSING HELPERS =================
/**
 * Normalize string for comparison (remove accents, uppercase)
 */
function norm_(str) {
  return String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .trim();
}

/**
 * Parse loose number formats
 */
function parseNumLoose_(s) {
  const t = String(s || '').replace(/\s+/g, '').replace(/[^\d.,\-()]/g, '');
  if (!t) return null;
  
  const hasComma = t.includes(',');
  const hasDot = t.includes('.');
  let num;
  
  if (hasComma && hasDot) {
    num = Number(t.replace(/\./g, '').replace(',', '.'));
  } else if (hasComma) {
    num = Number(t.replace(/\./g, '').replace(',', '.'));
  } else {
    num = Number(t);
  }
  
  if (isNaN(num)) return null;
  
  // Handle parentheses as negative
  if (/^\(.*\)$/.test(t) || /^-/.test(t)) {
    num = Math.abs(num);
  }
  
  return num;
}

/**
 * Convert number to string with 2 decimal places
 */
function numToDot2_(v) {
  return (v || 0).toFixed(2);
}

// ================= LOGGING FUNCTIONS =================
/**
 * Main logging function
 */
function log_(message, ...args) {
  if (!MAIN_CONFIG.ENABLE_LOGGING) return;
  
  const timestamp = new Date().toISOString();
  const logMessage = `[${timestamp}] ${message}`;
  
  if (args.length > 0) {
    console.log(logMessage, ...args);
  } else {
    console.log(logMessage);
  }
}

/**
 * Error logging function
 */
function logError_(context, error) {
  const timestamp = new Date().toISOString();
  const errorMessage = `[${timestamp}] ERROR in ${context}: ${error.message || error}`;
  console.error(errorMessage);
  
  if (error.stack) {
    console.error('Stack trace:', error.stack);
  }
}

/**
 * View logs in UI
 */
function viewLogs() {
  try {
    const ui = SpreadsheetApp.getUi();
  
  // Get recent logs from Stackdriver
  const logs = `
Recent Logs:
- Check View > Logs in the Apps Script editor
- Or View > Stackdriver Logging for detailed logs

Configuration:
- BTG Processing: ${MAIN_CONFIG.PROCESS_BTG ? 'Enabled' : 'Disabled'}
- Genial Processing: ${MAIN_CONFIG.PROCESS_GENIAL ? 'Enabled' : 'Disabled'}
- Consolidation: ${MAIN_CONFIG.CREATE_CONSOLIDATION ? 'Enabled' : 'Disabled'}
- Domain Filter (Genial): ${MAIN_CONFIG.USE_DOMAIN_FILTER_GENIAL ? 'Enabled' : 'Disabled'}
- Mark Emails as Read: ${MAIN_CONFIG.MARK_AS_READ ? 'Enabled' : 'Disabled'}
- Lookback Days: ${MAIN_CONFIG.LOOKBACK_DAYS}
`;
  
    ui.alert('System Logs', logs, ui.ButtonSet.OK);
  } catch (e) {
    // No UI context available, just log to console
    log_('=== SYSTEM LOGS ===');
    log_(logs);
  }
}

// ================= SETTINGS FUNCTIONS =================
/**
 * Show settings dialog
 */
function showSettings() {
  try {
    const ui = SpreadsheetApp.getUi();
  
  const currentSettings = `
Current Settings:
  
Master Spreadsheet ID: ${MAIN_CONFIG.MASTER_SPREADSHEET_ID || 'Using Active Spreadsheet'}
  
Processing:
- Process BTG: ${MAIN_CONFIG.PROCESS_BTG}
- Process Genial: ${MAIN_CONFIG.PROCESS_GENIAL}
- Create Consolidation: ${MAIN_CONFIG.CREATE_CONSOLIDATION}
  
Email Settings:
- Lookback Days: ${MAIN_CONFIG.LOOKBACK_DAYS}
- Max Threads per Run: ${MAIN_CONFIG.MAX_THREADS_PER_RUN}
- Mark as Read: ${MAIN_CONFIG.MARK_AS_READ}
  
Genial Settings:
- Use Domain Filter: ${MAIN_CONFIG.USE_DOMAIN_FILTER_GENIAL}
- Allowed Domains: ${MAIN_CONFIG.GENIAL_ALLOWED_DOMAINS.join(', ')}
  
BTG Labels Required: ${MAIN_CFG_BTG.REQUIRED_LABELS.join(' + ')}
Genial Labels Required: ${MAIN_CFG_GENIAL.REQUIRED_LABELS.join(' + ')}
  
To change settings, edit the MAIN_CONFIG object in Code.js
`;
  
    ui.alert('FIDC Email Processor Settings', currentSettings, ui.ButtonSet.OK);
  } catch (e) {
    // No UI context available, just log to console
    log_('=== CURRENT SETTINGS ===');
    log_(currentSettings);
  }
}

// Build a set of existing keys from given 1-based column indexes
function buildExistingKeySet_(sheet, keyCols1Based) {
  const s = new Set();
  const lr = sheet.getLastRow();
  if (lr <= 1) return s;
  const maxCol = Math.max.apply(null, keyCols1Based);
  const vals = sheet.getRange(2, 1, lr - 1, maxCol).getDisplayValues();
  for (const row of vals) {
    const key = keyCols1Based.map(c => String(row[c - 1] || '').trim()).join('||');
    if (key.replace(/\|/g,'') !== '') s.add(key);
  }
  return s;
}

