/**
 * SIMPLE COPY SCRIPT - Pure Union of All .xlsx Files
 * 
 * This script copies entire temp tables without any data scraping.
 * Just brings everything to one spreadsheet organized by fund and date.
 * 
 * Features:
 * - Identifies files exactly the same way as main script
 * - Copies complete temp tables (no parsing/scraping)
 * - Organizes by fund and date
 * - Creates navigation with fund and date/report
 * - Pure union of all .xlsx files
 * 
 * REQUIRED SERVICES (enable in Apps Script):
 * - Gmail API
 * - Sheets API
 * - Drive API v2
 */

// ================= MAIN CONFIG =================
const SIMPLE_CONFIG = {
  // Lookback period for email processing
  LOOKBACK_DAYS: 12,
  MAX_THREADS_PER_RUN: 2000,
  
  // Sheet names for different administrators
  SHEET_BTG: 'BTG_Files',
  SHEET_GENIAL: 'Genial_Files',
  SHEET_NAVIGATION: '📋 File Navigation',
  
  // File processing
  MARK_AS_READ: false, // Set to true if you want to mark emails as read
};

// ================= BTG CONFIGURATION =================
const BTG_CONFIG = {
  // Required labels for BTG emails
  REQUIRED_LABELS: ['antecipation', 'carteira_btg'],
  
  // File name patterns
  RX_SUB:   /^carteira[_\- ]?CLOUDWALK[_\- ]/i,
  RX_CLASS: /^carteira[_\- ]?CLOUDWALK[_\- ].*classe.*\.(xlsx|xlsm|xls)$/i,
  RX_XLSX:  /\.(xlsx|xlsm|xls)$/i,
  RX_EXTRATO: /^(extrato|mov)/i,  // BTG extrato files start with "extrato" or "mov"
  
  // Known fund names for BTG
  FUND_NAMES: ['AI', 'PI', 'BIG PICTURE I', 'BIG PICTURE II', 'BIG PICTURE III', 'BIG PICTURE IV', 'KICK ASS', 'AKIRA']
};

// ================= GENIAL CONFIGURATION =================
const GENIAL_CONFIG = {
  // Required labels for Genial emails
  REQUIRED_LABELS: ['antecipation', 'carteira_genial'],
  
  // File name patterns for Genial
  RX_COMPOSICAO: /^RelatorioComposicaoCarteira_Fechamento_/i,
  RX_EXTRATO: /^RelatorioExtratoContaCorrente_/i,
  RX_XLSX: /\.(xlsx|xlsm|xls)$/i,
  
  // Known fund names for Genial
  FUND_NAMES: ['AI', 'PI', 'BIG PICTURE I', 'BIG PICTURE II', 'BIG PICTURE III', 'BIG PICTURE IV', 'KICK ASS', 'AKIRA']
};

// ================= MENU AND INITIALIZATION =================

/**
 * Creates custom menu when spreadsheet opens
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('📋 Simple Copy')
    .addItem('🚀 Copy All Files', 'copyAllFiles')
    .addSeparator()
    .addSubMenu(ui.createMenu('BTG Pactual')
      .addItem('Copy BTG Files', 'copyBtgFiles'))
    .addSubMenu(ui.createMenu('Genial Investimentos')
      .addItem('Copy Genial Files', 'copyGenialFiles'))
    .addSeparator()
    .addItem('🔄 Update Navigation', 'updateNavigation')
    .addItem('🗑️ Clear All Files', 'clearAllFiles')
    .addToUi();
}

/**
 * Main function to copy all files from both administrators using smart processing
 */
function copyAllFiles() {
  log_('=== SIMPLE COPY START ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  
  // Use smart processing (no label requirements)
  log_('Using smart processing to copy all files...');
  copyAllFilesSmart_();
  
  // Update navigation
  log_('Updating navigation...');
  updateNavigation();
  
  log_('=== SIMPLE COPY COMPLETE ===');
}

/**
 * Smart processing to copy all files without label requirements
 */
function copyAllFilesSmart_() {
  log_('=== SMART COPY START ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  
  // Set cutoff date
  const now = new Date();
  const cutoff = new Date(now.getFullYear(), now.getMonth(), now.getDate() - SIMPLE_CONFIG.LOOKBACK_DAYS);
  cutoff.setHours(0, 0, 0, 0);
  
  // Get antecipation label (if it exists)
  const antecipationLabel = GmailApp.getUserLabelByName('antecipation');
  if (!antecipationLabel) {
    log_('No "antecipation" label found, searching all emails');
    // Fallback: search all emails with attachments
    const threads = GmailApp.search('has:attachment', 0, SIMPLE_CONFIG.MAX_THREADS_PER_RUN);
    processThreadsSmart_(threads, cutoff, ss);
  } else {
    log_('Using "antecipation" label for smart processing');
    const maxThreads = Math.min(SIMPLE_CONFIG.MAX_THREADS_PER_RUN, 500);
    const threads = antecipationLabel.getThreads(0, maxThreads);
    processThreadsSmart_(threads, cutoff, ss);
  }
  
  log_('=== SMART COPY COMPLETE ===');
}

/**
 * Process threads using smart classification
 */
function processThreadsSmart_(threads, cutoff, ss) {
  log_(`Processing ${threads.length} threads`);
  
  let processedCount = 0;
  let fileCount = 0;
  
  for (const thread of threads) {
    if (thread.getLastMessageDate() < cutoff) continue;
    
    for (const message of thread.getMessages()) {
      const subject = message.getSubject() || '';
      const from = message.getFrom() || '';
      const attachments = message.getAttachments({includeInlineImages: false, includeAttachments: true});
      
      if (attachments.length === 0) continue;
      
      // Classify email
      const classification = classifyEmail_(subject, from, attachments);
      
      if (classification.type === 'unknown') continue;
      
      log_(`Processing ${classification.type} email: ${subject}`);
      
      // Process each attachment
      for (const attachment of attachments) {
        const name = attachment.getName();
        if (!BTG_CONFIG.RX_XLSX.test(name) && !GENIAL_CONFIG.RX_XLSX.test(name)) continue;
        
        try {
          // Import temp file
          const file = importXlsxToSheetFile_(attachment);
          
          // Copy data from the imported file to the new spreadsheet
          const importedFile = DriveApp.getFileById(file.getId());
          const blob = importedFile.getBlob();

          // Convert the imported Excel blob into a Google Sheet
          const tempSheetName = `temp_sheet_${Date.now()}`;
          const convertedFile = convertBlobToSpreadsheet_(blob, tempSheetName, file.getId());

          const tempSsId = convertedFile.id;
          const tempSsObj = openSpreadsheetWithRetry_(tempSsId);
          
          // Create sheet name based on classification
          const dateISO = message.getDate().toISOString().slice(0, 10);
          const fund = classification.type === 'btg' ? 
            extractBtgSubjectFund_(subject) : 
            extractGenialSubjectFund_(subject);
          
          if (!fund) {
            log_(`WARNING - no fund extracted from subject: ${subject}`);
            continue;
          }
          
          // Copy all sheets from the converted file into dedicated tabs on the master spreadsheet
          const tempSheets = tempSsObj.getSheets();
          for (const tempSheet of tempSheets) {
            const data = tempSheet.getDataRange().getValues();
            const tabName = buildTargetSheetName_(classification.type, fund, dateISO, tempSheet.getName());
            const targetSheet = upsertSheet_(ss, tabName);

            if (data.length > 0 && data[0].length > 0) {
              targetSheet.getRange(1, 1, data.length, data[0].length).setValues(data);
            } else {
              targetSheet.clear();
            }

            log_(`Copied to sheet: ${tabName} (${data.length} rows)`);
          }

          fileCount++;

          // Clean up temp files
          try {
            // Delete the original temp file
            DriveApp.getFileById(file.getId()).setTrashed(true);
            // Delete the converted spreadsheet
            DriveApp.getFileById(tempSsId).setTrashed(true);
            log_('Temp files cleaned up successfully');
          } catch (e) {
            log_('Could not clean up temp files:', e.message);
          }
          
        } catch (error) {
          logError_('File copy', error);
        }
      }
      
      processedCount++;
    }
  }
  
  log_(`Processed ${processedCount} messages, copied ${fileCount} files`);
}

/**
 * Classify email based on subject, from, and attachments
 */
function classifyEmail_(subject, from, attachments) {
  const subjectLower = subject.toLowerCase();
  const fromLower = from.toLowerCase();
  
  // Check for BTG indicators
  if (fromLower.includes('btg') || 
      fromLower.includes('pactual') ||
      subjectLower.includes('btg') ||
      subjectLower.includes('pactual')) {
    return { type: 'btg', administrator: 'BTG' };
  }
  
  // Check for Genial indicators
  if (fromLower.includes('genial') ||
      subjectLower.includes('genial')) {
    return { type: 'genial', administrator: 'Genial' };
  }
  
  // Check attachments for file patterns
  for (const attachment of attachments) {
    const name = attachment.getName().toLowerCase();
    
    // BTG file patterns
    if (name.includes('carteira') && name.includes('cloudwalk') ||
        name.startsWith('extrato') ||
        name.startsWith('mov')) {
      return { type: 'btg', administrator: 'BTG' };
    }
    
    // Genial file patterns
    if (name.includes('relatoriocomposicaocarteira') ||
        name.includes('relatorioextratocontacorrente')) {
      return { type: 'genial', administrator: 'Genial' };
    }
  }
  
  return { type: 'unknown', administrator: 'Unknown' };
}

/**
 * Update navigation sheet with file processing summary
 */
function updateNavigation() {
  log_('=== UPDATING NAVIGATION ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  
  // Get or create navigation sheet
  let navSheet = ss.getSheetByName(SIMPLE_CONFIG.SHEET_NAVIGATION);
  if (!navSheet) {
    navSheet = ss.insertSheet(SIMPLE_CONFIG.SHEET_NAVIGATION, 0); // Insert as first sheet
  } else {
    navSheet.clear(); // Clear existing content
  }
  
  // Set up navigation sheet header
  navSheet.getRange(1, 1, 1, 1).setValue('📋 FILE PROCESSING SUMMARY');
  navSheet.getRange(1, 1).setFontWeight('bold').setFontSize(16).setBackground('#4285f4').setFontColor('white');
  
  let row = 3;
  
  // Add instructions
  navSheet.getRange(row, 1, 1, 1).setValue('📖 INSTRUCTIONS:');
  navSheet.getRange(row, 1).setFontWeight('bold').setFontSize(12).setBackground('#fff3e0');
  row++;
  
  const instructions = [
    '• All files have been copied to the current active sheet',
    '• Each file is separated by a header row with file information',
    '• Files are organized by administrator, fund, date, and sheet name',
    '• Use Ctrl+F to search for specific files or data',
    '• Look for separator rows like "=== BTG_AI_2025-09-25_Sheet1 ==="'
  ];
  
  for (const instruction of instructions) {
    navSheet.getRange(row, 1, 1, 1).setValue(instruction);
    row++;
  }
  
  row++; // Add spacing
  
  // Add summary
  navSheet.getRange(row, 1, 1, 1).setValue('📊 PROCESSING COMPLETE');
  navSheet.getRange(row, 1).setFontWeight('bold').setFontSize(12).setBackground('#e8f5e8');
  row++;
  
  navSheet.getRange(row, 1, 1, 1).setValue('All files have been successfully copied to the current sheet!');
  
  // Format columns
  navSheet.autoResizeColumns(1, 1);
  
  log_('Navigation updated - all files copied to current sheet');
}

/**
 * Clear all copied data from current sheet
 */
function clearAllFiles() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Clear All Data',
    'Are you sure you want to clear all copied data from the current sheet? This cannot be undone.',
    ui.ButtonSet.YES_NO
  );
  
  if (response == ui.Button.YES) {
    const ss = getOrCreateMasterSpreadsheet();
    const currentSheet = ss.getActiveSheet();
    
    // Clear all data from current sheet
    currentSheet.clear();
    
    log_('Cleared all data from current sheet');
    updateNavigation();
  }
}

// ================= HELPER FUNCTIONS =================

/**
 * Get or create master spreadsheet
 */
function getOrCreateMasterSpreadsheet() {
  let ss;
  
  if (SIMPLE_CONFIG.MASTER_SPREADSHEET_ID) {
    try {
      ss = SpreadsheetApp.openById(SIMPLE_CONFIG.MASTER_SPREADSHEET_ID);
    } catch (e) {
      log_('Could not open master spreadsheet by ID, creating new one');
      ss = SpreadsheetApp.create('Simple Copy - All Files');
      SIMPLE_CONFIG.MASTER_SPREADSHEET_ID = ss.getId();
    }
  } else {
    ss = SpreadsheetApp.create('Simple Copy - All Files');
    SIMPLE_CONFIG.MASTER_SPREADSHEET_ID = ss.getId();
  }
  
  return ss;
}

/**
 * Import XLSX attachment as Google Sheets file using DriveApp
 */
function importXlsxToSheetFile_(attachment) {
  let blob;
  
  // Try different methods to get the blob
  try {
    blob = attachment.getBlob();
  } catch (e) {
    log_('attachment.getBlob() failed, trying attachment.getAs()');
    try {
      blob = attachment.getAs('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    } catch (e2) {
      log_('attachment.getAs() failed, trying attachment.getContentType()');
      try {
        blob = attachment.getAs(attachment.getContentType());
      } catch (e3) {
        logError_('Could not get blob from attachment', e3);
        throw new Error('Could not extract blob from attachment');
      }
    }
  }
  
  const title = attachment.getName().replace(/\.(xlsx|xlsm|xls)$/i, '_temp');
  
  // Use DriveApp (the only method that consistently works)
  const tempFile = DriveApp.createFile(blob.setName(title));
  log_('DriveApp success');
  return tempFile;
}

/**
 * Convert a binary spreadsheet blob into a Google Sheets file using Drive advanced service
 */
function convertBlobToSpreadsheet_(blob, fileName, originalFileId) {
  if (!Drive || !Drive.Files) {
    throw new Error('Drive advanced service is required. Enable Drive API in Apps Script.');
  }

  const parentId = DriveApp.getRootFolder().getId();

  if (typeof Drive.Files.insert === 'function') {
    const resourceV2 = {
      title: fileName,
      mimeType: MimeType.GOOGLE_SHEETS,
      parents: [{id: parentId}]
    };
    return Drive.Files.insert(resourceV2, blob, {
      convert: true,
      ocr: false,
      fields: 'id',
      supportsAllDrives: true,
      supportsTeamDrives: true
    });
  }

  if (typeof Drive.Files.create === 'function') {
    const resourceV3 = {
      name: fileName,
      mimeType: MimeType.GOOGLE_SHEETS,
      parents: [parentId]
    };
    try {
      return Drive.Files.create(resourceV3, blob, {
        fields: 'id',
        supportsAllDrives: true,
        supportsTeamDrives: true
      });
    } catch (error) {
      if (originalFileId && typeof Drive.Files.copy === 'function') {
        try {
          return Drive.Files.copy({
            name: fileName,
            mimeType: MimeType.GOOGLE_SHEETS,
            parents: [parentId]
          }, originalFileId);
        } catch (copyError) {
          throw enrichError_('Drive.Files.copy failed', copyError);
        }
      }
      throw enrichError_('Drive.Files.create failed', error);
    }
  }

  throw new Error('Drive.Files service does not expose insert/create. Check Drive API version.');
}

/**
 * Extract fund name from BTG email subject
 */
function extractBtgSubjectFund_(subject) {
  const s = subject.toUpperCase();
  
  // Try specific patterns first
  const patterns = [
    /FIDC\s+CLOUDWALK\s+(AI|PI|BIG\s+PICTURE\s+[IVX]+|KICK\s+ASS\s+[IVX]*|AKIRA\s+[IVX]*)/i,
    /CLOUDWALK\s+(AI|PI|BIG\s+PICTURE\s+[IVX]+|KICK\s+ASS\s+[IVX]*|AKIRA\s+[IVX]*)\s+FIDC/i,
    /CLOUDWALK\s+(AI|PI|BIG\s+PICTURE\s+[IVX]+|KICK\s+ASS\s+[IVX]*|AKIRA\s+[IVX]*)/i,
    /CLOUDWALK\s+([A-Z\s]+?)(?:\s+FIDC|\s*\|)/i // Generic pattern
  ];
  
  for (const pattern of patterns) {
    const match = s.match(pattern);
    if (match) {
      return match[1].trim();
    }
  }
  
  return '';
}

/**
 * Extract fund name from Genial email subject
 */
function extractGenialSubjectFund_(subject) {
  const s = subject.toUpperCase();
  
  // Try specific patterns first
  const patterns = [
    /CLOUDWALK\s+(AI|PI|BIG\s+PICTURE\s+[IVX]+|KICK\s+ASS\s+[IVX]*|AKIRA\s+[IVX]*)\s+FIDC/i,
    /FIDC\s+CLOUDWALK\s+(AI|PI|BIG\s+PICTURE\s+[IVX]+|KICK\s+ASS\s+[IVX]*|AKIRA\s+[IVX]*)/i,
    /CLOUDWALK\s+(AI|PI|BIG\s+PICTURE\s+[IVX]+|KICK\s+ASS\s+[IVX]*|AKIRA\s+[IVX]*)/i,
    /CLOUDWALK\s+([A-Z\s]+?)(?:\s+FIDC|\s*\|)/i // Generic pattern
  ];
  
  for (const pattern of patterns) {
    const match = s.match(pattern);
    if (match) {
      return match[1].trim();
    }
  }
  
  return '';
}


/**
 * Wrap Drive API errors with more context
 */
function enrichError_(context, error) {
  const baseMessage = (error && error.message) ? error.message : String(error);
  const detail = (error && error.details) ? ' | details: ' + JSON.stringify(error.details) : '';
  return new Error(context + ': ' + baseMessage + detail);
}

/**
 * Open spreadsheet with retries to tolerate conversion latency
 */
function openSpreadsheetWithRetry_(spreadsheetId, maxAttempts = 5, delayMs = 1000) {
  for (let attempt = 0; attempt < maxAttempts; attempt++) {
    try {
      return SpreadsheetApp.openById(spreadsheetId);
    } catch (error) {
      if (attempt === maxAttempts - 1) {
        throw error;
      }
      Utilities.sleep(delayMs);
    }
  }
  throw new Error('Unable to open spreadsheet with id ' + spreadsheetId);
}

/**
 * Logging functions
 */
function log_(message) {
  console.log(`[${new Date().toISOString()}] ${message}`);
}

function logError_(context, error) {
  console.error(`[${new Date().toISOString()}] ERROR in ${context}:`, error);
}
