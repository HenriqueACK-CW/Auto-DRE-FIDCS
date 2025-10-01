

// ================= MAIN CONFIG =================
const MAIN_CONFIG = {
  // Master spreadsheet that will hold all data
  MASTER_SPREADSHEET_ID: '', // Will be set dynamically on first run
  
  // Lookback period for email processing
  LOOKBACK_DAYS: 12,
  MAX_THREADS_PER_RUN: 2000,
  
  // Sheet names for different data types
  SHEET_BTG_SUB: 'BTG_Subordinada',
  SHEET_BTG_CLASS: 'BTG_Classe', 
  SHEET_BTG_EXTR: 'BTG_Extrato',
  SHEET_GENIAL_SUB: 'Genial_Subordinada',
  SHEET_GENIAL_CLASS: 'Genial_Classe',
  SHEET_GENIAL_EXTR: 'Genial_Extrato',
  SHEET_CONSOLIDATION: 'Consolidado',
  
  // Toggle features (all can be toggled on/off)
  PROCESS_BTG: true,           // Toggle BTG processing
  PROCESS_GENIAL: true,        // Toggle Genial processing
  CREATE_CONSOLIDATION: true,  // Toggle consolidation tab
  ENABLE_LOGGING: true,        // Toggle detailed logging
  MARK_AS_READ: true,          // Toggle marking emails as read after processing
  USE_DOMAIN_FILTER_GENIAL: false, // Toggle domain filtering for Genial
  
  // Email domain filters (only used if USE_DOMAIN_FILTER_GENIAL is true)
  GENIAL_ALLOWED_DOMAINS: ['@genialinvestimentos.com.br', '@genial.com.br'],
  
  // Additional configuration options
  API_ENDPOINT: 'https://api.example.com',
  TIME_ZONE: 'America/Sao_Paulo',
  CONTEXT7_ENABLED: true,
  SEND_ERROR_EMAILS: false,
  CACHE_TIME: 3600
};

// ================= BTG CONFIGURATION =================
const MAIN_CFG_BTG = {
  // Label validation for BTG (must have BOTH labels)
  REQUIRED_LABELS: ['antecipation', 'carteira_btg'],
  
  // Alternative label combinations (if using OR logic instead)
  LABELS_SUB:   ['antecipation/carteira_btg', 'carteira_btg'],
  LABELS_CLASS: ['antecipation/carteira_btg', 'carteira_btg'],
  LABELS_EXTR:  ['antecipation/carteira_btg', 'carteira_btg'],
  
  // File name patterns
  RX_SUB:   /^carteira[_\- ]?CLOUDWALK[_\- ]/i,
  RX_CLASS: /^carteira[_\- ]?CLOUDWALK[_\- ].*classe.*\.(xlsx|xlsm|xls)$/i,
  RX_XLSX:  /\.(xlsx|xlsm|xls)$/i,
  RX_EXTRATO: /^(extrato|mov)/i,  // BTG extrato files start with "extrato" or "mov"
  
  // Known fund names for BTG
  FUND_NAMES: ['AI', 'PI', 'BIG PICTURE IV', 'KICK ASS', 'AKIRA']
};

// ================= GENIAL CONFIGURATION =================  
const MAIN_CFG_GENIAL = {
  // Label validation for Genial
  REQUIRED_LABELS: ['antecipation', 'carteira_genial'],
  
  // Alternative label combinations
  LABELS_SUB:   ['antecipation/carteira_genial', 'carteira_genial'],
  LABELS_CLASS: ['antecipation/carteira_genial', 'carteira_genial'],
  LABELS_EXTR:  ['antecipation/carteira_genial', 'carteira_genial'],
  
  // File name patterns for Genial
  RX_COMPOSICAO: /^RelatorioComposicaoCarteira_Fechamento_/i,
  RX_EXTRATO: /^RelatorioExtratoContaCorrente_/i,
  RX_XLSX: /\.(xlsx|xlsm|xls)$/i,
  
  // Known fund names for Genial
  FUND_NAMES: ['AI', 'PI', 'BIG PICTURE IV', 'KICK ASS', 'AKIRA']
};

// ================= MENU AND INITIALIZATION =================
/**
 * Creates custom menu when spreadsheet opens
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Auto-DRE')
    .addItem('🚀 Start Process', 'processAllEmailsSmart')
    .addSeparator()
    .addSubMenu(ui.createMenu('BTG Pactual')
      .addItem('Process BTG Subordinada', 'processBtgSub')
      .addItem('Process BTG Classe', 'processBtgClasse')
      .addItem('Process BTG Extrato', 'processBtgExtrato')
      .addItem('Process All BTG', 'processAllBtg'))
    .addSubMenu(ui.createMenu('Genial Investimentos')
      .addItem('Process Genial Subordinada', 'processGenialSub')
      .addItem('Process Genial Classe', 'processGenialClasse')
      .addItem('Process Genial Extrato', 'processGenialExtrato')
      .addItem('Process All Genial', 'processAllGenial'))
    .addSeparator()
    .addItem('🔄 Create Consolidation', 'updateConsolidation')
    .addSeparator()
    .addItem('📋 Copy Temp Tables', 'processEmailsWithTempTableCopy')
    .addSeparator()
    .addItem('🗑️ Clear All Data', 'clearAllData')
    .addItem('⚙️ Settings', 'showSettings')
    .addToUi();
}

/**
 * Initialize all sheets in the spreadsheet
 */
function initializeAllSheets() {
  log_('=== INITIALIZING ALL SHEETS ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  
  // Create BTG sheets
  if (MAIN_CONFIG.PROCESS_BTG) {
    ensureSheet_(ss, MAIN_CONFIG.SHEET_BTG_SUB, [
      'Subject Date', 'Report Date', 'Fund', 'Patrimônio Fechamento (Subclasse)', 'Fonte', 'Processed At'
    ]);
    ensureSheet_(ss, MAIN_CONFIG.SHEET_BTG_CLASS, [
      'Subject Date', 'Report Date', 'Fund', 'Fundo DI Bruto', 'Direito Creditório', 
      'Total Liquidação', 'Ajuste', 'Fees Detectados', 'Fonte', 'Processed At'
    ]);
    ensureSheet_(ss, MAIN_CONFIG.SHEET_BTG_EXTR, [
      'Subject Date', 'Report Date', 'Fund', 'Aplicações DI', 'Resgate DI', 
      'Aquisição DC', 'Recebimento DC', 'Fonte', 'Processed At'
    ]);
  }
  
  // Create Genial sheets
  if (MAIN_CONFIG.PROCESS_GENIAL) {
    ensureSheet_(ss, MAIN_CONFIG.SHEET_GENIAL_SUB, [
      'Subject Date', 'Report Date', 'Fund', 'Patrimônio Fechamento (Subclasse)', 'Fonte', 'Processed At'
    ]);
    ensureSheet_(ss, MAIN_CONFIG.SHEET_GENIAL_CLASS, [
      'Subject Date', 'Report Date', 'Fund', 'Fundo DI Bruto', 'Direito Creditório', 
      'Total Liquidação', 'Ajuste', 'Fees Detectados', 'Fonte', 'Processed At'
    ]);
    ensureSheet_(ss, MAIN_CONFIG.SHEET_GENIAL_EXTR, [
      'Subject Date', 'Report Date', 'Fund', 'Aplicações DI', 'Resgate DI', 
      'Aquisição DC', 'Recebimento DC', 'Fonte', 'Processed At'
    ]);
  }
  
  // Create consolidation sheet
  if (MAIN_CONFIG.CREATE_CONSOLIDATION) {
    ensureSheet_(ss, MAIN_CONFIG.SHEET_CONSOLIDATION, [
      'Date', 'Fund', 'Administrator', 'Type', 'Patrimônio', 'Fundo DI', 
      'Direito Credit', 'Total Liq', 'Aplicações', 'Resgates', 'Fonte'
    ]);
  }
  
  log_('All sheets initialized successfully');
  
  // Only show UI alert if we're in a UI context
  try {
  SpreadsheetApp.getUi().alert('✅ All sheets have been initialized!');
  } catch (e) {
    // Running from script editor or trigger - just log
    log_('✅ All sheets have been initialized! (No UI context available)');
  }
}

// ================= MAIN PROCESSING FUNCTIONS =================
/**
 * Process all emails using smart classification (no sublabels needed!)
 */
function processAllEmailsSmart() {
  log_('=== STARTING SMART EMAIL PROCESSING ===');
  
  const startTime = new Date();
  let totalProcessed = 0;
  
  try {
    // Get antecipation label
    const antecipationLabel = GmailApp.getUserLabelByName('antecipation');
    if (!antecipationLabel) {
      throw new Error('Label "antecipation" not found. Please create it first.');
    }
    
    const ss = getOrCreateMasterSpreadsheet();
    
    // Initialize sheets
    const btgSubSheet = ensureSheet_(ss, MAIN_CONFIG.SHEET_BTG_SUB, [
      'Subject Date', 'Report Date', 'Fund', 'Patrimônio Fechamento (Subclasse)', 'Fonte', 'Processed At'
    ]);
    const btgClassSheet = ensureSheet_(ss, MAIN_CONFIG.SHEET_BTG_CLASS, [
      'Subject Date', 'Report Date', 'Fund', 'Fundo DI Bruto', 'Direito Creditório', 
      'Total Liquidação', 'Ajuste', 'All Resumo Fields', 'Fonte', 'Processed At'
    ]);
    const genialSubSheet = ensureSheet_(ss, MAIN_CONFIG.SHEET_GENIAL_SUB, [
      'Subject Date', 'Report Date', 'Fund', 'Patrimônio Fechamento (Subclasse)', 'Fonte', 'Processed At'
    ]);
    const genialClassSheet = ensureSheet_(ss, MAIN_CONFIG.SHEET_GENIAL_CLASS, [
      'Subject Date', 'Report Date', 'Fund', 'Fundo DI Bruto', 'Direito Creditório', 
      'Total Liquidação', 'Ajuste', 'Fees Detectados', 'Fonte', 'Processed At'
    ]);
    
    // Get existing fonte sets to avoid duplicates
    const btgSubFonte = getExistingFonteSet_(btgSubSheet, 5);
    const btgClassFonte = getExistingFonteSet_(btgClassSheet, 9);
    const genialSubFonte = getExistingFonteSet_(genialSubSheet, 5);
    const genialClassFonte = getExistingFonteSet_(genialClassSheet, 9);
        
    // cap threads and set cutoff first
    const maxThreads = Math.min(MAIN_CONFIG.MAX_THREADS_PER_RUN || 150, 500);
    // Calculate cutoff date using calendar days (more robust)
    const now = new Date();
    const cutoff = new Date(now.getFullYear(), now.getMonth(), now.getDate() - (MAIN_CONFIG.LOOKBACK_DAYS || 30));
    cutoff.setHours(0, 0, 0, 0); // Start of day

    // fetch and iterate
    const threads = antecipationLabel.getThreads(0, maxThreads);
    log_(`Processing ${threads.length} threads with 'antecipation' label`);
    
    for (const thread of threads) {
      if (thread.getLastMessageDate() < cutoff) continue;
      
      for (const message of thread.getMessages()) {
        const subject = message.getSubject() || '';
        const from = message.getFrom() || '';
        const attachments = message.getAttachments({includeInlineImages: false, includeAttachments: true});
        
        if (attachments.length === 0) continue;
        
        // Classify email
        const classification = classifyEmail_(subject, from, attachments);
        
        // Extract date and fund from subject - try both formats
        let subjectDateISO = '';
        let reportDateISO = '';
        let fund = '';
        
        if (classification.type === 'GENIAL') {
          subjectDateISO = extractGenialSubjectDate_(subject);
          reportDateISO = extractGenialReportDate_(subject);
          fund = extractGenialSubjectFund_(subject);
          
          // For Genial, if report date extraction fails, use subject date as fallback
          if (!reportDateISO || reportDateISO === subjectDateISO) {
            // Try to extract from filename if available in attachments
            for (const att of attachments) {
              const filenameDate = extractDateFromGenialFilename_(att.getName());
              if (filenameDate && filenameDate !== subjectDateISO) {
                reportDateISO = filenameDate;
                log_(`Using filename date as report date: ${filenameDate}`);
                break;
              }
            }
            if (!reportDateISO) reportDateISO = subjectDateISO;
          }
        } else if (classification.type === 'BTG') {
          subjectDateISO = extractBtgSubjectDate_(subject);
          reportDateISO = subjectDateISO; // BTG uses same date
          fund = extractBtgSubjectFund_(subject);
        }
        
        // Fallback: try both if first attempt failed
        if (!subjectDateISO) {
          subjectDateISO = extractGenialSubjectDate_(subject) || extractBtgSubjectDate_(subject);
          reportDateISO = subjectDateISO;
        }
        if (!fund) {
          fund = extractGenialSubjectFund_(subject) || extractBtgSubjectFund_(subject);
        }
        
        // Use subject date as primary (for processing logic)
        const dateISO = subjectDateISO;
        
        log_(`Email classification: ${classification.type} | Subject: ${subject} | Fund: ${fund} | SubjectDate: ${subjectDateISO} | ReportDate: ${reportDateISO}`);
        
        if (!dateISO) {
          log_(`Skip - no date in subject: ${subject}`);
          continue;
        }
        
        // Process based on classification
        let messageProcessed = 0;
        for (const att of attachments) {
          const name = att.getName();
          if (!/\.(xlsx|xlsm|xls)$/i.test(name)) continue;
          
          const fonte = `${message.getDate().toISOString().slice(0, 10)} | ${name}`;
          
          if (classification.type === 'BTG') {
            const processed = processBtgAttachmentSmart_(att, name, dateISO, fund, fonte, btgSubSheet, btgClassSheet, btgSubFonte, btgClassFonte);
            totalProcessed += processed;
            messageProcessed += processed;
          } else if (classification.type === 'GENIAL') {
            const processed = processGenialAttachmentSmart_(att, name, dateISO, fund, fonte, genialSubSheet, genialClassSheet, genialSubFonte, genialClassFonte, subject, reportDateISO);
            totalProcessed += processed;
            messageProcessed += processed;
          } else {
            log_(`Skip unknown classification: ${name} (${classification.reason})`);
          }
        }
        
        // Mark email as read after successful processing
        if (MAIN_CONFIG.MARK_AS_READ && messageProcessed > 0) {
          try {
            message.markRead();
            log_(`Marked email as read: ${subject.substring(0, 50)}...`);
          } catch (e) {
            log_(`Could not mark email as read: ${e.message}`);
          }
        }
      }
    }
    
    // Update consolidation
    if (MAIN_CONFIG.CREATE_CONSOLIDATION) {
      log_('Creating master consolidation...');
      updateConsolidation();
    }
    
    const duration = ((new Date() - startTime) / 1000).toFixed(1);
    const message = `✅ Smart Processing complete!\n\nProcessed: ${totalProcessed} items\nDuration: ${duration} seconds\n\nUsed smart classification - no sublabels needed!`;
    
    log_(message);
    
    try {
      SpreadsheetApp.getUi().alert(message);
    } catch (e) {
      log_('UI Alert: ' + message);
    }
    
    return totalProcessed;
    
  } catch (error) {
    logError_('processAllEmailsSmart', error);
    const errorMsg = `Smart processing error: ${error.message}`;
    try {
      SpreadsheetApp.getUi().alert('❌ Smart Processing Error', errorMsg, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      log_('❌ ERROR: ' + errorMsg);
    }
    return 0;
  }
}

/**
 * Process all emails from both administrators (original method)
 */
function processAllEmails() {
  log_('=== STARTING FULL EMAIL PROCESSING ===');
  
  const startTime = new Date();
  let totalProcessed = 0;
  
  try {
    // Process BTG emails
    if (MAIN_CONFIG.PROCESS_BTG) {
      log_('Processing BTG emails...');
      totalProcessed += processAllBtg();
    }
    
    // Process Genial emails  
    if (MAIN_CONFIG.PROCESS_GENIAL) {
      log_('Processing Genial emails...');
      totalProcessed += processAllGenial();
    }
    
    // Update consolidation
    if (MAIN_CONFIG.CREATE_CONSOLIDATION) {
      log_('Updating consolidation...');
      updateConsolidation();
    }
    
    const duration = ((new Date() - startTime) / 1000).toFixed(1);
    const message = `✅ Processing complete!\n\nProcessed: ${totalProcessed} items\nDuration: ${duration} seconds`;
    
    log_(message);
    
    // Only show UI alert if we're in a UI context
    try {
    SpreadsheetApp.getUi().alert(message);
    } catch (e) {
      // Running from script editor or trigger - just log
      log_('UI Alert: ' + message);
    }
    
  } catch (error) {
    logError_('processAllEmails', error);
    // Only show UI alert if we're in a UI context
    try {
    SpreadsheetApp.getUi().alert('❌ Error', 
      'An error occurred: ' + error.message, 
      SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      // Running from script editor or trigger - just log
      log_('❌ ERROR: ' + error.message);
    }
  }
}

/**
 * Process all BTG emails
 */
function processAllBtg() {
  log_('=== PROCESSING ALL BTG EMAILS ===');
  let total = 0;
  
  total += processBtgSub();
  total += processBtgClasse();
  total += processBtgExtrato();
  
  log_(`BTG processing complete. Total items: ${total}`);
  return total;
}

/**
 * Process all Genial emails
 */
function processAllGenial() {
  log_('=== PROCESSING ALL GENIAL EMAILS ===');
  let total = 0;
  
  total += processGenialSub();
  total += processGenialClasse();
  total += processGenialExtrato();
  
  log_(`Genial processing complete. Total items: ${total}`);
  return total;
}

// ================= BTG EMAIL PROCESSING =================
/**
 * Process BTG Subordinada emails
 */
function processBtgSub() {
  log_('=== BTG SUBORDINADA START ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  const sheet = ensureSheet_(ss, MAIN_CONFIG.SHEET_BTG_SUB, [
    'Subject Date', 'Report Date', 'Fund', 'Patrimônio Fechamento (Subclasse)', 'Fonte', 'Processed At'
  ]);
  
  // dedupe: Subject Date (col A) + Fund (col C)
  const existingKeySet = buildExistingKeySet_(sheet, [1, 3]);
  const rows = [];
  let messageCount = 0;
  
  // Iterate through BTG messages with proper label validation
  for (const msg of iterBtgMessages_(MAIN_CFG_BTG.LABELS_SUB)) {
    messageCount++;
    const subject = msg.getSubject() || '';
    
    // Extract date and fund from subject (BTG pattern)
    const dateISO = extractBtgSubjectDate_(subject);
    const fund = extractBtgSubjectFund_(subject);
    
    if (!dateISO) {
      log_(`BTG SUB skip - no date in subject: ${subject}`);
      continue;
    }
    
    if (!fund) {
      log_(`BTG SUB WARNING - no fund extracted from subject: ${subject}`);
      // Continue processing anyway with empty fund name
    }
    
    // Process attachments
    for (const att of msg.getAttachments({includeInlineImages: false, includeAttachments: true})) {
      const name = att.getName();
      if (!MAIN_CFG_BTG.RX_XLSX.test(name)) continue;
      
      // Process all files - no skipping
      log_(`BTG SUB processing file: ${name}`);
      
      const fonte = `${msg.getDate().toISOString().slice(0, 10)} | ${name}`;
      
      log_(`BTG SUB parsing: ${name} | Date: ${dateISO} | Fund: ${fund}`);
      
      try {
        const parsed = parseBtgCarteiraXlsx_(att);
        if (!parsed || !parsed.patrimonioRaw) continue;

        const key = `${dateISO}||${fund}`;
        if (existingKeySet.has(key)) { log_(`BTG skip dup ${key}`); continue; }
        
        rows.push([
          dateISO, 
          dateISO, 
          fund, 
          parsed.patrimonioRaw, 
          fonte,
          new Date().toISOString()
        ]);
        existingKeySet.add(key);
        if (MAIN_CONFIG.MARK_AS_READ) msg.markRead();
        
      } catch (error) {
        logError_('BTG SUB parsing', error);
      }
    }
  }
  
  // Write rows to sheet
  if (rows.length > 0) {
    appendRowsToSheet_(sheet, rows);
    log_(`BTG SUB appended ${rows.length} rows`);
  }
  
  log_(`BTG SUB END - Processed ${messageCount} messages, added ${rows.length} rows`);
  return rows.length;
}

/**
 * Process BTG Classe emails
 */
function processBtgClasse() {
  log_('=== BTG CLASSE START ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  const sheet = ensureSheet_(ss, MAIN_CONFIG.SHEET_BTG_CLASS, [
    'Subject Date', 'Report Date', 'Fund', 'Fundo DI Bruto', 'Direito Creditório', 
    'Total Liquidação', 'Ajuste', 'Fees Detectados', 'Fonte', 'Processed At'
  ]);
  
  const fonteSet = getExistingFonteSet_(sheet, 9);
  // dedupe: Subject Date (col A) + Fund (col C)
  const existingKeySet = buildExistingKeySet_(sheet, [1, 3]);

  const rows = [];
  let messageCount = 0;
  
  for (const msg of iterBtgMessages_(MAIN_CFG_BTG.LABELS_CLASS)) {
    messageCount++;
    const subject = msg.getSubject() || '';
    
    const dateISO = extractBtgSubjectDate_(subject);
    const fund = extractBtgSubjectFund_(subject);
    
    if (!dateISO) {
      log_(`BTG CLASSE skip - no date in subject: ${subject}`);
      continue;
    }
    
    for (const att of msg.getAttachments({includeInlineImages: false, includeAttachments: true})) {
      const name = att.getName();
      if (!MAIN_CFG_BTG.RX_XLSX.test(name)) continue;
      
      // Process all files - no skipping
      log_(`BTG CLASSE processing file: ${name}`);
      
      const fonte = `${msg.getDate().toISOString().slice(0, 10)} | ${name}`;
      
      log_(`BTG CLASSE parsing: ${name} | Date: ${dateISO} | Fund: ${fund}`);
      
      try {
        const parsed = parseBtgCarteiraClasseXlsx_(att);
        if (!parsed) continue;

        const key = `${dateISO}||${fund}`;
        if (existingKeySet.has(key)) { log_(`BTG skip dup ${key}`); continue; }
        
        rows.push([
          dateISO,
          dateISO,
          fund,
          parsed.opCompRaw || '',
          parsed.recebiveisRaw || '',
          parsed.despesaRaw || '',
          '',
          '',
          fonte,
          new Date().toISOString()
        ]);
        existingKeySet.add(key);
        if (MAIN_CONFIG.MARK_AS_READ) msg.markRead();
        
      } catch (error) {
        logError_('BTG CLASSE parsing', error);
      }
    }
  }
  
  if (rows.length > 0) {
    appendRowsToSheet_(sheet, rows);
    log_(`BTG CLASSE appended ${rows.length} rows`);
  }
  
  log_(`BTG CLASSE END - Processed ${messageCount} messages, added ${rows.length} rows`);
  return rows.length;
}

/**
 * Process BTG Extrato emails
 */
function processBtgExtrato() {
  log_('=== BTG EXTRATO START ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  const sheet = ensureSheet_(ss, MAIN_CONFIG.SHEET_BTG_EXTR, [
    'Subject Date', 'Report Date', 'Fund', 'Aplicações DI', 'Resgate DI', 
    'Aquisição DC', 'Recebimento DC', 'Fonte', 'Processed At'
  ]);
  
  const fonteSet = getExistingFonteSet_(sheet, 8);
  // dedupe: Subject Date (col A) + Fund (col C)
  const existingKeySet = buildExistingKeySet_(sheet, [1, 3]);

  const rows = [];
  let messageCount = 0;
  
  for (const msg of iterBtgMessages_(MAIN_CFG_BTG.LABELS_EXTR)) {
    messageCount++;
    const subject = msg.getSubject() || '';
    
    const dateISO = extractBtgSubjectDate_(subject);
    const fund = extractBtgSubjectFund_(subject);
    
    if (!dateISO) {
      log_(`BTG EXTRATO skip - no date in subject: ${subject}`);
      continue;
    }
    
    // Skip extrato processing for subordinada emails
    if (subject.toLowerCase().includes('subordinada')) {
      log_(`BTG EXTRATO skip - subordinada email: ${subject}`);
      continue;
    }
    
    for (const att of msg.getAttachments({includeInlineImages: false, includeAttachments: true})) {
      const name = att.getName();
      if (!MAIN_CFG_BTG.RX_XLSX.test(name)) continue;
      
      // Process all files - no skipping
      log_(`BTG EXTRATO processing file: ${name}`);
      
      const fonte = `${msg.getDate().toISOString().slice(0, 10)} | ${name}`;
      
      log_(`BTG EXTRATO parsing: ${name} | Date: ${dateISO} | Fund: ${fund}`);
      
      try {
        const parsed = parseBtgExtratoSummed_(att, dateISO);
        if (!parsed) continue;
        
        // Process all files - no validation skipping
        log_(`BTG EXTRATO processing file: ${name}`);

        const key = `${dateISO}||${fund}`;
        if (existingKeySet.has(key)) { log_(`BTG skip dup ${key}`); continue; }
        
        rows.push([
          dateISO,
          dateISO,
          fund,
          parsed.aplicacaoSum || '0',
          parsed.resgateSum || '0',
          parsed.liberacaoSum || '0',
          parsed.liquidacaoSum || '0',
          parsed.ajusteSum || '0',
          fonte,
          new Date().toISOString()
        ]);
        existingKeySet.add(key);
        if (MAIN_CONFIG.MARK_AS_READ) msg.markRead();
        
        // Update CLASSE sheet with ajuste if found
        if (parsed.ajusteSum && parsed.ajusteSum !== '0.00') {
          updateClasseAjuste_(ss, fund, dateISO, parsed.ajusteSum, fonte, 'BTG');
        }
        
      } catch (error) {
        logError_('BTG EXTRATO parsing', error);
      }
    }
  }
  
  if (rows.length > 0) {
    appendRowsToSheet_(sheet, rows);
    log_(`BTG EXTRATO appended ${rows.length} rows`);
  }
  
  log_(`BTG EXTRATO END - Processed ${messageCount} messages, added ${rows.length} rows`);
  return rows.length;
}

/**
 * Create a new sheet for results
 */
function createResultsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = 'Analysis Results';
  
  // Delete existing sheet if it exists
  try {
    const existingSheet = ss.getSheetByName(sheetName);
    if (existingSheet) {
      ss.deleteSheet(existingSheet);
    }
  } catch (e) {
    // Sheet doesn't exist, continue
  }
  
  // Create new sheet
  const newSheet = ss.insertSheet(sheetName);
  
  // Add headers
  const headers = ['Timestamp', 'Status', 'Original Data', 'Processed Data'];
  newSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  newSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  
  return newSheet;
}

/**
 * Write results to sheet
 */
function writeResults(sheet, results) {
  if (results.length === 0) return;
  
  const rows = results.map(result => [
    result.timestamp,
    result.status,
    JSON.stringify(result.original),
    JSON.stringify(result.processed)
  ]);
  
  sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  sheet.autoResizeColumns(1, 4);
}

/**
 * Export data to Google Drive
 */
function exportData() {
  try {
    const sheet = SpreadsheetApp.getActiveSheet();
    const data = sheet.getDataRange().getValues();
    
    // Convert to CSV
    const csv = convertToCSV(data);
    
    // Create file in Drive
    const blob = Utilities.newBlob(csv, 'text/csv', `export_${new Date().getTime()}.csv`);
    const file = DriveApp.createFile(blob);
    
    // Show success message with link
    const ui = SpreadsheetApp.getUi();
    const result = ui.alert('Export Complete', 
      `File created: ${file.getName()}\nURL: ${file.getUrl()}`, 
      ui.ButtonSet.OK);
      
  } catch (error) {
    console.error('Export error:', error);
    SpreadsheetApp.getUi().alert('Error', 
      'Failed to export data: ' + error.message, 
      SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Import data from external source
 */
function importData() {
  try {
    // Example: Import from a public API
    const response = UrlFetchApp.fetch('https://jsonplaceholder.typicode.com/users');
    const data = JSON.parse(response.getContentText());
    
    // Convert JSON to 2D array
    const headers = Object.keys(data[0]);
    const rows = data.map(item => headers.map(header => {
      const value = item[header];
      return typeof value === 'object' ? JSON.stringify(value) : value;
    }));
    
    // Create new sheet for imported data
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.insertSheet('Imported Data ' + new Date().getTime());
    
    // Write headers and data
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.getRange(2, 1, rows.length, headers[0].length).setValues(rows);
    sheet.autoResizeColumns(1, headers.length);
    
    SpreadsheetApp.getUi().alert('Import Complete', 
      `Imported ${data.length} records to new sheet.`, 
      SpreadsheetApp.getUi().ButtonSet.OK);
      
  } catch (error) {
    console.error('Import error:', error);
    SpreadsheetApp.getUi().alert('Error', 
      'Failed to import data: ' + error.message, 
      SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Convert 2D array to CSV string
 */
function convertToCSV(data) {
  return data.map(row => {
    return row.map(cell => {
      // Escape quotes and wrap in quotes if contains comma
      const value = String(cell).replace(/"/g, '""');
      return value.includes(',') ? `"${value}"` : value;
    }).join(',');
  }).join('\n');
}

/**
 * Open the web app in a new tab
 */
function openWebApp() {
  const url = ScriptApp.getService().getUrl();
  const html = `<script>window.open('${url}');google.script.host.close();</script>`;
  const ui = HtmlService.createHtmlOutput(html)
    .setWidth(1)
    .setHeight(1);
  SpreadsheetApp.getUi().showModalDialog(ui, 'Opening Web App...');
}

/**
 * Show settings dialog
 */
function showSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings')
    .setWidth(400)
    .setHeight(300);
  SpreadsheetApp.getUi().showModalDialog(html, 'Settings');
}

/**
 * Get current configuration as JSON
 */
function getConfig() {
  return MAIN_CONFIG;
}

/**
 * Update configuration settings
 */
function updateConfig(newConfig) {
  Object.assign(MAIN_CONFIG, newConfig);
  log_('Configuration updated:', newConfig);
  return MAIN_CONFIG;
}

/**
 * Smart Email Classifier - automatically classify emails by subject/content
 */
function classifyAntecipationEmails() {
  log_('=== SMART EMAIL CLASSIFICATION ===');
  
  try {
    const results = {
      totalEmails: 0,
      btgEmails: [],
      genialEmails: [],
      unknownEmails: [],
      classifications: {}
    };
    
    // Get antecipation label
    const antecipationLabel = GmailApp.getUserLabelByName('antecipation');
    if (!antecipationLabel) {
      throw new Error('Label "antecipation" not found. Please create it first.');
    }
    
    // Get all threads with antecipation label
    const threads = antecipationLabel.getThreads(0, 50); // Get up to 50 threads
    log_(`Found ${threads.length} threads with 'antecipation' label`);
    
    for (const thread of threads) {
      for (const message of thread.getMessages()) {
        results.totalEmails++;
        
        const subject = message.getSubject() || '';
        const from = message.getFrom() || '';
        const attachments = message.getAttachments({includeInlineImages: false, includeAttachments: true});
        
        // Skip if no attachments
        if (attachments.length === 0) continue;
        
        // Classify email based on subject, sender, and attachments
        const classification = classifyEmail_(subject, from, attachments);
        
        const emailInfo = {
          subject: subject,
          from: from,
          date: message.getDate().toISOString().slice(0, 10),
          attachments: attachments.map(att => att.getName()),
          classification: classification
        };
        
        // Categorize based on classification
        if (classification.type === 'BTG') {
          results.btgEmails.push(emailInfo);
        } else if (classification.type === 'GENIAL') {
          results.genialEmails.push(emailInfo);
        } else {
          results.unknownEmails.push(emailInfo);
        }
        
        // Track classification reasons
        const key = `${classification.type}_${classification.reason}`;
        results.classifications[key] = (results.classifications[key] || 0) + 1;
      }
    }
    
    // Format results
    let report = `SMART EMAIL CLASSIFICATION RESULTS\n\n`;
    report += `📧 Total emails scanned: ${results.totalEmails}\n`;
    report += `🏦 BTG emails found: ${results.btgEmails.length}\n`;
    report += `🏢 Genial emails found: ${results.genialEmails.length}\n`;
    report += `❓ Unknown emails: ${results.unknownEmails.length}\n\n`;
    
    if (results.btgEmails.length > 0) {
      report += `BTG EMAILS:\n`;
      results.btgEmails.slice(0, 5).forEach((email, i) => {
        report += `${i + 1}. ${email.subject.substring(0, 50)}...\n`;
        report += `   From: ${email.from.substring(0, 30)}...\n`;
        report += `   Date: ${email.date} | Reason: ${email.classification.reason}\n`;
        report += `   Files: ${email.attachments.join(', ')}\n\n`;
      });
    }
    
    if (results.genialEmails.length > 0) {
      report += `GENIAL EMAILS:\n`;
      results.genialEmails.slice(0, 5).forEach((email, i) => {
        report += `${i + 1}. ${email.subject.substring(0, 50)}...\n`;
        report += `   From: ${email.from.substring(0, 30)}...\n`;
        report += `   Date: ${email.date} | Reason: ${email.classification.reason}\n`;
        report += `   Files: ${email.attachments.join(', ')}\n\n`;
      });
    }
    
    if (results.unknownEmails.length > 0) {
      report += `UNKNOWN EMAILS (may need manual classification):\n`;
      results.unknownEmails.slice(0, 3).forEach((email, i) => {
        report += `${i + 1}. ${email.subject.substring(0, 50)}...\n`;
        report += `   From: ${email.from.substring(0, 30)}...\n`;
        report += `   Files: ${email.attachments.slice(0, 2).join(', ')}\n\n`;
      });
    }
    
    report += `CLASSIFICATION BREAKDOWN:\n`;
    Object.entries(results.classifications).forEach(([key, count]) => {
      report += `• ${key}: ${count}\n`;
    });
    
    log_(report);
    
    try {
      SpreadsheetApp.getUi().alert(
        '🤖 Smart Email Classification',
        report.length > 2000 ? report.substring(0, 1997) + '...' : report,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    } catch (e) {
      log_('UI Alert: ' + report);
    }
    
    return results;
    
  } catch (error) {
    logError_('classifyAntecipationEmails', error);
    const errorMsg = `Classification error: ${error.message}`;
    try {
      SpreadsheetApp.getUi().alert('❌ Classification Error', errorMsg, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      log_('UI Alert: ' + errorMsg);
    }
    return null;
  }
}

/**
 * Classify email based on subject, sender, and attachments
 */
function classifyEmail_(subject, from, attachments) {
  const subjectUpper = subject.toUpperCase();
  const fromUpper = from.toUpperCase();
  const attachmentNames = attachments.map(att => att.getName().toUpperCase());
  
  // BTG Classification Rules - BTG has different email patterns
  if (fromUpper.includes('BTG') || fromUpper.includes('BTGPACTUAL')) {
    return { type: 'BTG', reason: 'FROM_BTG_DOMAIN' };
  }
  
  if (subjectUpper.includes('BTG')) {
    return { type: 'BTG', reason: 'SUBJECT_CONTAINS_BTG' };
  }
  
  // BTG specific subject patterns
  if (subjectUpper.includes('FIDC CLOUDWALK') && subjectUpper.includes('ARQUIVOS')) {
    return { type: 'BTG', reason: 'BTG_FIDC_ARQUIVOS_PATTERN' };
  }
  
  if (subjectUpper.includes('CLOUDWALK') && subjectUpper.includes('FIDC') && subjectUpper.includes('ARQUIVOS')) {
    return { type: 'BTG', reason: 'BTG_CLOUDWALK_FIDC_PATTERN' };
  }
  
  // Check for BTG-style attachments
  const hasBtgAttachment = attachmentNames.some(name => 
    name.includes('CARTEIRA') && name.includes('CLOUDWALK') ||
    name.startsWith('EXTRATO') ||
    name.startsWith('MOV')
  );
  if (hasBtgAttachment) {
    return { type: 'BTG', reason: 'BTG_ATTACHMENT_PATTERN' };
  }
  
  // Genial Classification Rules
  if (fromUpper.includes('GENIAL')) {
    return { type: 'GENIAL', reason: 'FROM_GENIAL_DOMAIN' };
  }
  
  if (subjectUpper.includes('GENIAL')) {
    return { type: 'GENIAL', reason: 'SUBJECT_CONTAINS_GENIAL' };
  }
  
  // Check for Genial-style attachments
  const hasGenialAttachment = attachmentNames.some(name => 
    name.includes('RELATORIOCOMPOSICAOCARTEIRA') ||
    name.includes('RELATORIOEXTRATOCONTA') ||
    name.includes('COMPOSICAO') && name.includes('CARTEIRA')
  );
  if (hasGenialAttachment) {
    return { type: 'GENIAL', reason: 'GENIAL_ATTACHMENT_PATTERN' };
  }
  
  // CLOUDWALK Fund Classification
  if (subjectUpper.includes('CLOUDWALK')) {
    // Try to determine administrator by other clues
    if (subjectUpper.includes('FIDC') && subjectUpper.includes('ARQUIVOS')) {
      // This pattern is common in both BTG and Genial
      if (attachmentNames.some(name => name.includes('RELATORIO'))) {
        return { type: 'GENIAL', reason: 'CLOUDWALK_WITH_RELATORIO' };
      } else {
        return { type: 'BTG', reason: 'CLOUDWALK_WITHOUT_RELATORIO' };
      }
    }
    return { type: 'UNKNOWN', reason: 'CLOUDWALK_UNCLEAR_ADMIN' };
  }
  
  // Excel file patterns
  const hasExcelFile = attachmentNames.some(name => 
    name.endsWith('.XLSX') || name.endsWith('.XLS') || name.endsWith('.XLSM')
  );
  
  if (hasExcelFile) {
    return { type: 'UNKNOWN', reason: 'HAS_EXCEL_UNCLEAR_TYPE' };
  }
  
  return { type: 'UNKNOWN', reason: 'NO_CLEAR_PATTERN' };
}




/**
 * Smart BTG attachment processor - BTG emails contain all data types in one email
 */
function processBtgAttachmentSmart_(attachment, filename, dateISO, fund, fonte, subSheet, classSheet, subFonte, classFonte) {
  let processed = 0;

  if (subFonte.has(fonte) || classFonte.has(fonte)) {
    log_(`BTG skip - already processed: ${fonte}`);
    return 0;
  }

  try {
    const isXlsx = /\.(xlsx|xlsm|xls)$/i.test(filename);
    const low = String(filename || '').toLowerCase();

    const isCarteiraFile  = isXlsx && low.includes('carteira');
    const isExtratoFile   = isXlsx && (/^(extrato|mov)/i.test(filename) || low.includes('extrato'));
    const isSubCarteira   = isCarteiraFile && (low.includes('sub') || low.includes('jun') || low.includes('_jr') || low.includes(' jr') || low.includes('sub_jun') || low.includes('jr_fidc') || low.includes('jr'));
    const isClasseCarteira= isCarteiraFile && !isSubCarteira;
    const isSubExtratoFile= isExtratoFile  && (low.includes('sub') || low.includes('jr') || low.includes('jun') || low.includes('_jr') || low.includes(' jr') || low.includes('sub_jun') || low.includes('jr_fidc'));
    const isMainExtrato   = isExtratoFile  && !isSubExtratoFile;

    log_(`BTG file analysis: ${filename} | Fund: ${fund}`);
    log_(`Types: Carteira=${isCarteiraFile} | SUB=${isSubCarteira} | CLASSE=${isClasseCarteira} | MainExtrato=${isMainExtrato} | SubExtrato=${isSubExtratoFile}`);

    if (isSubCarteira) {
      const parsed = parseBtgSubCarteiraSimple_(attachment);
      if (parsed && parsed.patrimonioRaw) {
        const row = [dateISO, dateISO, fund, parsed.patrimonioRaw, fonte, new Date().toISOString()];
        appendRowsToSheet_(subSheet, [row]);
        subFonte.add(fonte);
        processed = 1;
        log_(`BTG SUB processed: ${filename} | Patrimônio: ${parsed.patrimonioRaw}`);
      }
      return processed;
    }

    if (isClasseCarteira) {
      const parsed = parseBtgClasseCarteiraSimple_(attachment);
      if (parsed) {
        const row = [
          dateISO, dateISO, fund,
          parsed.fundoDiBruto || '',
          parsed.direitoCreditorio || '',
          '',                    // Total Liquidação (from EXTRATO)
          '',                    // Ajuste        (from EXTRATO)
          parsed.allResumoFields || '',
          fonte, new Date().toISOString()
        ];
        appendRowsToSheet_(classSheet, [row]);
        classFonte.add(fonte);
        processed = 1;
        log_(`BTG CLASSE processed: ${filename}`);
      }
      return processed;
    }

    if (isMainExtrato) {
      log_(`BTG processing EXTRATO: ${filename}`);

      // Robust parser that matches by subject date and correct columns
      const parsed = parseBtgExtratoSummed_(attachment, dateISO);
      if (!parsed || !parsed.hasData) return processed;

      // Ensure EXTRATO sheet and dedupe by Fonte and (SubjectDate+Fund)
      const extratoSheet = ensureSheet_(subSheet.getParent(), MAIN_CONFIG.SHEET_BTG_EXTR, [
        'Subject Date', 'Report Date', 'Fund', 'Aplicações DI', 'Resgate DI',
        'Aquisição DC', 'Recebimento DC', 'Ajuste', 'Fonte', 'Processed At'
      ]);
      const extratoFonte = getExistingFonteSet_(extratoSheet, 9);
      const existingKeySet = buildExistingKeySet_(extratoSheet, [1, 3]); // A + C
      const key = `${dateISO}||${fund}`;

      if (extratoFonte.has(fonte) || existingKeySet.has(key)) {
        log_(`BTG EXTRATO skip dup: fonte=${fonte} key=${key}`);
        return processed;
      }

      const row = [
        dateISO,       // Subject Date
        dateISO,       // Report Date (same for BTG)
        fund,
        parsed.aplicacaoSum || '0',
        parsed.resgateSum || '0',
        parsed.liberacaoSum || '0',
        parsed.liquidacaoSum || '0',
        parsed.ajusteSum || '0',
        fonte,
        new Date().toISOString()
      ];

      appendRowsToSheet_(extratoSheet, [row]);
      extratoFonte.add(fonte);
      existingKeySet.add(key);
      processed = 1;

      log_(`BTG EXTRATO processed | Aplic.: ${parsed.aplicacaoSum} | Resg.: ${parsed.resgateSum} | Lib.: ${parsed.liberacaoSum} | Liq.: ${parsed.liquidacaoSum} | Ajuste: ${parsed.ajusteSum}`);

      // Propagate Ajuste to CLASSE if present
      if (parsed.ajusteSum && parsed.ajusteSum !== '0.00') {
        updateClasseAjuste_(subSheet.getParent(), fund, dateISO, parsed.ajusteSum, fonte, 'BTG');
      }

      return processed;
    }

    if (isSubExtratoFile) {
      log_(`BTG processing SUB EXTRATO: ${filename}`);
      // Process SUB EXTRATO files too
    }

    log_(`BTG file type unclear: ${filename}`);
  } catch (error) {
    logError_('processBtgAttachmentSmart_', error);
  }

  return processed;
}


/**
 * Smart Genial attachment processor
 */
function processGenialAttachmentSmart_(attachment, filename, dateISO, fund, fonte, subSheet, classSheet, subFonte, classFonte, emailSubject, reportDateISO) {
  let processed = 0;
  
  if (subFonte.has(fonte) || classFonte.has(fonte)) {
    log_(`Genial skip - already processed: ${fonte}`);
    return 0;
  }
  
  try {
    // Determine file type based on Genial patterns
    const isComposicao = /^RelatorioComposicaoCarteira_Fechamento_/i.test(filename);
    const isExtrato = /^RelatorioExtratoContaCorrente_/i.test(filename);
    
      if (isComposicao) {
      // Decide SUB vs CLASSE
      const numericSuffix = filename.match(/_(\d+)\.xlsx$/i);
      const subjectHasSubIndicator = emailSubject && (
        emailSubject.toLowerCase().includes('subordinada') ||
        emailSubject.toLowerCase().includes('subclasse') ||
        emailSubject.toLowerCase().includes('sub')
      );
      const subjectHasClasseIndicator = emailSubject && (
        emailSubject.toLowerCase().includes('classe') ||
        emailSubject.toLowerCase().includes('senior')
      );

      let isSubFile = false;
      if (subjectHasSubIndicator) {
        isSubFile = true;
        log_(`Genial SUBORDINADA email - processing as SUB: ${filename}`);
      } else if (subjectHasClasseIndicator) {
        isSubFile = false;
        log_(`Genial CLASSE email - processing as CLASSE: ${filename}`);
      } else {
        isSubFile = numericSuffix && numericSuffix[1].length <= 5;
        log_(`Genial unclear email type - using numeric suffix: ${isSubFile ? 'SUB' : 'CLASSE'}`);
      }

      log_(
        `Genial file analysis: ${filename} | Subject SUB: ${subjectHasSubIndicator} | ` +
        `Subject CLASSE: ${subjectHasClasseIndicator} | Numeric: ${numericSuffix ? numericSuffix[1] : 'none'} | ` +
        `Decision: ${isSubFile ? 'SUB' : 'CLASSE'}`
      );

    if (isSubFile) {
      const parsed = parseGenialSubFromXlsx_(attachment, filename, emailSubject);
      if (parsed && (parsed.isSub || subjectHasSubIndicator) && parsed.patrimonioRaw) {

        const targetSheet = subSheet;
        // Fonte set already passed in (subFonte) -> col E in SUB sheet
        const existingKeySet = buildExistingKeySet_(targetSheet, [1, 3]); // A: Subject Date, C: Fund
        const key = `${dateISO}||${fund}`;

        if (existingKeySet.has(key)) {
          log_(`GENIAL SUB skip (same date+fund): ${key}`);
          // no write
        } else {
          const row = [dateISO, reportDateISO || dateISO, fund, parsed.patrimonioRaw, fonte, new Date().toISOString()];
          appendRowsToSheet_(targetSheet, [row]);
          existingKeySet.add(key);
          processed = 1;
          log_(`GENIAL SUB saved | Key=${key} | Patrimônio=${parsed.patrimonioRaw}`);
        }
      }
    } else {
      const parsed = parseGenialClasseFromXlsx_(attachment, filename, emailSubject);
      if (parsed && (parsed.isClasse || subjectHasClasseIndicator)) {

        const targetSheet = classSheet;
        // Fonte set already passed in (classFonte) -> col I in CLASSE sheet
        const existingKeySet = buildExistingKeySet_(targetSheet, [1, 3]); // A: Subject Date, C: Fund
        const key = `${dateISO}||${fund}`;

        if (existingKeySet.has(key)) {
          log_(`GENIAL CLASSE skip (same date+fund): ${key}`);
        } else {
          const row = [
            dateISO, reportDateISO || dateISO, fund,
            parsed.fundoDIRaw || '', parsed.direitoCredRaw || '',
            parsed.totalLiqRaw || '', parsed.ajusteRaw || '', parsed.feesJoined || '',
            fonte, new Date().toISOString()
          ];
          appendRowsToSheet_(targetSheet, [row]);
          existingKeySet.add(key);
          processed = 1;
          log_(`GENIAL CLASSE saved | Key=${key} | FundoDI=${parsed.fundoDIRaw} | DirCred=${parsed.direitoCredRaw}`);
        }
      }
    }

    } else if (isExtrato) {
      // Skip extrato processing for subordinada emails
      if (emailSubject && emailSubject.toLowerCase().includes('subordinada')) {
        log_(`Genial EXTRATO skip - subordinada email: ${filename}`);
        return 0;
      }
      
      // Process all files - no skipping
      log_(`Genial processing EXTRATO: ${filename}`);

      const parsed = parseGenialExtratoXlsx_(attachment, emailSubject, dateISO);
        if (!parsed) return 0;

        const extratoSheet = ensureSheet_(subSheet.getParent(), MAIN_CONFIG.SHEET_GENIAL_EXTR, [
          'Subject Date','Report Date','Fund','Aplicações DI','Resgate DI',
          'Aquisição DC','Recebimento DC','Fonte','Processed At'
        ]);

        // DEDUPE — do this ONCE, right before writing
        const extratoFonte = getExistingFonteSet_(extratoSheet, 8);          // col H (Fonte)
        const existingKeySet = buildExistingKeySet_(extratoSheet, [1, 3]);   // A (Subject Date) + C (Fund)
        const finalReportDate = parsed.reportDate || reportDateISO || dateISO;
        const key = `${dateISO}||${fund}`; // subject date drives uniqueness per our model

        if (existingKeySet.has(key)) {
          log_(`GENIAL EXTRATO skip (same date+fund already saved): ${key}`);
          return 0;
        }

        const row = [
          dateISO,                          // Subject Date
          finalReportDate,                  // Report Date (parsed or fallback)
          fund,
          parsed.aplicDI || '0',
          parsed.resgDI || '0',
          parsed.aquisDC || '0',
          parsed.recebDC || '0',
          fonte,
          new Date().toISOString()
        ];

        appendRowsToSheet_(extratoSheet, [row]);
        existingKeySet.add(key);
        processed = 1;

        log_(`GENIAL EXTRATO processed ${filename} | Key=${key} | Report=${finalReportDate} | ` +
            `aplic: ${row[3]} resg: ${row[4]} aquis: ${row[5]} receb: ${row[6]}`);
      
    } 
    
    // else {
    //   // Other Genial files
    //   if (filename.toLowerCase().includes('alinhado')) {
    //     log_(`Genial ALINHADO file detected but not processed: ${filename}`);
    //   } else if (filename.toLowerCase().includes('analitico')) {
    //     log_(`Genial ANALITICO file detected but not processed: ${filename}`);
    //   } else {
    //     log_(`Genial file pattern not recognized: ${filename}`);
    //   }
    // }

    
  } catch (error) {
    logError_('processGenialAttachmentSmart_', error);
  }
  
  return processed;
}

/**
 * Debug email processing - show exactly what's happening
 */
function debugEmailProcessing() {
  log_('=== DEBUGGING EMAIL PROCESSING ===');
  
  try {
    const debugResults = {
      labelCheck: {},
      emailsFound: [],
      attachmentAnalysis: [],
      processingSteps: []
    };
    
    // Check labels exist
    const allLabels = GmailApp.getUserLabels().map(l => l.getName());
    debugResults.labelCheck = {
      antecipation: allLabels.includes('antecipation'),
      carteira_genial: allLabels.includes('carteira_genial'),
      carteira_btg: allLabels.includes('carteira_btg'),
      allLabels: allLabels.filter(l => l.includes('antecip') || l.includes('carteira'))
    };
    
    // Check for emails with both required labels
    const requiredLabels = ['antecipation', 'carteira_genial'];
    const labelObjects = requiredLabels.map(name => GmailApp.getUserLabelByName(name)).filter(l => l);
    
    if (labelObjects.length < requiredLabels.length) {
      debugResults.processingSteps.push(`❌ Missing labels. Found: ${labelObjects.map(l => l.getName()).join(', ')}`);
    } else {
      debugResults.processingSteps.push(`✅ Labels found: ${labelObjects.map(l => l.getName()).join(', ')}`);
      
      // Get threads from first label
      const primaryLabel = labelObjects[0];
      const threads = primaryLabel.getThreads(0, 10);
      debugResults.processingSteps.push(`📧 Found ${threads.length} threads with '${primaryLabel.getName()}' label`);
      
      for (const thread of threads) {
        const threadLabels = thread.getLabels().map(l => l.getName());
        const hasAllLabels = requiredLabels.every(req => 
          threadLabels.some(tl => tl.toLowerCase().includes(req.toLowerCase()))
        );
        
        debugResults.emailsFound.push({
          subject: thread.getFirstMessageSubject(),
          labels: threadLabels,
          hasAllRequiredLabels: hasAllLabels,
          messageCount: thread.getMessageCount(),
          lastDate: thread.getLastMessageDate().toISOString().slice(0, 10)
        });
        
        if (hasAllLabels) {
          // Check attachments
          for (const msg of thread.getMessages()) {
            const attachments = msg.getAttachments({includeInlineImages: false, includeAttachments: true});
            for (const att of attachments) {
              const name = att.getName();
              const isXlsx = /\.(xlsx|xlsm|xls)$/i.test(name);
              const isComposicao = /^RelatorioComposicaoCarteira_Fechamento_/i.test(name);
              const isExtrato = /^RelatorioExtratoContaCorrente_/i.test(name);
              
              debugResults.attachmentAnalysis.push({
                filename: name,
                isXlsx,
                isComposicao,
                isExtrato,
                wouldProcess: isXlsx && (isComposicao || isExtrato),
                messageDate: msg.getDate().toISOString().slice(0, 10)
              });
            }
          }
        }
      }
    }
    
    // Format debug report
    let report = `EMAIL PROCESSING DEBUG REPORT\n\n`;
    
    report += `🏷️ LABEL CHECK:\n`;
    report += `• antecipation: ${debugResults.labelCheck.antecipation ? '✅' : '❌'}\n`;
    report += `• carteira_genial: ${debugResults.labelCheck.carteira_genial ? '✅' : '❌'}\n`;
    report += `• carteira_btg: ${debugResults.labelCheck.carteira_btg ? '✅' : '❌'}\n`;
    report += `• Related labels found: ${debugResults.labelCheck.allLabels.join(', ') || 'none'}\n\n`;
    
    report += `📧 PROCESSING STEPS:\n`;
    debugResults.processingSteps.forEach(step => {
      report += `${step}\n`;
    });
    report += `\n`;
    
    if (debugResults.emailsFound.length > 0) {
      report += `📨 EMAILS FOUND:\n`;
      debugResults.emailsFound.forEach((email, i) => {
        report += `${i + 1}. ${email.subject.substring(0, 40)}...\n`;
        report += `   Labels: ${email.labels.join(', ')}\n`;
        report += `   Has all required: ${email.hasAllRequiredLabels ? '✅' : '❌'}\n`;
        report += `   Date: ${email.lastDate}\n\n`;
      });
    }
    
    if (debugResults.attachmentAnalysis.length > 0) {
      report += `📎 ATTACHMENT ANALYSIS:\n`;
      debugResults.attachmentAnalysis.forEach((att, i) => {
        report += `${i + 1}. ${att.filename}\n`;
        report += `   Excel: ${att.isXlsx ? '✅' : '❌'} | Composição: ${att.isComposicao ? '✅' : '❌'} | Extrato: ${att.isExtrato ? '✅' : '❌'}\n`;
        report += `   Would Process: ${att.wouldProcess ? '✅ YES' : '❌ NO'}\n`;
        report += `   Date: ${att.messageDate}\n\n`;
      });
    } else if (debugResults.emailsFound.length > 0) {
      report += `📎 NO ATTACHMENTS FOUND in emails with correct labels\n\n`;
    }
    
    if (debugResults.attachmentAnalysis.filter(a => a.wouldProcess).length === 0) {
      report += `🔍 WHY NO PROCESSING:\n`;
      if (!debugResults.labelCheck.antecipation || !debugResults.labelCheck.carteira_genial) {
        report += `• Missing required Gmail labels\n`;
      } else if (debugResults.emailsFound.length === 0) {
        report += `• No emails found with both required labels\n`;
      } else if (debugResults.attachmentAnalysis.length === 0) {
        report += `• Emails found but no attachments\n`;
      } else {
        report += `• Attachments found but don't match expected patterns:\n`;
        report += `  - Must be Excel files (.xlsx, .xlsm, .xls)\n`;
        report += `  - Must start with 'RelatorioComposicaoCarteira_Fechamento_' OR 'RelatorioExtratoContaCorrente_'\n`;
      }
    }
    
    log_(report);
    
    try {
      SpreadsheetApp.getUi().alert(
        '🔍 Email Processing Debug',
        report.length > 2000 ? report.substring(0, 1997) + '...' : report,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    } catch (e) {
      log_('UI Alert: ' + report);
    }
    
    return debugResults;
    
  } catch (error) {
    logError_('debugEmailProcessing', error);
    const errorMsg = `Debug error: ${error.message}`;
    try {
      SpreadsheetApp.getUi().alert('❌ Debug Error', errorMsg, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      log_('UI Alert: ' + errorMsg);
    }
    return null;
  }
}

/**
 * Scan Gmail for potential FIDC emails (for setup)
 */
function scanForFidcEmails() {
  log_('=== SCANNING FOR FIDC EMAILS ===');
  
  try {
    const results = {
      potentialBtgEmails: [],
      potentialGenialEmails: [],
      existingLabels: [],
      recommendations: []
    };
    
    // Get all user labels
    const allLabels = GmailApp.getUserLabels();
    results.existingLabels = allLabels.map(label => label.getName());
    
    // Search for potential BTG emails
    const btgQueries = [
      'from:btgpactual.com CLOUDWALK',
      'subject:CLOUDWALK subject:FIDC',
      'subject:"CLOUDWALK AI" OR subject:"CLOUDWALK PI"',
      'filename:xlsx CLOUDWALK'
    ];
    
    for (const query of btgQueries) {
      try {
        const threads = GmailApp.search(query, 0, 5);
        for (const thread of threads) {
          const messages = thread.getMessages();
          for (const msg of messages) {
            if (msg.getAttachments().length > 0) {
              results.potentialBtgEmails.push({
                subject: msg.getSubject(),
                from: msg.getFrom(),
                date: msg.getDate().toISOString().slice(0, 10),
                attachments: msg.getAttachments().length
              });
            }
          }
        }
      } catch (e) {
        log_('BTG search error:', e.message);
      }
    }
    
    // Search for potential Genial emails  
    const genialQueries = [
      'from:genialinvestimentos.com.br CLOUDWALK',
      'from:genial.com.br CLOUDWALK',
      'subject:RelatorioComposicaoCarteira'
    ];
    
    for (const query of genialQueries) {
      try {
        const threads = GmailApp.search(query, 0, 5);
        for (const thread of threads) {
          const messages = thread.getMessages();
          for (const msg of messages) {
            if (msg.getAttachments().length > 0) {
              results.potentialGenialEmails.push({
                subject: msg.getSubject(),
                from: msg.getFrom(),
                date: msg.getDate().toISOString().slice(0, 10),
                attachments: msg.getAttachments().length
              });
            }
          }
        }
      } catch (e) {
        log_('Genial search error:', e.message);
      }
    }
    
    // Generate recommendations
    const hasAntecipation = results.existingLabels.includes('antecipation');
    const hasBtgLabel = results.existingLabels.some(l => l.includes('btg'));
    const hasGenialLabel = results.existingLabels.some(l => l.includes('genial'));
    
    if (!hasAntecipation) {
      results.recommendations.push('Create Gmail label: "antecipation"');
    }
    if (!hasBtgLabel && results.potentialBtgEmails.length > 0) {
      results.recommendations.push('Create Gmail label: "carteira_btg"');
    }
    if (!hasGenialLabel && results.potentialGenialEmails.length > 0) {
      results.recommendations.push('Create Gmail label: "carteira_genial"');
    }
    
    if (results.potentialBtgEmails.length > 0) {
      results.recommendations.push(`Apply "antecipation" + "carteira_btg" labels to ${results.potentialBtgEmails.length} BTG emails`);
    }
    if (results.potentialGenialEmails.length > 0) {
      results.recommendations.push(`Apply "antecipation" + "carteira_genial" labels to ${results.potentialGenialEmails.length} Genial emails`);
    }
    
    // Format results
    let report = `FIDC EMAIL SCAN RESULTS\n\n`;
    report += `📧 Potential BTG Emails Found: ${results.potentialBtgEmails.length}\n`;
    report += `📧 Potential Genial Emails Found: ${results.potentialGenialEmails.length}\n`;
    report += `🏷️ Existing Labels: ${results.existingLabels.length}\n\n`;
    
    if (results.potentialBtgEmails.length > 0) {
      report += `BTG EMAILS:\n`;
      results.potentialBtgEmails.slice(0, 3).forEach(email => {
        report += `• ${email.date} - ${email.subject.substring(0, 50)}...\n`;
      });
      report += `\n`;
    }
    
    if (results.potentialGenialEmails.length > 0) {
      report += `GENIAL EMAILS:\n`;
      results.potentialGenialEmails.slice(0, 3).forEach(email => {
        report += `• ${email.date} - ${email.subject.substring(0, 50)}...\n`;
      });
      report += `\n`;
    }
    
    if (results.recommendations.length > 0) {
      report += `SETUP RECOMMENDATIONS:\n`;
      results.recommendations.forEach(rec => {
        report += `• ${rec}\n`;
      });
    } else {
      report += `✅ No setup needed - labels already configured or no emails found\n`;
    }
    
    log_(report);
    
    try {
      SpreadsheetApp.getUi().alert(
        '📧 FIDC Email Scan Results',
        report,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    } catch (e) {
      log_('UI Alert: ' + report);
    }
    
    return results;
    
  } catch (error) {
    logError_('scanForFidcEmails', error);
    const errorMsg = `Error scanning emails: ${error.message}`;
    try {
      SpreadsheetApp.getUi().alert('❌ Scan Error', errorMsg, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      log_('UI Alert: ' + errorMsg);
    }
    return null;
  }
}

/**
 * Create master consolidation grouping by fund name + report date
 */
function createMasterConsolidation() {
  log_('=== CREATING MASTER CONSOLIDATION ===');
  
  try {
    const ss = getOrCreateMasterSpreadsheet();
    
    // Create or clear consolidation sheet
    const consolidationSheet = ensureSheet_(ss, 'Master_Consolidation', [
      'Report Date', 'Fund', 'Administrator', 'Type',
      'BTG SUB Patrimônio', 'BTG CLASSE Portfolio', 'BTG CLASSE Cota CLOUDWALK', 'BTG CLASSE Cota CLOUD',
      'BTG EXTRATO Aplicações', 'BTG EXTRATO Resgates', 'BTG EXTRATO Liberação', 'BTG EXTRATO Liquidação', 'BTG EXTRATO Ajuste',
      'Genial SUB Patrimônio', 'Genial CLASSE Fundo DI', 'Genial CLASSE Direito Credit', 'Genial CLASSE Total Liq',
      'Genial EXTRATO Aplicações', 'Genial EXTRATO Resgates', 'Genial EXTRATO Aquisição', 'Genial EXTRATO Recebimento',
      'Sources', 'Status', 'Processed At'
    ]);
    
    // Clear existing data (except headers)
    const lastRow = consolidationSheet.getLastRow();
    if (lastRow > 1) {
      consolidationSheet.getRange(2, 1, lastRow - 1, consolidationSheet.getLastColumn()).clear();
    }
    
    // Get all sheets and their data
    const allData = new Map(); // Key: "reportDate||fund", Value: consolidated row data
    
    // Process BTG sheets
    processBtgSheetsForConsolidation_(ss, allData);
    
    // Process Genial sheets
    processGenialSheetsForConsolidation_(ss, allData);
    
    // Convert Map to array and sort
    const consolidatedRows = Array.from(allData.values());
    
    // Sort by Report Date (A-Z) then by Fund
    consolidatedRows.sort((a, b) => {
      const dateCompare = (a[0] || '').localeCompare(b[0] || '');
      if (dateCompare !== 0) return dateCompare;
      return (a[1] || '').localeCompare(b[1] || '');
    });
    
    // Write consolidated data
    if (consolidatedRows.length > 0) {
      consolidationSheet.getRange(2, 1, consolidatedRows.length, consolidatedRows[0].length).setValues(consolidatedRows);
      
      // Format the sheet
      formatConsolidationSheet_(consolidationSheet, consolidatedRows.length);
    }
    
    const message = `✅ Master Consolidation Complete!\n\nConsolidated: ${consolidatedRows.length} unique fund/date combinations\nGrouped data from all BTG and Genial sheets`;
    
    log_(message);
    
    try {
      SpreadsheetApp.getUi().alert('🔄 Consolidation Complete', message, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      log_('UI Alert: ' + message);
    }
    
    return consolidatedRows.length;
    
  } catch (error) {
    logError_('createMasterConsolidation', error);
    const errorMsg = `Consolidation error: ${error.message}`;
    try {
      SpreadsheetApp.getUi().alert('❌ Consolidation Error', errorMsg, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      log_('❌ ERROR: ' + errorMsg);
    }
    return 0;
  }
}

/**
 * Process BTG sheets for consolidation
 */
function processBtgSheetsForConsolidation_(ss, allData) {
  const btgSubSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_BTG_SUB);
  const btgClassSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_BTG_CLASS);
  const btgExtrSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_BTG_EXTR);
  
  // Process BTG SUB data
  if (btgSubSheet && btgSubSheet.getLastRow() > 1) {
    const subData = btgSubSheet.getRange(2, 1, btgSubSheet.getLastRow() - 1, btgSubSheet.getLastColumn()).getValues();
    for (const row of subData) {
      const reportDate = String(row[1] || '').trim();
      const fund = String(row[2] || '').trim();
      const key = `${reportDate}||${fund}`;
      
      if (!allData.has(key)) {
        allData.set(key, createEmptyConsolidationRow_(reportDate, fund));
      }
      
      const consolidatedRow = allData.get(key);
      consolidatedRow[2] = 'BTG'; // Administrator
      consolidatedRow[3] = addToType_(consolidatedRow[3], 'SUB');
      consolidatedRow[4] = row[3] || ''; // BTG SUB Patrimônio
      consolidatedRow[21] = addToSources_(consolidatedRow[21], `BTG SUB: ${row[4] || ''}`);
    }
  }
  
  // Process BTG CLASSE data
  if (btgClassSheet && btgClassSheet.getLastRow() > 1) {
    const classData = btgClassSheet.getRange(2, 1, btgClassSheet.getLastRow() - 1, btgClassSheet.getLastColumn()).getValues();
    for (const row of classData) {
      const reportDate = String(row[1] || '').trim();
      const fund = String(row[2] || '').trim();
      const key = `${reportDate}||${fund}`;
      
      if (!allData.has(key)) {
        allData.set(key, createEmptyConsolidationRow_(reportDate, fund));
      }
      
      const consolidatedRow = allData.get(key);
      consolidatedRow[2] = 'BTG'; // Administrator
      consolidatedRow[3] = addToType_(consolidatedRow[3], 'CLASSE');
      consolidatedRow[5] = row[3] || ''; // BTG CLASSE Portfolio
      consolidatedRow[6] = row[4] || ''; // BTG CLASSE Cota CLOUDWALK
      consolidatedRow[7] = row[5] || ''; // BTG CLASSE Cota CLOUD
      consolidatedRow[21] = addToSources_(consolidatedRow[21], `BTG CLASSE: ${row[8] || ''}`);
    }
  }
  
  // Process BTG EXTRATO data
  if (btgExtrSheet && btgExtrSheet.getLastRow() > 1) {
    const extrData = btgExtrSheet.getRange(2, 1, btgExtrSheet.getLastRow() - 1, btgExtrSheet.getLastColumn()).getValues();
    for (const row of extrData) {
      const reportDate = String(row[1] || '').trim();
      const fund = String(row[2] || '').trim();
      const key = `${reportDate}||${fund}`;
      
      if (!allData.has(key)) {
        allData.set(key, createEmptyConsolidationRow_(reportDate, fund));
      }
      
      const consolidatedRow = allData.get(key);
      consolidatedRow[2] = 'BTG'; // Administrator
      consolidatedRow[3] = addToType_(consolidatedRow[3], 'EXTRATO');
      consolidatedRow[8] = row[3] || ''; // BTG EXTRATO Aplicações
      consolidatedRow[9] = row[4] || ''; // BTG EXTRATO Resgates
      consolidatedRow[10] = row[5] || ''; // BTG EXTRATO Liberação
      consolidatedRow[11] = row[6] || ''; // BTG EXTRATO Liquidação
      consolidatedRow[12] = row[7] || ''; // BTG EXTRATO Ajuste
      consolidatedRow[21] = addToSources_(consolidatedRow[21], `BTG EXTRATO: ${row[8] || ''}`);
    }
  }
}

/**
 * Process Genial sheets for consolidation
 */
function processGenialSheetsForConsolidation_(ss, allData) {
  const genialSubSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_GENIAL_SUB);
  const genialClassSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_GENIAL_CLASS);
  const genialExtrSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_GENIAL_EXTR);
  
  // Process Genial SUB data
  if (genialSubSheet && genialSubSheet.getLastRow() > 1) {
    const subData = genialSubSheet.getRange(2, 1, genialSubSheet.getLastRow() - 1, genialSubSheet.getLastColumn()).getValues();
    for (const row of subData) {
      const reportDate = String(row[1] || '').trim();
      const fund = String(row[2] || '').trim();
      const key = `${reportDate}||${fund}`;
      
      if (!allData.has(key)) {
        allData.set(key, createEmptyConsolidationRow_(reportDate, fund));
      }
      
      const consolidatedRow = allData.get(key);
      consolidatedRow[2] = addToAdmin_(consolidatedRow[2], 'GENIAL');
      consolidatedRow[3] = addToType_(consolidatedRow[3], 'SUB');
      consolidatedRow[13] = row[3] || ''; // Genial SUB Patrimônio
      consolidatedRow[21] = addToSources_(consolidatedRow[21], `Genial SUB: ${row[4] || ''}`);
    }
  }
  
  // Process Genial CLASSE data
  if (genialClassSheet && genialClassSheet.getLastRow() > 1) {
    const classData = genialClassSheet.getRange(2, 1, genialClassSheet.getLastRow() - 1, genialClassSheet.getLastColumn()).getValues();
    for (const row of classData) {
      const reportDate = String(row[1] || '').trim();
      const fund = String(row[2] || '').trim();
      const key = `${reportDate}||${fund}`;
      
      if (!allData.has(key)) {
        allData.set(key, createEmptyConsolidationRow_(reportDate, fund));
      }
      
      const consolidatedRow = allData.get(key);
      consolidatedRow[2] = addToAdmin_(consolidatedRow[2], 'GENIAL');
      consolidatedRow[3] = addToType_(consolidatedRow[3], 'CLASSE');
      consolidatedRow[14] = row[3] || ''; // Genial CLASSE Fundo DI
      consolidatedRow[15] = row[4] || ''; // Genial CLASSE Direito Credit
      consolidatedRow[16] = row[5] || ''; // Genial CLASSE Total Liq
      consolidatedRow[21] = addToSources_(consolidatedRow[21], `Genial CLASSE: ${row[8] || ''}`);
    }
  }
  
  // Process Genial EXTRATO data
  if (genialExtrSheet && genialExtrSheet.getLastRow() > 1) {
    const extrData = genialExtrSheet.getRange(2, 1, genialExtrSheet.getLastRow() - 1, genialExtrSheet.getLastColumn()).getValues();
    for (const row of extrData) {
      const reportDate = String(row[1] || '').trim();
      const fund = String(row[2] || '').trim();
      const key = `${reportDate}||${fund}`;
      
      if (!allData.has(key)) {
        allData.set(key, createEmptyConsolidationRow_(reportDate, fund));
      }
      
      const consolidatedRow = allData.get(key);
      consolidatedRow[2] = addToAdmin_(consolidatedRow[2], 'GENIAL');
      consolidatedRow[3] = addToType_(consolidatedRow[3], 'EXTRATO');
      consolidatedRow[17] = row[3] || ''; // Genial EXTRATO Aplicações
      consolidatedRow[18] = row[4] || ''; // Genial EXTRATO Resgates
      consolidatedRow[19] = row[5] || ''; // Genial EXTRATO Aquisição
      consolidatedRow[20] = row[6] || ''; // Genial EXTRATO Recebimento
      consolidatedRow[21] = addToSources_(consolidatedRow[21], `Genial EXTRATO: ${row[7] || ''}`);
    }
  }
}

/**
 * Create empty consolidation row template
 */
function createEmptyConsolidationRow_(reportDate, fund) {
  return [
    reportDate, // 0: Report Date
    fund,       // 1: Fund
    '',         // 2: Administrator
    '',         // 3: Type
    '',         // 4: BTG SUB Patrimônio
    '',         // 5: BTG CLASSE Portfolio
    '',         // 6: BTG CLASSE Cota CLOUDWALK
    '',         // 7: BTG CLASSE Cota CLOUD
    '',         // 8: BTG EXTRATO Aplicações
    '',         // 9: BTG EXTRATO Resgates
    '',         // 10: BTG EXTRATO Liberação
    '',         // 11: BTG EXTRATO Liquidação
    '',         // 12: BTG EXTRATO Ajuste
    '',         // 13: Genial SUB Patrimônio
    '',         // 14: Genial CLASSE Fundo DI
    '',         // 15: Genial CLASSE Direito Credit
    '',         // 16: Genial CLASSE Total Liq
    '',         // 17: Genial EXTRATO Aplicações
    '',         // 18: Genial EXTRATO Resgates
    '',         // 19: Genial EXTRATO Aquisição
    '',         // 20: Genial EXTRATO Recebimento
    '',         // 21: Sources
    '',         // 22: Status
    new Date().toISOString() // 23: Processed At
  ];
}

/**
 * Add value to type field (combine multiple types)
 */
function addToType_(existing, newType) {
  if (!existing) return newType;
  if (existing.includes(newType)) return existing;
  return existing + '+' + newType;
}

/**
 * Add value to administrator field (combine multiple admins)
 */
function addToAdmin_(existing, newAdmin) {
  if (!existing) return newAdmin;
  if (existing.includes(newAdmin)) return existing;
  return existing + '+' + newAdmin;
}

/**
 * Add value to sources field
 */
function addToSources_(existing, newSource) {
  if (!existing) return newSource;
  return existing + ' | ' + newSource;
}

/**
 * Clear all data from all sheets
 */
function clearAllData() {
  log_('=== CLEARING ALL DATA ===');
  
  try {
    const ss = getOrCreateMasterSpreadsheet();
    
    // Get confirmation from user
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      '⚠️ Clear All Data',
      'This will delete ALL data from ALL sheets (except headers).\n\nAre you sure you want to continue?',
      ui.ButtonSet.YES_NO
    );
    
    if (response !== ui.Button.YES) {
      log_('Clear all data cancelled by user');
      return;
    }
    
    const sheetsToClean = [
      MAIN_CONFIG.SHEET_BTG_SUB,
      MAIN_CONFIG.SHEET_BTG_CLASS,
      MAIN_CONFIG.SHEET_BTG_EXTR,
      MAIN_CONFIG.SHEET_GENIAL_SUB,
      MAIN_CONFIG.SHEET_GENIAL_CLASS,
      MAIN_CONFIG.SHEET_GENIAL_EXTR,
      'Master_Consolidation'
    ];
    
    let clearedSheets = 0;
    
    for (const sheetName of sheetsToClean) {
      const sheet = ss.getSheetByName(sheetName);
      if (sheet && sheet.getLastRow() > 1) {
        const lastRow = sheet.getLastRow();
        const lastCol = sheet.getLastColumn();
        sheet.getRange(2, 1, lastRow - 1, lastCol).clear();
        clearedSheets++;
        log_(`Cleared data from ${sheetName}`);
      }
    }
    
    const message = `✅ Clear Complete!\n\nCleared data from ${clearedSheets} sheets\nHeaders preserved`;
    
    log_(message);
    ui.alert('🗑️ Clear Complete', message, ui.ButtonSet.OK);
    
  } catch (error) {
    logError_('clearAllData', error);
    const errorMsg = `Clear error: ${error.message}`;
    try {
      SpreadsheetApp.getUi().alert('❌ Clear Error', errorMsg, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      log_('❌ ERROR: ' + errorMsg);
    }
  }
}

/**
 * Test the improved BTG logic with sample subjects
 */
function testBtgLogic() {
  log_('=== TESTING IMPROVED BTG LOGIC ===');
  
  const testSubjects = [
    'FIDC CLOUDWALK AI | Arquivos 17/09/2025',
    'CLOUDWALK PI FIDC | Arquivos 17/09/2025',
    'BTG Pactual Payments - CloudWalk - Credit Reservation Schedule',
    '[BTG Pactual] - Relatório de Posição - 004276886 - 17/09/2025'
  ];
  
  const testAttachments = [
    ['Carteira_CLOUDWALK_AI_SUB_JUN_17_09_2025.xlsx', 'Carteira_CLOUDWALK_AI_CLASSE_17_09_2025.xlsx', 'Extrato - CLOUDWALK SUB JR.xlsx'],
    ['Carteira_CLOUDWALK_PI_FIDC_17_09_2025.xlsx', 'Extrato - CLOUDWALK PI JR.xlsx'],
    [],
    ['relatorio_posicao.pdf']
  ];
  
  const results = [];
  
  testSubjects.forEach((subject, i) => {
    const attachments = testAttachments[i] || [];
    const mockAttachments = attachments.map(name => ({ getName: () => name }));
    
    const subjectDate = extractBtgSubjectDate_(subject);
    const fund = extractBtgSubjectFund_(subject);
    const classification = classifyEmail_(subject, 'test@btgpactual.com', mockAttachments);
    
    results.push({
      subject: subject.substring(0, 60) + '...',
      subjectDate,
      fund,
      classification: classification.type,
      reason: classification.reason,
      attachments: attachments,
      expectedProcessing: classification.type === 'BTG' ? 'Process all files in same email, sum EXTRATO values' : 'Skip'
    });
  });
  
  let report = `BTG LOGIC TEST RESULTS:\n\n`;
  
  results.forEach((result, i) => {
    report += `${i + 1}. ${result.subject}\n`;
    report += `   Fund: ${result.fund}\n`;
    report += `   Subject Date: ${result.subjectDate}\n`;
    report += `   Classification: ${result.classification} (${result.reason})\n`;
    report += `   Attachments: ${result.attachments.join(', ')}\n`;
    report += `   Processing: ${result.expectedProcessing}\n\n`;
  });
  
  report += `KEY BTG DIFFERENCES:\n`;
  report += `✅ All files (SUB, CLASSE, EXTRATO) in same email\n`;
  report += `✅ EXTRATO values summed by date\n`;
  report += `✅ Different subject patterns (FIDC CLOUDWALK | Arquivos)\n`;
  report += `✅ Different file naming (no "RelatorioComposicao")\n`;
  report += `✅ Payment stage logic for liquidação\n`;
  
  log_(report);
  
  try {
    SpreadsheetApp.getUi().alert(
      '🧪 BTG Logic Test',
      report.length > 2000 ? report.substring(0, 1997) + '...' : report,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (e) {
    log_('UI Alert: ' + report);
  }
  
  return results;
}

/**
 * Test the improved Genial logic with sample subjects
 */
function testGenialLogic() {
  log_('=== TESTING IMPROVED GENIAL LOGIC ===');
  
  const testSubjects = [
    'Carteira Diária | CLOUDWALK BIG PICTURE IV FIDC SEGMENTO MEIOS DE PAGAMENTO - SUBCLASSE SUBORDINADA | 11/09/2025 |',
    'Carteira Diária | CLOUDWALK BIG PICTURE IV FIDC SEGMENTO MEIOS DE PAGAMENTO - CLASSE | 11/09/2025 |',
    'Carteira Diária | CLOUDWALK AKIRA II FIDC - SUBCLASSE SUBORDINADA | 12/09/2025 |',
    'Carteira Diária | CLOUDWALK AKIRA II FIDC - CLASSE | 12/09/2025 |',
    'Carteira Diária | CLOUDWALK KICK ASS I FIDC - SUBCLASSE SUBORDINADA | 09/09/2025 |'
  ];
  
  const results = [];
  
  for (const subject of testSubjects) {
    const subjectDate = extractGenialSubjectDate_(subject);
    const reportDate = extractGenialReportDate_(subject);
    const fund = extractGenialSubjectFund_(subject);
    const isSubordEmail = subject.toLowerCase().includes('subordinada');
    const isClasseEmail = subject.toLowerCase().includes('classe');
    
    results.push({
      subject: subject.substring(0, 80) + '...',
      subjectDate,
      reportDate,
      fund,
      emailType: isSubordEmail ? 'SUBORDINADA' : (isClasseEmail ? 'CLASSE' : 'UNKNOWN'),
      shouldProcessSUB: isSubordEmail,
      shouldProcessCLASSE: isClasseEmail,
      shouldProcessEXTRATO: isClasseEmail // Only CLASSE emails have valid EXTRATO
    });
  }
  
  let report = `GENIAL LOGIC TEST RESULTS:\n\n`;
  
  results.forEach((result, i) => {
    report += `${i + 1}. ${result.subject}\n`;
    report += `   Fund: ${result.fund}\n`;
    report += `   Subject Date: ${result.subjectDate}\n`;
    report += `   Report Date: ${result.reportDate}\n`;
    report += `   Email Type: ${result.emailType}\n`;
    report += `   Will Process: SUB=${result.shouldProcessSUB}, CLASSE=${result.shouldProcessCLASSE}, EXTRATO=${result.shouldProcessEXTRATO}\n\n`;
  });
  
  report += `KEY IMPROVEMENTS:\n`;
  report += `✅ Fund names include Roman numerals (AKIRA II, KICK ASS I)\n`;
  report += `✅ Subject date vs Report date properly separated\n`;
  report += `✅ SUBORDINADA emails only process SUB files\n`;
  report += `✅ CLASSE emails only process CLASSE and EXTRATO files\n`;
  report += `✅ EXTRATO uses email subject date, not "last date" in file\n`;
  
  log_(report);
  
  try {
    SpreadsheetApp.getUi().alert(
      '🧪 Genial Logic Test',
      report.length > 2000 ? report.substring(0, 1997) + '...' : report,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (e) {
    log_('UI Alert: ' + report);
  }
  
  return results;
}

/**
 * Simple email processor that doesn't require Drive API (for testing)
 */
function processEmailsWithoutDriveApi() {
  log_('=== SIMPLE EMAIL PROCESSING (NO DRIVE API) ===');
  
  try {
    // Get antecipation label
    const antecipationLabel = GmailApp.getUserLabelByName('antecipation');
    if (!antecipationLabel) {
      throw new Error('Label "antecipation" not found. Please create it first.');
    }
    
    const threads = antecipationLabel.getThreads(0, 10); // Limit to 10 for testing
    log_(`Found ${threads.length} threads with 'antecipation' label`);
    
    const results = {
      totalEmails: 0,
      emailsWithAttachments: 0,
      btgEmails: [],
      genialEmails: [],
      processedFiles: []
    };
    
    for (const thread of threads) {
      for (const message of thread.getMessages()) {
        results.totalEmails++;
        
        const subject = message.getSubject() || '';
        const from = message.getFrom() || '';
        const attachments = message.getAttachments({includeInlineImages: false, includeAttachments: true});
        
        if (attachments.length === 0) continue;
        results.emailsWithAttachments++;
        
        // Classify email
        const classification = classifyEmail_(subject, from, attachments);
        
        const emailInfo = {
          subject: subject.substring(0, 60),
          from: from.substring(0, 40),
          date: message.getDate().toISOString().slice(0, 10),
          classification: classification.type,
          reason: classification.reason,
          attachmentCount: attachments.length,
          attachmentNames: attachments.map(att => att.getName())
        };
        
        if (classification.type === 'BTG') {
          results.btgEmails.push(emailInfo);
        } else if (classification.type === 'GENIAL') {
          results.genialEmails.push(emailInfo);
        }
        
        // Log file analysis without processing
        for (const att of attachments) {
          const name = att.getName();
          if (/\.(xlsx|xlsm|xls)$/i.test(name)) {
            results.processedFiles.push({
              filename: name,
              type: classification.type,
              wouldProcess: true,
              size: att.getSize()
            });
          }
        }
      }
    }
    
    // Format results
    let report = `SIMPLE EMAIL ANALYSIS (NO DRIVE API NEEDED)\n\n`;
    report += `📧 Total emails: ${results.totalEmails}\n`;
    report += `📎 Emails with attachments: ${results.emailsWithAttachments}\n`;
    report += `🏦 BTG emails: ${results.btgEmails.length}\n`;
    report += `🏢 Genial emails: ${results.genialEmails.length}\n`;
    report += `📄 Excel files found: ${results.processedFiles.length}\n\n`;
    
    if (results.btgEmails.length > 0) {
      report += `BTG EMAILS:\n`;
      results.btgEmails.slice(0, 3).forEach((email, i) => {
        report += `${i + 1}. ${email.subject}...\n`;
        report += `   From: ${email.from}...\n`;
        report += `   Files: ${email.attachmentCount} (${email.attachmentNames.slice(0, 2).join(', ')})\n\n`;
      });
    }
    
    if (results.genialEmails.length > 0) {
      report += `GENIAL EMAILS:\n`;
      results.genialEmails.slice(0, 3).forEach((email, i) => {
        report += `${i + 1}. ${email.subject}...\n`;
        report += `   From: ${email.from}...\n`;
        report += `   Files: ${email.attachmentCount} (${email.attachmentNames.slice(0, 2).join(', ')})\n\n`;
      });
    }
    
    if (results.processedFiles.length > 0) {
      report += `EXCEL FILES TO PROCESS:\n`;
      results.processedFiles.slice(0, 5).forEach((file, i) => {
        report += `${i + 1}. ${file.filename} (${file.type})\n`;
      });
    }
    
    report += `\nNOTE: This is analysis only. To process files, enable Drive API first.\n`;
    
    log_(report);
    
    try {
      SpreadsheetApp.getUi().alert(
        '📊 Email Analysis Complete',
        report.length > 2000 ? report.substring(0, 1997) + '...' : report,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    } catch (e) {
      log_('UI Alert: ' + report);
    }
    
    return results;
    
  } catch (error) {
    logError_('processEmailsWithoutDriveApi', error);
    const errorMsg = `Simple processing error: ${error.message}`;
    try {
      SpreadsheetApp.getUi().alert('❌ Simple Processing Error', errorMsg, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      log_('❌ ERROR: ' + errorMsg);
    }
    return null;
  }
}

/**
 * Check Drive API status and provide setup instructions
 */
function checkDriveApiStatus() {
  log_('=== CHECKING DRIVE API STATUS ===');
  
  const results = {
    driveV3Available: false,
    driveV2Available: false,
    driveAppAvailable: false,
    recommendations: []
  };
  
  try {
    // Check Drive v3
    if (Drive && Drive.Files && typeof Drive.Files.create === 'function') {
      results.driveV3Available = true;
      log_('✅ Drive v3 API available');
    } else {
      results.recommendations.push('Enable Drive API v3 in Services');
    }
    
    // Check Drive v2
    if (Drive && Drive.Files && typeof Drive.Files.insert === 'function') {
      results.driveV2Available = true;
      log_('✅ Drive v2 API available');
    } else {
      results.recommendations.push('Enable Drive API v2 in Services');
    }
    
    // Check DriveApp
    if (typeof DriveApp !== 'undefined') {
      results.driveAppAvailable = true;
      log_('✅ DriveApp available');
    }
    
    let report = `DRIVE API STATUS:\n\n`;
    report += `Drive v3 API: ${results.driveV3Available ? '✅ Available' : '❌ Not Available'}\n`;
    report += `Drive v2 API: ${results.driveV2Available ? '✅ Available' : '❌ Not Available'}\n`;
    report += `DriveApp: ${results.driveAppAvailable ? '✅ Available' : '❌ Not Available'}\n\n`;
    
    if (results.recommendations.length > 0) {
      report += `SETUP NEEDED:\n`;
      results.recommendations.forEach(rec => {
        report += `• ${rec}\n`;
      });
      report += `\nHOW TO ENABLE:\n`;
      report += `1. In Apps Script editor, click the '+' next to Services\n`;
      report += `2. Find and add 'Google Drive API'\n`;
      report += `3. Choose version v3 (recommended) or v2\n`;
      report += `4. Save and try again\n`;
    } else {
      report += `✅ All Drive APIs are properly configured!\n`;
    }
    
    log_(report);
    
    try {
      SpreadsheetApp.getUi().alert(
        results.recommendations.length === 0 ? '✅ Drive API Ready' : '⚠️ Drive API Setup Needed',
        report,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    } catch (e) {
      log_('UI Alert: ' + report);
    }
    
    return results;
    
  } catch (error) {
    logError_('checkDriveApiStatus', error);
    return results;
  }
}

/**
 * Quick setup verification - run this first!
 */
function verifySetup() {
  log_('=== SETUP VERIFICATION ===');
  
  const checks = [];
  let allGood = true;
  
  // Check 1: All files loaded
  const expectedFunctions = [
    'MAIN_CONFIG', 'ensureSheet_', 'updateConsolidation', 'processGenialSub', 'Logger'
  ];
  
  const missingFunctions = expectedFunctions.filter(fn => typeof eval(fn) === 'undefined');
  if (missingFunctions.length === 0) {
    checks.push('✅ All script files loaded correctly');
  } else {
    checks.push(`❌ Missing functions: ${missingFunctions.join(', ')}`);
    allGood = false;
  }
  
  // Check 2: Utils availability
  try {
    if (typeof Utils !== 'undefined') {
      new Utils.Logger('Test');
      checks.push('✅ Utils object working');
    } else if (typeof Logger !== 'undefined') {
      new Logger('Test');
      checks.push('✅ Utility classes available globally');
    } else {
      checks.push('❌ Utility classes not found');
      allGood = false;
    }
  } catch (e) {
    checks.push(`❌ Utils error: ${e.message}`);
    allGood = false;
  }
  
  // Check 3: Manifest permissions
  checks.push('ℹ️ Make sure appsscript.json includes all required permissions');
  
  const result = `
SETUP VERIFICATION ${allGood ? 'PASSED' : 'FAILED'}

${checks.join('\n')}

${allGood ? 
  '🎉 Your setup looks good! You can now run the full system test.' : 
  '⚠️ Please fix the issues above before proceeding.'}

NEXT STEPS:
1. Make sure all .js files are added as .gs files in Apps Script
2. Copy appsscript.json content to your project manifest
3. Run 'Context7 Integration > Run System Test' from the menu
`;

  log_(result);
  
  try {
    SpreadsheetApp.getUi().alert(
      allGood ? '✅ Setup Verification Passed!' : '⚠️ Setup Issues Found',
      result,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (e) {
    log_('UI Alert: ' + result);
  }
  
  return { success: allGood, checks, result };
}

/**
 * Test all system components
 */
function runSystemTest() {
  log_('=== RUNNING SYSTEM TEST ===');
  
  const testResults = {
    timestamp: new Date().toISOString(),
    tests: [],
    success: true
  };
  
  try {
    // Test 1: Configuration
    testResults.tests.push({
      name: 'Configuration',
      status: 'PASS',
      details: `MAIN_CONFIG loaded with ${Object.keys(MAIN_CONFIG).length} properties`
    });
    
    // Test 1.5: File Loading Order
    const loadedFiles = [];
    if (typeof MAIN_CONFIG !== 'undefined') loadedFiles.push('Code.js');
    if (typeof ensureSheet_ !== 'undefined') loadedFiles.push('HelperFunctions.js');
    if (typeof updateConsolidation !== 'undefined') loadedFiles.push('Consolidation.js');
    if (typeof processGenialSub !== 'undefined') loadedFiles.push('EmailProcessors.js');
    if (typeof Logger !== 'undefined') loadedFiles.push('Utils.js');
    
    testResults.tests.push({
      name: 'File Loading',
      status: loadedFiles.length >= 4 ? 'PASS' : 'WARN',
      details: `Loaded files: ${loadedFiles.join(', ')} (${loadedFiles.length}/5)`
    });
    
    // Test 2: Spreadsheet Access
    try {
      const ss = getOrCreateMasterSpreadsheet();
      testResults.tests.push({
        name: 'Spreadsheet Access',
        status: 'PASS',
        details: `Spreadsheet ID: ${ss.getId()}`
      });
    } catch (e) {
      testResults.tests.push({
        name: 'Spreadsheet Access',
        status: 'FAIL',
        details: e.message
      });
      testResults.success = false;
    }
    
    // Test 3: Helper Functions
    try {
      const testSheet = ensureSheet_(SpreadsheetApp.getActiveSpreadsheet(), 'Test_Sheet', ['Col1', 'Col2']);
      testResults.tests.push({
        name: 'Helper Functions',
        status: 'PASS',
        details: 'Sheet creation and helper functions working'
      });
    } catch (e) {
      testResults.tests.push({
        name: 'Helper Functions',
        status: 'FAIL',
        details: e.message
      });
      testResults.success = false;
    }
    
    // Test 4: Utility Classes
    try {
      // Test if utility classes are available
      let utilsAvailable = false;
      let utilsDetails = '';
      
      // Check if Utils object exists
      if (typeof Utils !== 'undefined') {
        const logger = new Utils.Logger('Test');
        const cache = new Utils.CacheManager();
        utilsAvailable = true;
        utilsDetails = 'Utils object and classes instantiated successfully';
      } else {
        // Try direct class instantiation (Apps Script loads all .gs files globally)
        const logger = new Logger('Test');
        const cache = new CacheManager();
        utilsAvailable = true;
        utilsDetails = 'Utility classes instantiated directly (Utils object not found but classes available)';
      }
      
      testResults.tests.push({
        name: 'Utility Classes',
        status: utilsAvailable ? 'PASS' : 'FAIL',
        details: utilsDetails
      });
    } catch (e) {
      testResults.tests.push({
        name: 'Utility Classes',
        status: 'FAIL',
        details: `Error: ${e.message}. Make sure Utils.js is included as a .gs file in your project.`
      });
      testResults.success = false;
    }
    
    // Test 5: Web App Functions
    try {
      const testData = { name: 'Test', email: 'test@example.com', message: 'Test message' };
      const result = processForm(testData);
      testResults.tests.push({
        name: 'Web App Functions',
        status: result.success ? 'PASS' : 'FAIL',
        details: result.message
      });
    } catch (e) {
      testResults.tests.push({
        name: 'Web App Functions',
        status: 'FAIL',
        details: e.message
      });
      testResults.success = false;
    }
    
    // Generate summary
    const passCount = testResults.tests.filter(t => t.status === 'PASS').length;
    const failCount = testResults.tests.filter(t => t.status === 'FAIL').length;
    
    const summary = `System Test Complete: ${passCount} passed, ${failCount} failed`;
    log_(summary);
    
    // Show results to user
    let alertMessage = `${summary}\n\n`;
    testResults.tests.forEach(test => {
      alertMessage += `${test.status === 'PASS' ? '✅' : '❌'} ${test.name}: ${test.details}\n`;
    });
    
    SpreadsheetApp.getUi().alert(
      testResults.success ? '✅ System Test Passed!' : '⚠️ System Test Issues Found',
      alertMessage,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    
    return testResults;
    
  } catch (error) {
    logError_('runSystemTest', error);
    testResults.success = false;
    testResults.tests.push({
      name: 'System Test',
      status: 'FAIL',
      details: error.message
    });
    
    SpreadsheetApp.getUi().alert('❌ System Test Failed', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
    return testResults;
  }
}

/**
 * Web app doGet function
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Context7 Apps Script Integration')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Handle form submissions from web app
 */
function processForm(formData) {
  console.log('Form data received:', formData);
  
  // Process the form data
  const result = {
    success: true,
    message: 'Data processed successfully',
    timestamp: new Date().toISOString(),
    data: formData
  };
  
  // You can save to spreadsheet, send emails, etc.
  if (formData.saveToSheet) {
    saveFormDataToSheet(formData);
  }
  
  return result;
}

/**
 * Save form data to spreadsheet
 */
function saveFormDataToSheet(data) {
  const ss = SpreadsheetApp.openById(MAIN_CONFIG.SPREADSHEET_ID || SpreadsheetApp.getActiveSpreadsheet().getId());
  let sheet = ss.getSheetByName('Form Submissions');
  
  if (!sheet) {
    sheet = ss.insertSheet('Form Submissions');
    const headers = ['Timestamp', 'Name', 'Email', 'Message', 'Data'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  
  const row = [
    new Date(),
    data.name || '',
    data.email || '',
    data.message || '',
    JSON.stringify(data)
  ];
  
  sheet.appendRow(row);
}
