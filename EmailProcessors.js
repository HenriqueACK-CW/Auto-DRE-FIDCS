/**
 * Email Processing Helper Functions
 * Contains all email iteration and parsing functions
 */

// ================= GENIAL EMAIL PROCESSING =================
/**
 * Process Genial Subordinada emails
 */
function processGenialSub() {
  log_('=== GENIAL SUBORDINADA START ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  const sheet = ensureSheet_(ss, MAIN_CONFIG.SHEET_GENIAL_SUB, [
    'Subject Date', 'Report Date', 'Fund', 'Patrimônio Fechamento (Subclasse)', 'Fonte', 'Processed At'
  ]);
  
  // dedupe: Subject Date (col A) + Fund (col C)
  const existingKeySet = buildExistingKeySet_(sheet, [1, 3]);

  
  const rows = [];
  let messageCount = 0;
  
  for (const msg of iterGenialMessages_(MAIN_CFG_GENIAL.LABELS_SUB)) {
    messageCount++;
    const subject = msg.getSubject() || '';
    
    // Extract date and fund from subject (Genial pattern)
    const dateISO = extractGenialSubjectDate_(subject);
    const fund = extractGenialSubjectFund_(subject);
    
    if (!dateISO) {
      log_(`GENIAL SUB skip - no date in subject: ${subject}`);
      continue;
    }
    
    if (!fund) {
      log_(`GENIAL SUB WARNING - no fund extracted from subject: ${subject}`);
      // Continue processing anyway with empty fund name
    }
    
    // Check domain filter if enabled
    if (MAIN_CONFIG.USE_DOMAIN_FILTER_GENIAL) {
      const from = msg.getFrom().toLowerCase();
      const validDomain = MAIN_CONFIG.GENIAL_ALLOWED_DOMAINS.some(domain => from.includes(domain));
      if (!validDomain) {
        log_(`GENIAL SUB skip - invalid domain: ${from}`);
        continue;
      }
    }
    
    for (const att of msg.getAttachments({includeInlineImages: false, includeAttachments: true})) {
      const name = att.getName();
      if (!MAIN_CFG_GENIAL.RX_XLSX.test(name)) continue;
      if (!MAIN_CFG_GENIAL.RX_COMPOSICAO.test(name)) continue;
      
      // Process all files as SUB - no skipping
      log_(`GENIAL processing as SUB: ${name}`);
      
      const fonte = `${msg.getDate().toISOString().slice(0, 10)} | ${name}`;
      
      // Extract date from filename as backup
      const reportDate = extractDateFromGenialFilename_(name) || dateISO;
      
      log_(`GENIAL SUB parsing: ${name} | Date: ${reportDate} | Fund: ${fund}`);
      
      try {
        const parsed = parseGenialSubFromXlsx_(att, name, subject);
        if (!parsed || !parsed.patrimonioRaw) continue;

        // Process all files - no validation skipping
        log_(`GENIAL SUB processing file: ${name}`);

       const key = `${dateISO}||${fund}`;
        if (existingKeySet.has(key)) { log_(`GENIAL skip dup ${key}`); continue; }
        
        // Enhanced fonte with temp file ID for debugging
        const enhancedFonte = `${fonte} | TempID: ${parsed.tempFileId || 'N/A'}`;
        
        rows.push([
          dateISO,
          reportDate,
          fund,
          parsed.patrimonioRaw,
          enhancedFonte,
          new Date().toISOString()
        ]);
        existingKeySet.add(key);
        if (MAIN_CONFIG.MARK_AS_READ) msg.markRead();
        
      } catch (error) {
        logError_('GENIAL SUB parsing', error);
      }
    }
  }
  
  if (rows.length > 0) {
    appendRowsToSheet_(sheet, rows);
    log_(`GENIAL SUB appended ${rows.length} rows`);
  }
  
  log_(`GENIAL SUB END - Processed ${messageCount} messages, added ${rows.length} rows`);
  return rows.length;
}

/**
 * Process Genial Classe emails
 */
function processGenialClasse() {
  log_('=== GENIAL CLASSE START ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  const sheet = ensureSheet_(ss, MAIN_CONFIG.SHEET_GENIAL_CLASS, [
    'Subject Date', 'Report Date', 'Fund', 'Fundo DI Bruto', 'Direito Creditório', 
    'Total Liquidação', 'Ajuste', 'Fees Detectados', 'Fonte', 'Processed At'
  ]);
  
  const fonteSet = getExistingFonteSet_(sheet, 9);
  // dedupe: Subject Date (col A) + Fund (col C)
  const existingKeySet = buildExistingKeySet_(sheet, [1, 3]);

  const rows = [];
  let messageCount = 0;
  
  for (const msg of iterGenialMessages_(MAIN_CFG_GENIAL.LABELS_CLASS)) {
    messageCount++;
    const subject = msg.getSubject() || '';
    
    const dateISO = extractGenialSubjectDate_(subject);
    const fund = extractGenialSubjectFund_(subject);
    
    if (!dateISO) {
      log_(`GENIAL CLASSE skip - no date in subject: ${subject}`);
      continue;
    }
    
    // Check domain filter if enabled
    if (MAIN_CONFIG.USE_DOMAIN_FILTER_GENIAL) {
      const from = msg.getFrom().toLowerCase();
      const validDomain = MAIN_CONFIG.GENIAL_ALLOWED_DOMAINS.some(domain => from.includes(domain));
      if (!validDomain) {
        log_(`GENIAL CLASSE skip - invalid domain: ${from}`);
        continue;
      }
    }
    
    for (const att of msg.getAttachments({includeInlineImages: false, includeAttachments: true})) {
      const name = att.getName();
      if (!MAIN_CFG_GENIAL.RX_XLSX.test(name)) continue;
      if (!MAIN_CFG_GENIAL.RX_COMPOSICAO.test(name)) continue;
      
      // Process all files - no skipping
      log_(`GENIAL CLASSE processing file: ${name}`);
      
      const fonte = `${msg.getDate().toISOString().slice(0, 10)} | ${name}`;
      
      const reportDate = extractDateFromGenialFilename_(name) || dateISO;
      
      log_(`GENIAL CLASSE parsing: ${name} | Date: ${reportDate} | Fund: ${fund}`);
      
      try {
        const parsed = parseGenialClasseFromXlsx_(att, name, subject);
        if (!parsed || !parsed.isClasse) continue;
        
        const key = `${dateISO}||${fund}`;
        if (existingKeySet.has(key)) { log_(`GENIAL skip dup ${key}`); continue; }
        
        // Enhanced fonte with temp file ID for debugging
        const enhancedFonte = `${fonte} | TempID: ${parsed.tempFileId || 'N/A'}`;
        
        rows.push([
          dateISO,
          reportDate,
          fund,
          parsed.fundoDIRaw || '',
          parsed.direitoCredRaw || '',
          parsed.totalLiqRaw || '',
          parsed.ajusteRaw || '',
          parsed.feesJoined || '',
          enhancedFonte,
          new Date().toISOString()
        ]);
        existingKeySet.add(key);
        if (MAIN_CONFIG.MARK_AS_READ) msg.markRead();
        
      } catch (error) {
        logError_('GENIAL CLASSE parsing', error);
      }
    }
  }
  
  if (rows.length > 0) {
    appendRowsToSheet_(sheet, rows);
    log_(`GENIAL CLASSE appended ${rows.length} rows`);
  }
  
  log_(`GENIAL CLASSE END - Processed ${messageCount} messages, added ${rows.length} rows`);
  return rows.length;
}

/**
 * Process Genial Extrato emails
 */
function processGenialExtrato() {
  log_('=== GENIAL EXTRATO START ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  const sheet = ensureSheet_(ss, MAIN_CONFIG.SHEET_GENIAL_EXTR, [
    'Subject Date', 'Report Date', 'Fund', 'Aplicações DI', 'Resgate DI', 
    'Aquisição DC', 'Recebimento DC', 'Fonte', 'Processed At'
  ]);
  
  const fonteSet = getExistingFonteSet_(sheet, 8);
  // dedupe: Subject Date (col A) + Fund (col C)
  const existingKeySet = buildExistingKeySet_(sheet, [1, 3]);

  const rows = [];
  let messageCount = 0;
  
  for (const msg of iterGenialMessages_(MAIN_CFG_GENIAL.LABELS_EXTR)) {
    messageCount++;
    const subject = msg.getSubject() || '';
    
    const dateISO = extractGenialSubjectDate_(subject);
    const fund = extractGenialSubjectFund_(subject);
    
    if (!dateISO) {
      log_(`GENIAL EXTRATO skip - no date in subject: ${subject}`);
      continue;
    }
    
    // Skip extrato processing for subordinada emails
    if (subject.toLowerCase().includes('subordinada')) {
      log_(`GENIAL EXTRATO skip - subordinada email: ${subject}`);
      continue;
    }
    
    // Check domain filter if enabled
    if (MAIN_CONFIG.USE_DOMAIN_FILTER_GENIAL) {
      const from = msg.getFrom().toLowerCase();
      const validDomain = MAIN_CONFIG.GENIAL_ALLOWED_DOMAINS.some(domain => from.includes(domain));
      if (!validDomain) {
        log_(`GENIAL EXTRATO skip - invalid domain: ${from}`);
        continue;
      }
    }
    
    for (const att of msg.getAttachments({includeInlineImages: false, includeAttachments: true})) {
      const name = att.getName();
      if (!MAIN_CFG_GENIAL.RX_XLSX.test(name)) continue;
      
      // Skip extrato processing for subordinada emails
      if (subject.toLowerCase().includes('subordinada')) {
        log_(`GENIAL EXTRATO skip - subordinada email: ${name}`);
        continue;
      }
      
      // Process all files - no skipping
      log_(`GENIAL EXTRATO processing file: ${name}`);
      
      const fonte = `${msg.getDate().toISOString().slice(0, 10)} | ${name}`;
      
      const reportDate = extractDateFromGenialFilename_(name) || dateISO;
      
      log_(`GENIAL EXTRATO parsing: ${name} | Date: ${reportDate} | Fund: ${fund}`);
      
      try {
        const parsed = parseGenialExtratoXlsx_(att, subject, dateISO);
        if (!parsed) continue;

        const key = `${dateISO}||${fund}`;
        if (existingKeySet.has(key)) { log_(`GENIAL skip dup ${key}`); continue; }
        
        // Enhanced fonte with temp file ID for debugging
        const enhancedFonte = `${fonte} | TempID: ${parsed.tempFileId || 'N/A'}`;
        
        rows.push([
          dateISO,
          reportDate,
          fund,
          parsed.aplicDI || '0',
          parsed.resgDI || '0',
          parsed.aquisDC || '0',
          parsed.recebDC || '0',
          enhancedFonte,
          new Date().toISOString()
        ]);
        existingKeySet.add(key);
        if (MAIN_CONFIG.MARK_AS_READ) msg.markRead();
        
      } catch (error) {
        logError_('GENIAL EXTRATO parsing', error);
      }
    }
  }
  
  if (rows.length > 0) {
    appendRowsToSheet_(sheet, rows);
    log_(`GENIAL EXTRATO appended ${rows.length} rows`);
  }
  
  log_(`GENIAL EXTRATO END - Processed ${messageCount} messages, added ${rows.length} rows`);
  return rows.length;
}

// ================= EMAIL ITERATORS =================
/**
 * Iterate through BTG messages with label validation
 * BTG requires BOTH labels: antecipation AND carteira_btg
 */
function* iterBtgMessages_(labelNames) {
  const uniq = Array.from(new Set(labelNames || []));
  // Calculate cutoff date using calendar days (more robust)
  const now = new Date();
  const cutoff = new Date(now.getFullYear(), now.getMonth(), now.getDate() - (MAIN_CONFIG.LOOKBACK_DAYS || 30));
  cutoff.setHours(0, 0, 0, 0); // Start of day
  const max = Math.min(MAIN_CONFIG.MAX_THREADS_PER_RUN || 150, 500);
  const step = 200;
  let yielded = 0;
  
  log_('BTG iterator started with labels:', uniq);
  
  // For BTG, we need messages that have BOTH required labels
  const requiredLabels = MAIN_CFG_BTG.REQUIRED_LABELS;
  const labelObjects = requiredLabels.map(name => GmailApp.getUserLabelByName(name)).filter(l => l);
  
  if (labelObjects.length < requiredLabels.length) {
    log_('BTG: Missing required labels. Found:', labelObjects.length, 'of', requiredLabels.length);
    return;
  }
  
  // Get threads from the first label
  const primaryLabel = labelObjects[0];
  for (let start = 0; yielded < max; start += step) {
    const threads = primaryLabel.getThreads(start, Math.min(step, max - yielded));
    if (!threads.length) break;
    
    for (const thread of threads) {
      if (thread.getLastMessageDate() < cutoff) {
        start = Infinity;
        break;
      }
      
      // Check if thread has ALL required labels
      const threadLabels = thread.getLabels().map(l => l.getName());
      const hasAllLabels = requiredLabels.every(req => 
        threadLabels.some(tl => tl.toLowerCase().includes(req.toLowerCase()))
      );
      
      if (!hasAllLabels) {
        log_(`BTG thread skip - missing required labels. Has: ${threadLabels.join(', ')}`);
        continue;
      }
      
      for (const msg of thread.getMessages()) {
        yielded++;
        yield msg;
        if (yielded >= max) break;
      }
    }
  }
  
  log_(`BTG iterator yielded ${yielded} messages`);
}

/**
 * Iterate through Genial messages with optional domain filtering
 */
function* iterGenialMessages_(labelNames) {
  const uniq = Array.from(new Set(labelNames || []));
  // Calculate cutoff date using calendar days (more robust)
  const now = new Date();
  const cutoff = new Date(now.getFullYear(), now.getMonth(), now.getDate() - (MAIN_CONFIG.LOOKBACK_DAYS || 30));
  cutoff.setHours(0, 0, 0, 0); // Start of day
  const max = Math.min(MAIN_CONFIG.MAX_THREADS_PER_RUN || 150, 500);  const step = 200;
  let yielded = 0;
  
  log_('GENIAL iterator started with labels:', uniq);
  
  // For Genial, similar label validation but can also filter by domain
  const requiredLabels = MAIN_CFG_GENIAL.REQUIRED_LABELS;
  const labelObjects = requiredLabels.map(name => GmailApp.getUserLabelByName(name)).filter(l => l);
  
  if (labelObjects.length < requiredLabels.length) {
    log_('GENIAL: Missing required labels. Found:', labelObjects.length, 'of', requiredLabels.length);
    return;
  }
  
  const primaryLabel = labelObjects[0];
  for (let start = 0; yielded < max; start += step) {
    const threads = primaryLabel.getThreads(start, Math.min(step, max - yielded));
    if (!threads.length) break;
    
    for (const thread of threads) {
      if (thread.getLastMessageDate() < cutoff) {
        start = Infinity;
        break;
      }
      
      // Check if thread has ALL required labels
      const threadLabels = thread.getLabels().map(l => l.getName());
      const hasAllLabels = requiredLabels.every(req => 
        threadLabels.some(tl => tl.toLowerCase().includes(req.toLowerCase()))
      );
      
      if (!hasAllLabels) {
        log_(`GENIAL thread skip - missing required labels. Has: ${threadLabels.join(', ')}`);
        continue;
      }
      
      for (const msg of thread.getMessages()) {
        // Optional domain filter for Genial
        if (MAIN_CONFIG.USE_DOMAIN_FILTER_GENIAL) {
          const from = msg.getFrom().toLowerCase();
          const validDomain = MAIN_CONFIG.GENIAL_ALLOWED_DOMAINS.some(domain => from.includes(domain));
          if (!validDomain) {
            log_(`GENIAL message skip - invalid domain: ${from}`);
            continue;
          }
        }
        
        yielded++;
        yield msg;
        if (yielded >= max) break;
      }
    }
  }
  
  log_(`GENIAL iterator yielded ${yielded} messages`);
}

// ================= DATE/FUND EXTRACTION FUNCTIONS =================
/**
 * Extract date from BTG email subject (e.g., "FIDC CLOUDWALK AI | Arquivos 16/09/2025")
 */
function extractBtgSubjectDate_(subject) {
  // Try DD/MM/YYYY format first
  let m = subject.match(/\b([0-3]?\d)\/([01]?\d)\/(\d{4})\b/);
  if (m) {
  const pad = n => ('0' + n).slice(-2);
    return `${m[3]}-${pad(m[2])}-${pad(m[1])}`;
  }
  
  // Try YYYY-MM-DD format
  m = subject.match(/\b(\d{4})-([01]?\d)-([0-3]?\d)\b/);
  if (m) {
    const pad = n => ('0' + n).slice(-2);
    return `${m[1]}-${pad(m[2])}-${pad(m[3])}`;
  }
  
  // Try DD.MM format and assume current year
  m = subject.match(/\b([0-3]?\d)\.([01]?\d)\b/);
  if (m) {
    const pad = n => ('0' + n).slice(-2);
    const year = new Date().getFullYear();
    return `${year}-${pad(m[2])}-${pad(m[1])}`;
  }
  
  return '';
}

/**
 * Extract fund from BTG email subject - BTG has different patterns
 */
function extractBtgSubjectFund_(subject) {
  const s = String(subject || '').toUpperCase();
  
  // BTG patterns are different from Genial
  // Look for CLOUDWALK fund patterns
  if (s.includes('CLOUDWALK AI')) return 'AI';
  if (s.includes('CLOUDWALK PI')) return 'PI';
  
  // Extract from BTG specific patterns - more comprehensive
  const patterns = [
    /FIDC\s+CLOUDWALK\s+(AI|PI|BIG\s+PICTURE\s+[IVX]+|KICK\s+ASS\s+[IVX]*|AKIRA\s+[IVX]*)/i,
    /CLOUDWALK\s+(AI|PI|BIG\s+PICTURE\s+[IVX]+|KICK\s+ASS\s+[IVX]*|AKIRA\s+[IVX]*)\s+FIDC/i,
    /CLOUDWALK\s+(AI|PI|BIG\s+PICTURE\s+[IVX]+|KICK\s+ASS\s+[IVX]*|AKIRA\s+[IVX]*)/i,
    // Generic pattern for any fund name
    /CLOUDWALK\s+([A-Z\s]+?)(?:\s+FIDC|\s*\|)/i
  ];
  
  for (const pattern of patterns) {
    const m = s.match(pattern);
    if (m) return m[1].toUpperCase().trim();
  }
  
  return '';
}

/**
 * Extract date from Genial email subject
 */
function extractGenialSubjectDate_(subject) {
  // Try DD/MM/YYYY format first
  let m = subject.match(/\b([0-3]?\d)\/([01]?\d)\/(\d{4})\b/);
  if (m) {
  const pad = n => ('0' + n).slice(-2);
  return `${m[3]}-${pad(m[2])}-${pad(m[1])}`;
  }
  
  // Try YYYY-MM-DD format
  m = subject.match(/\b(\d{4})-([01]?\d)-([0-3]?\d)\b/);
  if (m) {
    const pad = n => ('0' + n).slice(-2);
    return `${m[1]}-${pad(m[2])}-${pad(m[3])}`;
  }
  
  // Try DD.MM format and assume current year
  m = subject.match(/\b([0-3]?\d)\.([01]?\d)\b/);
  if (m) {
    const pad = n => ('0' + n).slice(-2);
    const year = new Date().getFullYear();
    return `${year}-${pad(m[2])}-${pad(m[1])}`;
  }
  
  // Try to extract from patterns like "16.09" or "16/09"
  m = subject.match(/\b([0-3]?\d)[\.\/]([01]?\d)\b/);
  if (m) {
    const pad = n => ('0' + n).slice(-2);
    const year = new Date().getFullYear();
    return `${year}-${pad(m[2])}-${pad(m[1])}`;
  }
  
  return '';
}

/**
 * Extract fund from Genial email subject
 */
function extractGenialSubjectFund_(subject) {
  const s = String(subject || '').toUpperCase();
  
  // Check for specific fund names with SUB/JUN indicators
  if (s.includes('CLOUDWALK AI') && (s.includes('SUB') || s.includes('JUN'))) return 'AI SUB JUN';
  if (s.includes('CLOUDWALK PI') && (s.includes('SUB') || s.includes('JUN'))) return 'PI SUB JUN';
  
  // Standard fund names with proper Roman numerals - ORDER MATTERS!
  if (s.includes('CLOUDWALK PI')) return 'PI';
  if (s.includes('CLOUDWALK AI')) return 'AI';
  if (s.includes('BIG PICTURE IV')) return 'BIG PICTURE IV';
  if (s.includes('BIG PICTURE III')) return 'BIG PICTURE III';
  if (s.includes('BIG PICTURE II')) return 'BIG PICTURE II';
  if (s.includes('BIG PICTURE I')) return 'BIG PICTURE I';
  if (s.includes('KICK ASS I')) return 'KICK ASS I';
  if (s.includes('AKIRA II')) return 'AKIRA II';
  if (s.includes('AKIRA I')) return 'AKIRA I';
  
  // Handle generic patterns that might miss Roman numerals
  if (s.includes('KICK ASS') && !s.includes('I')) return 'KICK ASS I'; // Default to I
  if (s.includes('AKIRA') && !s.includes('I')) return 'AKIRA II'; // Default to II based on your data
  
  // Fallback: extract between CLOUDWALK and FIDC (more flexible)
  const m = s.match(/CLOUDWALK\s+([^|]+?)(?:\s+FIDC|\s*\|)/);
  if (m) return m[1].trim();
  
  // Additional fallback: look for any pattern after CLOUDWALK
  const m2 = s.match(/CLOUDWALK\s+([A-Z\s]+?)(?:\s+FIDC|\s*\||\s*-\s*SUBCLASSE|\s*-\s*CLASSE)/);
  if (m2) return m2[1].trim();
  
  // Last resort: extract everything after CLOUDWALK until next major separator
  const m3 = s.match(/CLOUDWALK\s+([^|]+)/);
  if (m3) return m3[1].trim();
  
  return '';
}

/**
 * Extract date from Genial filename (e.g., RelatorioComposicaoCarteira_Fechamento_2025-09-15_881039.xlsx)
 */
function extractDateFromGenialFilename_(filename) {
  const m = filename.match(/(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return '';
  return `${m[1]}-${m[2]}-${m[3]}`;
}

/**
 * Extract report date from Genial email subject (different from email date)
 * Handles patterns like "| 11/09/2025 |" in subject
 */
function extractGenialReportDate_(subject) {
  // Look for date patterns in the middle of subject (report date)
  const patterns = [
    /\|\s*([0-3]?\d)\/([01]?\d)\/(\d{4})\s*\|/, // | DD/MM/YYYY |
    /\-\s*([0-3]?\d)\/([01]?\d)\/(\d{4})\s*\-/, // - DD/MM/YYYY -
    /\s([0-3]?\d)\/([01]?\d)\/(\d{4})\s/, // DD/MM/YYYY in middle
  ];
  
  for (const pattern of patterns) {
    const m = subject.match(pattern);
    if (m) {
      const pad = n => ('0' + n).slice(-2);
      return `${m[3]}-${pad(m[2])}-${pad(m[1])}`;
    }
  }
  
  // Fallback to regular date extraction
  return extractGenialSubjectDate_(subject);
}

// ================= XLSX PARSING FUNCTIONS =================
/**
 * Parse BTG SUB Carteira (simplified) - only extract patrimônio
 */
function parseBtgSubCarteiraSimple_(attachment) {
  const file = importXlsxToSheetFile_(attachment);
  if (!file || !file.id) return null;
  
  try {
    const sh = SpreadsheetApp.openById(file.id).getSheets()[0];
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    const vals = sh.getDataRange().getDisplayValues();
    
    // Look for PATRIMÔNIO value - simple search
    for (let r = 0; r < vals.length; r++) {
      const a = norm_(vals[r][0] || '');
      if (a.includes('PATRIMONIO')) {
        const patrimonioRaw = String(vals[r + 1] && vals[r + 1][0] || '').trim();
        if (patrimonioRaw) {
          log_('BTG SUB found PATRIMÔNIO at row', r + 1, ':', patrimonioRaw);
          return { patrimonioRaw };
        }
        break;
      }
    }
    
    log_('BTG SUB no PATRIMÔNIO found');
    return null;
  } finally {
    trashFile_(file.id);
  }
}

/**
 * Parse BTG CLASSE Carteira (simplified) - extract from Resumo section
 */
function parseBtgClasseCarteiraSimple_(attachment) {
  const file = importXlsxToSheetFile_(attachment);
  if (!file || !file.id) return null;
  
  try {
    const sh = SpreadsheetApp.openById(file.id).getSheets()[0];
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    const vals = sh.getDataRange().getDisplayValues();
    
    // Look for "Resumo" section
    let resumoStartRow = -1;
    for (let r = 0; r < vals.length; r++) {
      const a = norm_(vals[r][0] || '');
      if (a.includes('RESUMO')) {
        resumoStartRow = r;
        log_('BTG CLASSE found RESUMO section at row', r + 1);
        break;
      }
    }
    
    if (resumoStartRow < 0) {
      log_('BTG CLASSE no RESUMO section found');
      return null;
    }
    
    // Extract values below Resumo section
    const resumoData = {};
    let direitoCreditorio = '', fundoDiBruto = '';
    
    // Start from row after RESUMO header and read until empty cell
    log_('BTG CLASSE scanning resumo data starting from row', resumoStartRow + 2);
    
    for (let r = resumoStartRow + 1; r < Math.min(resumoStartRow + 30, vals.length); r++) {
      const nameCol = String(vals[r][0] || '').trim(); // Column A - value names
      
      // Stop if we hit an empty name cell
      if (!nameCol) {
        log_('BTG CLASSE resumo scan stopped at empty row', r + 1);
        break;
      }
      
      // Debug: show what we're scanning
      const rowSample = [];
      for (let c = 0; c <= 6; c++) {
        const cellValue = String(vals[r][c] || '').trim();
        if (cellValue) {
          rowSample.push(`${String.fromCharCode(65 + c)}:${cellValue.substring(0, 15)}`);
        }
      }
      log_('BTG CLASSE row', r + 1, ':', rowSample.join(' | '));
      
      // Look for numeric value in the same row (try columns B, C, D, E, F, G)
      let numericValue = '';
      for (let c = 1; c <= 6; c++) {
        const cellValue = String(vals[r][c] || '').trim();
        if (cellValue && /[\d.,()-]/.test(cellValue) && cellValue !== '0' && cellValue !== '-') {
          numericValue = cellValue;
          log_('BTG CLASSE found value in column', String.fromCharCode(65 + c), ':', cellValue);
          break;
        }
      }
      
      if (!numericValue) continue;
      
      const nameUpper = norm_(nameCol);
      
      // Map specific fields based on context file patterns
      if ((nameUpper.includes('DIREITO') && nameUpper.includes('CREDITORIO')) || 
          (nameUpper.includes('DIREITOS') && nameUpper.includes('CREDITORIOS')) ||
          nameUpper.includes('RECEBIVEIS')) {
        direitoCreditorio = numericValue;
        log_('BTG CLASSE found Direito Creditório/Recebíveis:', numericValue);
      }
      else if (nameUpper.includes('COMPROMISSADAS') || 
               nameUpper.includes('OPERACAO') ||
               (nameUpper.includes('PORTFOLIO') && nameUpper.includes('INV')) ||
               (nameUpper.includes('FUNDO') && nameUpper.includes('DI'))) {
        fundoDiBruto = numericValue;
        log_('BTG CLASSE found Fundo DI Bruto (Compromissadas/Portfolio):', numericValue);
      }
      else if (nameUpper.includes('TOTAL') && nameUpper.includes('LIQUIDACAO')) {
        // Store Total Liquidação if found
        resumoData['Total Liquidação'] = numericValue;
        log_('BTG CLASSE found Total Liquidação:', numericValue);
      }
      else if (nameUpper.includes('DESPESA')) {
        // Store Despesas if found
        resumoData['Despesas'] = numericValue;
        log_('BTG CLASSE found Despesas:', numericValue);
      }
      
      // Store all resumo data
      resumoData[nameCol] = numericValue;
      log_('BTG CLASSE resumo field:', nameCol, '→', numericValue);
    }
    
    const allResumoFields = Object.keys(resumoData).map(key => {
      return `${key}: ${resumoData[key]}`;
    }).join(' | ');
    
    log_('BTG CLASSE extracted', Object.keys(resumoData).length, 'resumo fields');
    
    return {
      direitoCreditorio,
      fundoDiBruto,
      resumoData,
      allResumoFields
    };
  } finally {
    trashFile_(file.id);
  }
}

/**
 * Parse BTG Carteira Complete - extracts both SUB and CLASSE data from same file
 */
function parseBtgCarteiraComplete_(attachment, fund, emailDate) {
  const file = importXlsxToSheetFile_(attachment);
  if (!file || !file.id) return null;
  
  try {
    const sh = SpreadsheetApp.openById(file.id).getSheets()[0];
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    const vals = sh.getDataRange().getDisplayValues();
    
    const result = {
      subData: null,
      classeData: null
    };
    
    // Look for PATRIMÔNIO (SUB data)
    for (let r = 0; r < vals.length; r++) {
      const a = norm_(vals[r][0] || '');
      if (a.includes('PATRIMONIO')) {
        const patrimonioRaw = String(vals[r + 1] && vals[r + 1][0] || '').trim();
        if (patrimonioRaw) {
          result.subData = { patrimonioRaw };
          log_('BTG found SUB PATRIMÔNIO at row', r + 1, ':', patrimonioRaw);
        }
        break;
      }
    }
    
    // Look for "Resumo" section and extract all values from the table
    let resumoStartRow = -1;
    let classeData = {};
    
    // Find "Resumo" section
    for (let r = 0; r < vals.length; r++) {
      const a = norm_(vals[r][0] || '');
      if (a.includes('RESUMO')) {
        resumoStartRow = r;
        log_('BTG found RESUMO section at row', r + 1);
        break;
      }
    }
    
    if (resumoStartRow >= 0) {
      // Extract all values from the Resumo table
      // Table structure: Descrição | Financeiro | Resumo | Ganho Diário | % P.L.
      for (let r = resumoStartRow + 1; r < Math.min(resumoStartRow + 20, vals.length); r++) {
        const descricao = norm_(vals[r][0] || '');
        const financeiro = String(vals[r][1] || '').trim();
        const resumo = String(vals[r][2] || '').trim();
        const ganhoDiario = String(vals[r][3] || '').trim();
        const percentualPL = String(vals[r][4] || '').trim();
        
        if (!descricao || !financeiro) continue;
        
        // Map BTG specific field names to our standard names
        if (descricao.includes('PORTFOLIO') && descricao.includes('INV')) {
          classeData.portfolioInv = financeiro;
          log_('BTG found PORTFOLIO INV:', financeiro);
        }
        else if (descricao.includes('COTA') && descricao.includes('CLOUDWALK')) {
          classeData.cotaCloudwalk = financeiro;
          log_('BTG found COTA CLOUDWALK:', financeiro);
        }
        else if (descricao.includes('COTA') && descricao.includes('CLOUD')) {
          classeData.cotaCloud = financeiro;
          log_('BTG found COTA CLOUD:', financeiro);
        }
        
        // Store all resumo values for comprehensive data
        if (financeiro && financeiro !== '0') {
          const fieldKey = descricao.substring(0, 30).replace(/[^A-Z0-9]/g, '_');
          classeData[fieldKey] = {
            descricao: vals[r][0],
            financeiro: financeiro,
            resumo: resumo,
            ganhoDiario: ganhoDiario,
            percentualPL: percentualPL
          };
        }
      }
      
      log_('BTG CLASSE Resumo data extracted:', Object.keys(classeData).length, 'fields');
    }
    
    // Return comprehensive data from Resumo section
    if (Object.keys(classeData).length > 0) {
      result.classeData = {
        resumoData: classeData,
        portfolioInv: classeData.portfolioInv || '',
        cotaCloudwalk: classeData.cotaCloudwalk || '',
        cotaCloud: classeData.cotaCloud || '',
        allResumoFields: Object.keys(classeData).map(key => {
          const data = classeData[key];
          if (typeof data === 'object') {
            return `${data.descricao}: ${data.financeiro}`;
          }
          return `${key}: ${data}`;
        }).join(' | ')
      };
      log_('BTG CLASSE Resumo data found:', Object.keys(classeData).length, 'fields');
    }
    
    return result;
  } finally {
    trashFile_(file.id);
  }
}
/**
 * Parse BTG EXTRATO (robust): sums values only for the subject date.
 * - Flexible column picking:
 *   Date: col A or B
 *   Desc: first non-empty in cols B..D
 *   Value: first numeric-looking in cols E..G
 *   Payment stage: any text in cols J..M
 * - Accents ignored via norm_().
 * - Negatives converted to absolute.
 */
function parseBtgExtratoSummed_(attachment, targetDateISO) {
  const file = importXlsxToSheetFile_(attachment);
  if (!file || !file.id) return null;

  // Helpers
  const makeUsDateVariants_ = (iso) => {
    const [Y, M, D] = iso.split('-');
    const m = String(parseInt(M, 10));
    const d = String(parseInt(D, 10));
    return [
      `${m}/${d}/${Y}`,           // 9/17/2025
      `${M}/${D}/${Y}`,           // 09/17/2025
      `${m}/${d}/${Y.slice(-2)}`, // 9/17/25
      `${M}/${D}/${Y.slice(-2)}`  // 09/17/25
    ];
  };

  const firstNonEmpty_ = (arr) => {
    for (let i = 0; i < arr.length; i++) {
      const v = String(arr[i] || '').trim();
      if (v) return v;
    }
    return '';
  };

  const looksNumeric_ = (s) => /[0-9]/.test(s || '');
  const firstNumeric_ = (arr) => {
    for (let i = 0; i < arr.length; i++) {
      const v = String(arr[i] || '').trim();
      if (v && looksNumeric_(v)) return v;
    }
    return '';
  };

  try {
    const sh = SpreadsheetApp.openById(file.id).getSheets()[0];
    sh.getRange(1,1,sh.getMaxRows(),sh.getMaxColumns()).breakApart();
    const vals = sh.getDataRange().getDisplayValues();

    // Locate contiguous window for the subject date in col A or B
    const [us1, us2, us3, us4] = makeUsDateVariants_(targetDateISO);
    let winStart = -1, winEnd = -1;

    for (let r = 0; r < vals.length; r++) {
      const a = String(vals[r][0] || '').trim();
      const b = String(vals[r][1] || '').trim();
      const isMatch = (a === us1 || a === us2 || a === us3 || a === us4 ||
                       b === us1 || b === us2 || b === us3 || b === us4);
      if (isMatch) {
        if (winStart < 0) winStart = r;
        winEnd = r; // extend
      } else if (winStart >= 0) {
        break; // passed the block
      }
    }

    if (winStart < 0) {
      log_('BTG EXTRATO: no rows for subject date', targetDateISO, 'variants:', [us1,us2,us3,us4]);
      return { hasData:false, aplicacaoSum:'0.00', resgateSum:'0.00', liberacaoSum:'0.00', liquidacaoSum:'0.00', ajusteSum:'0.00' };
    }
    winEnd = winEnd + 1; // exclusive

    let aplic = 0, resg = 0, lib = 0, liq = 0, aj = 0;
    let hasData = false;

    for (let r = winStart; r < winEnd; r++) {
      // Flexible pick
      const descRaw = firstNonEmpty_([vals[r][1], vals[r][2], vals[r][3]]);           // B..D
      const valRaw  = firstNumeric_([vals[r][4], vals[r][5], vals[r][6]]);            // E..G
      const stage   = firstNonEmpty_([vals[r][9], vals[r][10], vals[r][11], vals[r][12]]); // J..M

      if (!descRaw || !valRaw) continue;

      const v = parseNumLoose_(valRaw);
      if (v === null || v === 0) continue;

      const value = Math.abs(v); // always positive
      hasData = true;

      const d = norm_(descRaw);   // remove accents and upper
      const s = norm_((stage || ''));

      // Categories:
      // Aplicação DI: contains APLICAC and (SELIC or LTN or LFT)
      if (d.includes('APLICAC') && (d.includes('SELIC') || d.includes('LTN') || d.includes('LFT'))) {
        aplic += value;
        continue;
      }

      // Resgate DI: contains RESG and optionally LFT/NTN/TESOURO (be flexible)
      if (d.includes('RESG')) {
        resg += value;
        continue;
      }

      // Liberação (cessão do dia)
      if (d.includes('LIBERAC') || d.includes('CESSAO')) {
        lib += value;
        continue;
      }

      // Liquidação vs Ajuste:
      // Liquidação: LIQ and PARCELA and NO payment-stage marker
      // Ajuste: AMORT  OR  (LIQ and PARCELA and HAS payment-stage text)
      const isLiq = d.includes('LIQ') && d.includes('PARCELA');
      const hasStage = !!s; // any remark counts as stage marker

      if (d.includes('AMORT')) {
        aj += value;
        continue;
      }
      if (isLiq && !hasStage) {
        liq += value;
        continue;
      }
      if (isLiq && hasStage) {
        aj += value;
        continue;
      }
    }

    return {
      hasData,
      aplicacaoSum: aplic.toFixed(2),
      resgateSum:   resg.toFixed(2),
      liberacaoSum: lib.toFixed(2),
      liquidacaoSum: liq.toFixed(2),
      ajusteSum:    aj.toFixed(2)
    };
  } catch (e) {
    logError_('parseBtgExtratoSummed_', e);
    return null;
  } finally {
    trashFile_(file.id);
  }
}


/**
 * Parse BTG Carteira (SUB) XLSX - Legacy function
 */
function parseBtgCarteiraXlsx_(attachment) {
  const file = importXlsxToSheetFile_(attachment);
  if (!file || !file.id) return null;
  
  try {
    const sh = SpreadsheetApp.openById(file.id).getSheets()[0];
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    const vals = sh.getDataRange().getDisplayValues();
    
    // Look for PATRIMÔNIO row
    let rowIdx = -1;
    for (let r = 0; r < vals.length; r++) {
      const a = norm_(vals[r][0] || '');
      if (a.includes('PATRIMONIO')) {
        rowIdx = r;
        log_('BTG found PATRIMÔNIO at row', r + 1);
        break;
      }
    }
    
    if (rowIdx < 0 || rowIdx + 1 >= vals.length) return null;
    const patrimonioRaw = String(vals[rowIdx + 1][0] || '').trim();
    return { patrimonioRaw };
  } finally {
    trashFile_(file.id);
  }
}

/**
 * Parse BTG Carteira CLASSE XLSX
 */
function parseBtgCarteiraClasseXlsx_(attachment) {
  const file = importXlsxToSheetFile_(attachment);
  if (!file || !file.id) return null;
  
  try {
    const sh = SpreadsheetApp.openById(file.id).getSheets()[0];
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    const vals = sh.getDataRange().getDisplayValues();
    
    let opCompRaw = '', recebiveisRaw = '', despesaRaw = '';
    for (let r = 0; r < vals.length; r++) {
      const a = norm_(vals[r][0] || '');
      const b = String(vals[r][1] || '');
      if (!a) continue;
      if (!opCompRaw && /OPERACAO\s+COMPROMISSADA/.test(a)) opCompRaw = b;
      else if (!recebiveisRaw && /RECEBIVEIS/.test(a)) recebiveisRaw = b;
      else if (!despesaRaw && /DESPESA/.test(a)) despesaRaw = b;
      if (opCompRaw && recebiveisRaw && despesaRaw) break;
    }
    
    if (!opCompRaw && !recebiveisRaw && !despesaRaw) return null;
    return { opCompRaw, recebiveisRaw, despesaRaw };
  } finally {
    trashFile_(file.id);
  }
}

/**
 * Parse BTG Extrato XLSX
 */
function parseBtgExtratoByDE_(attachment) {
  const file = importXlsxToSheetFile_(attachment);
  if (!file || !file.id) return null;
  
  try {
    const sh = SpreadsheetApp.openById(file.id).getSheets()[0];
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    const vals = sh.getDataRange().getDisplayValues();
    
    let sAplic = 0, sResg = 0, sAquis = 0, sRecebStage = 0, sAmort = 0;
    let hit = false;
    
    for (let r = 0; r < vals.length; r++) {
      const d = norm_(vals[r][3] || '');   // Col D: descrição
      const e = String(vals[r][4] || ''); // Col E: valor
      const l = norm_(vals[r][11] || '');  // Col L: "Payment stage"
      if (!d || !e) continue;
      
      const v = parseNumLoose_(e);
      if (v === null) continue;
      
      if (/APLICAC(A|Ã)O\s+SELIC\s+EM\s+LTN/.test(d)) {
        sAplic += v; hit = true;
        continue;
      }
      if (/RESGATE.*LFT/.test(d)) {
        sResg += v; hit = true;
        continue;
      }
      if (/LIBERAC(A|Ã)O\b/.test(d)) {
        sAquis += v; hit = true;
        continue;
      }
      if (/LIQ\.?\s*DE\s*PARCELA/.test(d) && /PAYMENT\s*STAGE/.test(l)) {
        sRecebStage += v; hit = true;
        continue;
      }
      if (/AMORT\.?\s*DE\s*PARCELA/.test(d)) {
        sAmort += v; hit = true;
        continue;
      }
    }
    
    const ajuste = sAmort + sRecebStage;
    
    return {
      hitAny: hit,
      aplicStr: numToDot2_(sAplic),
      resgStr: numToDot2_(sResg),
      aquisStr: numToDot2_(sAquis),
      recebStr: numToDot2_(sRecebStage),
      ajusteStr: numToDot2_(ajuste)
    };
  } finally {
    trashFile_(file.id);
  }
}

/**
 * Parse BTG Extrato XLSX with dynamic column detection and flexible filtering
 */
function parseBtgExtratoSummed_(attachment, subjectDate) {
  try {
    const file = importXlsxToSheetFile_(attachment);
    if (!file || !file.id) return null;

    const ss = SpreadsheetApp.openById(file.id);
    const sheet = ss.getSheets()[0];
    
    // Unmerge all cells first
    const range = sheet.getDataRange();
    const mergedRanges = range.getMergedRanges();
    for (const mergedRange of mergedRanges) {
      mergedRange.breakApart();
    }
    
    const data = sheet.getDataRange().getValues();
    
    // Find the correct columns by searching for header row dynamically
    let descCol = -1;
    let valueCol = -1;
    let paymentStageCol = -1;
    let headerRowIndex = -1;
    
    if (data.length < 2) {
      log_('BTG EXTRATO: Not enough data rows');
      return null;
    }
    
    // Search through rows starting from row 1, then row 2, etc.
    for (let row = 0; row < Math.min(10, data.length); row++) {
      const currentRow = data[row];
      let foundDesc = false;
      let foundValue = false;
      
      // Reset columns for this row
      let rowDescCol = -1;
      let rowValueCol = -1;
      let rowPaymentStageCol = -1;
      
      for (let col = 0; col < currentRow.length; col++) {
        const cellValue = String(currentRow[col] || '').toUpperCase().trim();
        
        if (cellValue.includes('HISTÓRICO') || cellValue.includes('HISTORICO') || 
            cellValue.includes('DESCRIÇÃO') || cellValue.includes('DESCRICAO')) {
          rowDescCol = col;
          foundDesc = true;
          log_(`BTG EXTRATO: Found Histórico column at row ${row + 1}, col ${col + 1}`);
        }
        if (cellValue.includes('FINANCEIRO') || cellValue.includes('VALOR') || 
            cellValue.includes('VALUE') || cellValue.includes('R$')) {
          rowValueCol = col;
          foundValue = true;
          log_(`BTG EXTRATO: Found Financeiro column at row ${row + 1}, col ${col + 1}`);
        }
        if (cellValue.includes('OBSERVAÇÃO') || cellValue.includes('OBSERVACAO') || 
            cellValue.includes('PAYMENT') || cellValue.includes('STAGE') ||
            cellValue.includes('OBS') || cellValue.includes('NOTA')) {
          rowPaymentStageCol = col;
          log_(`BTG EXTRATO: Found Observação column at row ${row + 1}, col ${col + 1}`);
        }
      }
      
      // If we found both required columns in this row, use it as header row
      if (foundDesc && foundValue) {
        descCol = rowDescCol;
        valueCol = rowValueCol;
        paymentStageCol = rowPaymentStageCol;
        headerRowIndex = row;
        log_(`BTG EXTRATO: Using row ${row + 1} as header row with columns - Desc: ${descCol + 1}, Value: ${valueCol + 1}, PaymentStage: ${paymentStageCol + 1}`);
        break;
      }
    }
    
    if (descCol < 0 || valueCol < 0) {
      log_('BTG EXTRATO: Could not find required columns (Histórico, Financeiro)');
      log_('Searched first 10 rows for headers');
      return null;
    }
    
    log_(`BTG EXTRATO: Using columns - Desc: ${descCol}, Value: ${valueCol}, PaymentStage: ${paymentStageCol}, HeaderRow: ${headerRowIndex + 1}`);
    
    // Sum values by category
    let aplicacaoSum = 0;
    let resgateSum = 0;
    let liberacaoSum = 0;
    let liquidacaoSum = 0;
    let ajusteSum = 0;
    
    // Start processing from the row after the header row
    const startRow = headerRowIndex + 1;
    for (let row = startRow; row < data.length; row++) {
      const descValue = String(data[row][descCol] || '').toUpperCase().trim();
      const valueRaw = data[row][valueCol];
      const paymentStageValue = String(data[row][paymentStageCol] || '').toUpperCase().trim();
      
      // Parse value with flexible parsing
      const value = parseNumLoose_(valueRaw);
      if (!value || value === 0) continue;
      
      // Convert negative values to positive for summing
      const positiveValue = Math.abs(value);
      
      // Flexible filtering - look for key terms in description
      if (descValue.includes('APLICACAO') && (descValue.includes('SELIC') || descValue.includes('LTN'))) {
        aplicacaoSum += positiveValue;
      }
      else if (descValue.includes('RESGATE') && (descValue.includes('LFT') || descValue.includes('ADELIC'))) {
        resgateSum += positiveValue;
      }
      else if (descValue.includes('LIBERACAO') || descValue.includes('CESSÃO') || descValue.includes('CESSAO')) {
        liberacaoSum += positiveValue;
      }
      else if (descValue.includes('LIQ') && descValue.includes('PARCELA')) {
        // LIQ DE PARCELA: Only count if payment stage column does NOT have "payment stage"
        if (!paymentStageValue.includes('PAYMENT') && !paymentStageValue.includes('STAGE')) {
          liquidacaoSum += positiveValue;
        }
      }
      else if (descValue.includes('AMORT') && descValue.includes('PARCELA')) {
        // AMORT DE PARCELA: Only count if payment stage column HAS "payment stage"
        if (paymentStageValue.includes('PAYMENT') || paymentStageValue.includes('STAGE')) {
          ajusteSum += positiveValue;
        }
      }
    }
    
    // Clean up temporary sheet
    try {
      DriveApp.getFileById(file.id).setTrashed(true);
    } catch (e) {
      log_('Could not delete temporary sheet:', e.message);
    }
    
    const result = {
      hasData: aplicacaoSum > 0 || resgateSum > 0 || liberacaoSum > 0 || liquidacaoSum > 0 || ajusteSum > 0,
      aplicacaoSum: numToDot2_(aplicacaoSum),
      resgateSum: numToDot2_(resgateSum),
      liberacaoSum: numToDot2_(liberacaoSum),
      liquidacaoSum: numToDot2_(liquidacaoSum),
      ajusteSum: numToDot2_(ajusteSum)
    };
    
    log_(`BTG EXTRATO SUMS: Aplic: ${result.aplicacaoSum}, Resg: ${result.resgateSum}, Lib: ${result.liberacaoSum}, Liq: ${result.liquidacaoSum}, Ajuste: ${result.ajusteSum}, HasData: ${result.hasData}`);
    
    // Always return result, even if no data found
    return result;
    
  } catch (error) {
    logError_('parseBtgExtratoSummed_', error);
    return null;
  }
}

/**
 * Parse Genial SUB XLSX
 */
function parseGenialSubFromXlsx_(attachment, filename, emailSubject) {
  const file = importXlsxToSheetFile_(attachment);
  if (!file || !file.id) return null;
  
  try {
    const sh = SpreadsheetApp.openById(file.id).getSheets()[0];
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    const vals = sh.getDataRange().getDisplayValues();
    
    // Use email subject to determine if this is a SUB file
    // SUBORDINADA in subject = SUB file, CLASSE in subject = CLASSE file
    const isSub = emailSubject && emailSubject.toLowerCase().includes('subordinada');
    log_('GENIAL SUB subject check:', { emailSubject, isSub, reason: isSub ? 'SUBORDINADA in email subject' : 'no SUBORDINADA in email subject' });
    
    // Use proven logic: Find PATRIMÔNIO FECHAMENTO in column B, fallback to row 36
    const findRowByColB = (matrix, target) => {
      const tgt = norm_(target);
      for (let r = 0; r < matrix.length; r++) {
        if (norm_(matrix[r][1]) === tgt) return r;
      }
      return -1;
    };
    
    let rowIdx = findRowByColB(vals, 'PATRIMONIO FECHAMENTO');
    if (rowIdx < 0) {
      rowIdx = 35; // Fallback to row 36 (0-based = 35) as per proven logic
      log_('GENIAL SUB using fallback row 36');
    } else {
      log_('GENIAL SUB found PATRIMÔNIO FECHAMENTO at row', rowIdx + 1);
    }
    
    // Find the value in the same row as PATRIMÔNIO FECHAMENTO
    // Look for a numeric value in the row, starting from a reasonable column
    let patrimonioRaw = '';
    const row = vals[rowIdx];
    if (row) {
      // Look for numeric values in the row, starting from column 60 (around BO area)
      for (let col = 60; col < row.length && col < 80; col++) {
        const cellValue = String(row[col] || '').trim();
        if (cellValue && !isNaN(parseFloat(cellValue.replace(/[^\d.,-]/g, '')))) {
          patrimonioRaw = cellValue;
          log_('GENIAL SUB found value at row', rowIdx + 1, 'col', col + 1, ':', patrimonioRaw);
          break;
        }
      }
      
      // If not found in the expected range, try the original BO column
      if (!patrimonioRaw) {
        const colIdx = 66; // BO = column 67, 0-indexed = 66
        patrimonioRaw = (row[colIdx]) ? String(row[colIdx]) : '';
        log_('GENIAL SUB fallback value at row', rowIdx + 1, 'col BO:', patrimonioRaw);
      }
    }
    
    if (!patrimonioRaw) {
      log_('GENIAL SUB no value found in row', rowIdx + 1);
      // Debug: show some cells around the expected area
      if (row) {
        const debugCells = [];
        for (let col = 60; col < Math.min(row.length, 80); col += 2) {
          debugCells.push(`col${col + 1}: "${row[col] || ''}"`);
        }
        log_('GENIAL SUB debug - cells around BO area:', debugCells.join(', '));
      }
    }
    
    return { isSub: isSub, patrimonioRaw, tempFileId: file.id };
  } finally {
    trashFile_(file.id);
  }
}

/**
 * Parse Genial CLASSE XLSX
 */
function parseGenialClasseFromXlsx_(attachment, filename, emailSubject) {
  const file = importXlsxToSheetFile_(attachment);
  if (!file || !file.id) return null;
  
  try {
    const sh = SpreadsheetApp.openById(file.id).getSheets()[0];
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    const vals = sh.getDataRange().getDisplayValues();
    
    // Use email subject to determine if this is a CLASSE file
    // CLASSE in subject = CLASSE file, SUBORDINADA in subject = SUB file
    const isClasse = emailSubject && emailSubject.toLowerCase().includes('classe') && !emailSubject.toLowerCase().includes('subordinada');
    log_('GENIAL CLASSE subject check:', { emailSubject, isClasse, reason: isClasse ? 'CLASSE in email subject (not SUBORDINADA)' : 'no CLASSE or is SUBORDINADA in email subject' });
    
    if (!isClasse) {
      log_('GENIAL CLASSE not a CLASSE file based on subject');
      return { isClasse: false };
    }
    
    // Use proven logic from working version with proper unmerging
    
    // 1. Fundo DI value at BH17 (exact cell as per proven logic)
    const fundoDIRaw = String(sh.getRange('BH17').getDisplayValue() || '');
    log_('GENIAL CLASSE Fundo DI at BH17:', fundoDIRaw);
    
    // 2. Find Total Direito Creditório using regex (proven approach)
    const findRowByColBRegex = (matrix, rx) => {
      for (let r = 0; r < matrix.length; r++) {
        if (rx.test(norm_(matrix[r][1]))) return r;
      }
      return -1;
    };
    
    const colLetterToIndex = (letters) => {
      let n = 0;
      for (let i = 0; i < letters.length; i++) {
        n = n * 26 + (letters.charCodeAt(i) - 64);
      }
      return n;
    };
    
    const rowDireito = findRowByColBRegex(vals, /TOTAL\s+DIREITO\s+CREDIT[ÓO]RIO/i);
    const rowLiq = findRowByColBRegex(vals, /TOTAL\s+LIQUIDA[ÇC][AÃ]O[:]?/i);
    
    const colBO = colLetterToIndex('BO') - 1; // Direito Creditório  
    const colBA = colLetterToIndex('BA') - 1; // Total Liquidação
    
    const direitoCredRaw = rowDireito >= 0 ? String(vals[rowDireito][colBO] || '') : '';
    const totalLiqRaw = rowLiq >= 0 ? String(vals[rowLiq][colBA] || '') : '';
    log_('GENIAL CLASSE rows:', { rowDireito: rowDireito + 1, rowLiq: rowLiq + 1, direitoCredRaw, totalLiqRaw });
    
    // 3. Find fees and ajuste between "Descrição" and Total Liquidação (proven logic)
    let top = -1;
    if (rowLiq > 0) {
      for (let r = rowLiq - 1; r >= 0; r--) {
        if (norm_(vals[r][1]).includes('DESCRICAO')) {
          top = r;
        break;
        }
      }
    }
    
    let ajusteRaw = '';
    const fees = [];
    if (top >= 0 && rowLiq > top + 1) {
      for (let r = top + 1; r < rowLiq; r++) {
        const labelB = norm_(vals[r][1] || '');
        const vRaw = String(vals[r][colBA] || '');
        if (!vRaw) continue;
        if (!ajusteRaw && /AJUSTE/.test(labelB)) {
          ajusteRaw = vRaw;
          continue;
        }
        if (/(TAXA|EMOLUMENT|CUSTODIA|ADMINISTRACAO|REGISTRO|B3|CETIP|SELIC|IOF|IMPOSTO|TARIFA)/.test(labelB)) {
          fees.push(`${String(vals[r][1]).toString().trim()}: ${vRaw}`);
        }
      }
    }
    log_('GENIAL CLASSE ajuste/fees:', { ajusteRaw, feesCount: fees.length });
    
    return {
      isClasse: true,
      fundoDIRaw,
      direitoCredRaw,
      totalLiqRaw,
      ajusteRaw,
      feesJoined: fees.join(' | '),
      tempFileId: file.id
    };
  } finally {
    trashFile_(file.id);
  }
}

/**
 * Parse Genial Extrato XLSX - Fixed to use email subject date and avoid duplicates
 */
function parseGenialExtratoXlsx_(attachment, emailSubject, emailDate) {
  // Use email subject to determine if this should be processed as extrato
  // SUBORDINADA emails should not be processed as extrato
  if (emailSubject && emailSubject.toLowerCase().includes('subordinada')) {
    log_('GENIAL EXTRATO skip - SUBORDINADA email should not be processed as extrato');
    return null;
  }
  
  const file = importXlsxToSheetFile_(attachment);
  if (!file || !file.id) return null;
  
  try {
    const sh = SpreadsheetApp.openById(file.id).getSheets()[0];
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    const vals = sh.getDataRange().getDisplayValues();
    
    // Use email subject date as the target date (not "last date" in file)
    const targetDateISO = extractGenialSubjectDate_(emailSubject) || emailDate;
    if (!targetDateISO) {
      log_('GENIAL EXTRATO no target date from email subject');
      return null;
    }
    
    // Convert target date to BR format for matching
    const targetDateParts = targetDateISO.split('-');
    const targetDateBR = `${targetDateParts[2]}/${targetDateParts[1]}/${targetDateParts[0]}`;
    
    log_('GENIAL EXTRATO looking for date:', targetDateBR, 'from email subject');
    
    // Find the specific date block for the email subject date
    let targetIdx = -1;
    for (let r = 0; r < vals.length; r++) {
      const cellDate = String(vals[r][1] || '').trim();
      if (cellDate === targetDateBR) {
        targetIdx = r;
        log_('GENIAL EXTRATO found target date at row', r + 1);
        break;
      }
    }
    
    if (targetIdx < 0) {
      log_('GENIAL EXTRATO target date not found in column B:', targetDateBR);
      return null;
    }
    
    // Find end of this date's block
    let end = vals.length;
    for (let r = targetIdx + 1; r < vals.length; r++) {
      if (/\b([0-3]?\d)\/([01]?\d)\/(\d{4})\b/.test(String(vals[r][1] || ''))) {
        end = r;
        break;
      }
    }
    
    const H = 7, M = 12, O = 14; // 0-based column indices
    let aplicDI = '', resgDI = '', aquisDC = '', recebDC = '';
    
    for (let r = targetIdx; r < end; r++) {
      const label = norm_(vals[r][H] || '');
      if (!label) continue;
      const raw = String(vals[r][M] || vals[r][O] || '');
      if (!raw) continue;
      
      // Use exact patterns from proven logic
      if (/APLICACOES DO DIA -/.test(label)) {
        aplicDI = raw;
        log_('GENIAL EXTRATO Aplicações at row', r + 1, ':', raw);
        continue;
      }
      if (/RESGATE -/.test(label)) {
        resgDI = raw;
        log_('GENIAL EXTRATO Resgate at row', r + 1, ':', raw);
        continue;
      }
      if (/AQUISICAO DIREITOS CREDITORIOS -/.test(label)) {
        aquisDC = raw;
        log_('GENIAL EXTRATO Aquisição at row', r + 1, ':', raw);
        continue;
      }
      if (/RECEBIMENTO DIREITOS CREDITORIOS -/.test(label)) {
        recebDC = raw;
        log_('GENIAL EXTRATO Recebimento at row', r + 1, ':', raw);
        continue;
      }
    }
    
    log_('GENIAL EXTRATO processed for date:', targetDateBR, { targetIdx: targetIdx + 1, end, aplicDI, resgDI, aquisDC, recebDC });
    
    return {
      reportDate: targetDateISO,
      aplicDI: aplicDI || '0',
      resgDI: resgDI || '0',
      aquisDC: aquisDC || '0',
      recebDC: recebDC || '0',
      tempFileId: file.id
    };
  } finally {
    trashFile_(file.id);
  }
}

/**
 * Process emails and copy temp tables to fund-specific sheets for debugging
 * Creates one sheet per fund with all dates appended below each other
 */
function processEmailsWithTempTableCopy() {
  log_('=== PROCESSING WITH TEMP TABLE COPY START ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  
  // Process BTG emails
  log_('Processing BTG emails with temp table copy...');
  processBtgWithTempCopy_(ss);
  
  // Process Genial emails  
  log_('Processing Genial emails with temp table copy...');
  processGenialWithTempCopy_(ss);
  
  // Create navigation sheet
  createNavigationSheet_(ss);
  
  log_('=== PROCESSING WITH TEMP TABLE COPY COMPLETE ===');
}

/**
 * Process BTG emails and copy temp tables to fund-specific sheets
 */
function processBtgWithTempCopy_(ss) {
  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - MAIN_CONFIG.LOOKBACK_DAYS);
  
  log_(`BTG processing emails from ${cutoff.toISOString().slice(0, 10)}`);
  
  let messageCount = 0;
  let processedCount = 0;
  
  for (const msg of iterBtgMessages_()) {
    messageCount++;
    const subject = msg.getSubject();
    const dateISO = msg.getDate().toISOString().slice(0, 10);
    
    if (msg.getDate() < cutoff) break;
    
    log_(`BTG message ${messageCount}: ${subject}`);
    
    for (const att of msg.getAttachments({includeInlineImages: false, includeAttachments: true})) {
      const name = att.getName();
      if (!MAIN_CFG_BTG.RX_XLSX.test(name)) continue;
      
      const fund = extractBtgSubjectFund_(subject);
      if (!fund) {
        log_(`BTG WARNING - no fund extracted from subject: ${subject}`);
        continue;
      }
      
      try {
        // Import temp file
        const file = importXlsxToSheetFile_(att);
        const tempSs = SpreadsheetApp.openById(file.id);
        
        // Get or create fund-specific sheet
        const fundSheetName = `BTG_${fund}`;
        let fundSheet = ss.getSheetByName(fundSheetName);
        if (!fundSheet) {
          fundSheet = ss.insertSheet(fundSheetName);
          // Add header row
          fundSheet.getRange(1, 1, 1, 1).setValue('=== BTG FUND DATA ===');
          fundSheet.getRange(1, 1).setFontWeight('bold').setFontSize(14);
        }
        
        // Find next empty row
        const lastRow = fundSheet.getLastRow();
        let nextRow = lastRow + 2; // Add spacing between dates
        
        // Add date separator
        fundSheet.getRange(nextRow, 1, 1, 1).setValue(`📅 ${dateISO} - ${name}`);
        fundSheet.getRange(nextRow, 1).setFontWeight('bold').setBackground('#e1f5fe');
        nextRow++;
        
        // Copy all sheets from temp file to fund sheet
        const tempSheets = tempSs.getSheets();
        for (const tempSheet of tempSheets) {
          const data = tempSheet.getDataRange().getValues();
          
          // Add sheet name if multiple sheets
          if (tempSheets.length > 1) {
            fundSheet.getRange(nextRow, 1, 1, 1).setValue(`📊 Sheet: ${tempSheet.getName()}`);
            fundSheet.getRange(nextRow, 1).setFontWeight('bold').setBackground('#f3e5f5');
            nextRow++;
          }
          
          // Copy data
          if (data.length > 0) {
            fundSheet.getRange(nextRow, 1, data.length, data[0].length).setValues(data);
            nextRow += data.length;
          }
          
          log_(`BTG copied to ${fundSheetName}: ${dateISO} - ${tempSheet.getName()} (${data.length} rows)`);
        }
        
        processedCount++;
        
        // Trash temp file
        DriveApp.getFileById(file.id).setTrashed(true);
        
      } catch (error) {
        logError_('BTG temp table copy', error);
      }
    }
  }
  
  log_(`BTG processed ${processedCount} files from ${messageCount} messages`);
}

/**
 * Process Genial emails and copy temp tables to fund-specific sheets
 */
function processGenialWithTempCopy_(ss) {
  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - MAIN_CONFIG.LOOKBACK_DAYS);
  
  log_(`Genial processing emails from ${cutoff.toISOString().slice(0, 10)}`);
  
  let messageCount = 0;
  let processedCount = 0;
  
  for (const msg of iterGenialMessages_()) {
    messageCount++;
    const subject = msg.getSubject();
    const dateISO = msg.getDate().toISOString().slice(0, 10);
    
    if (msg.getDate() < cutoff) break;
    
    log_(`Genial message ${messageCount}: ${subject}`);
    
    for (const att of msg.getAttachments({includeInlineImages: false, includeAttachments: true})) {
      const name = att.getName();
      if (!MAIN_CFG_GENIAL.RX_XLSX.test(name)) continue;
      
      const fund = extractGenialSubjectFund_(subject);
      if (!fund) {
        log_(`Genial WARNING - no fund extracted from subject: ${subject}`);
        continue;
      }
      
      try {
        // Import temp file
        const file = importXlsxToSheetFile_(att);
        const tempSs = SpreadsheetApp.openById(file.id);
        
        // Get or create fund-specific sheet
        const fundSheetName = `Genial_${fund}`;
        let fundSheet = ss.getSheetByName(fundSheetName);
        if (!fundSheet) {
          fundSheet = ss.insertSheet(fundSheetName);
          // Add header row
          fundSheet.getRange(1, 1, 1, 1).setValue('=== GENIAL FUND DATA ===');
          fundSheet.getRange(1, 1).setFontWeight('bold').setFontSize(14);
        }
        
        // Find next empty row
        const lastRow = fundSheet.getLastRow();
        let nextRow = lastRow + 2; // Add spacing between dates
        
        // Add date separator
        fundSheet.getRange(nextRow, 1, 1, 1).setValue(`📅 ${dateISO} - ${name}`);
        fundSheet.getRange(nextRow, 1).setFontWeight('bold').setBackground('#e8f5e8');
        nextRow++;
        
        // Copy all sheets from temp file to fund sheet
        const tempSheets = tempSs.getSheets();
        for (const tempSheet of tempSheets) {
          const data = tempSheet.getDataRange().getValues();
          
          // Add sheet name if multiple sheets
          if (tempSheets.length > 1) {
            fundSheet.getRange(nextRow, 1, 1, 1).setValue(`📊 Sheet: ${tempSheet.getName()}`);
            fundSheet.getRange(nextRow, 1).setFontWeight('bold').setBackground('#fff3e0');
            nextRow++;
          }
          
          // Copy data
          if (data.length > 0) {
            fundSheet.getRange(nextRow, 1, data.length, data[0].length).setValues(data);
            nextRow += data.length;
          }
          
          log_(`Genial copied to ${fundSheetName}: ${dateISO} - ${tempSheet.getName()} (${data.length} rows)`);
        }
        
        processedCount++;
        
        // Trash temp file
        DriveApp.getFileById(file.id).setTrashed(true);
        
      } catch (error) {
        logError_('Genial temp table copy', error);
      }
    }
  }
  
  log_(`Genial processed ${processedCount} files from ${messageCount} messages`);
}

/**
 * Create navigation sheet with links to all fund sheets
 */
function createNavigationSheet_(ss) {
  log_('Creating navigation sheet...');
  
  // Get or create navigation sheet
  let navSheet = ss.getSheetByName('📋 Navigation');
  if (!navSheet) {
    navSheet = ss.insertSheet('📋 Navigation', 0); // Insert as first sheet
  } else {
    navSheet.clear(); // Clear existing content
  }
  
  // Set up navigation sheet
  navSheet.getRange(1, 1, 1, 1).setValue('📋 FUND DATA NAVIGATION');
  navSheet.getRange(1, 1).setFontWeight('bold').setFontSize(16).setBackground('#4285f4').setFontColor('white');
  
  let row = 3;
  
  // Add BTG section
  navSheet.getRange(row, 1, 1, 1).setValue('🏦 BTG PACTUAL FUNDS');
  navSheet.getRange(row, 1).setFontWeight('bold').setFontSize(14).setBackground('#e3f2fd');
  row++;
  
  // Find BTG fund sheets
  const sheets = ss.getSheets();
  const btgSheets = sheets.filter(sheet => sheet.getName().startsWith('BTG_'));
  const genialSheets = sheets.filter(sheet => sheet.getName().startsWith('Genial_'));
  
  for (const sheet of btgSheets) {
    const fundName = sheet.getName().replace('BTG_', '');
    navSheet.getRange(row, 1, 1, 1).setValue(`🔗 ${fundName}`);
    navSheet.getRange(row, 1).setFontWeight('bold');
    
    // Add link formula
    const linkFormula = `=HYPERLINK("#gid=${sheet.getSheetId()}", "Go to ${fundName}")`;
    navSheet.getRange(row, 2, 1, 1).setFormula(linkFormula);
    row++;
  }
  
  row++; // Add spacing
  
  // Add Genial section
  navSheet.getRange(row, 1, 1, 1).setValue('🏢 GENIAL INVESTIMENTOS FUNDS');
  navSheet.getRange(row, 1).setFontWeight('bold').setFontSize(14).setBackground('#e8f5e8');
  row++;
  
  for (const sheet of genialSheets) {
    const fundName = sheet.getName().replace('Genial_', '');
    navSheet.getRange(row, 1, 1, 1).setValue(`🔗 ${fundName}`);
    navSheet.getRange(row, 1).setFontWeight('bold');
    
    // Add link formula
    const linkFormula = `=HYPERLINK("#gid=${sheet.getSheetId()}", "Go to ${fundName}")`;
    navSheet.getRange(row, 2, 1, 1).setFormula(linkFormula);
    row++;
  }
  
  row++; // Add spacing
  
  // Add instructions
  navSheet.getRange(row, 1, 1, 1).setValue('📖 INSTRUCTIONS:');
  navSheet.getRange(row, 1).setFontWeight('bold').setFontSize(12).setBackground('#fff3e0');
  row++;
  
  const instructions = [
    '• Click the links in column B to navigate to each fund sheet',
    '• Each fund sheet contains all dates appended below each other',
    '• Date separators are highlighted in blue (BTG) or green (Genial)',
    '• Sheet separators are highlighted in purple (BTG) or orange (Genial)',
    '• Use Ctrl+F to search for specific dates or data within each sheet'
  ];
  
  for (const instruction of instructions) {
    navSheet.getRange(row, 1, 1, 1).setValue(instruction);
    row++;
  }
  
  // Format columns
  navSheet.autoResizeColumns(1, 2);
  
  log_(`Navigation sheet created with ${btgSheets.length} BTG funds and ${genialSheets.length} Genial funds`);
}
