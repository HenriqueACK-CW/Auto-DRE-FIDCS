/**
 * Consolidation Functions for FIDC Email Processing
 * Creates consolidated view with smart deduplication and sorting
 */

/**
 * Main consolidation function - creates unified view with merged data
 */
function updateConsolidation() {
  log_('=== SMART CONSOLIDATION START ===');
  
  const ss = getOrCreateMasterSpreadsheet();
  
  // Ensure consolidation sheet exists with fixed headers matching actual data structure
  const consolidatedSheet = ensureSheet_(ss, MAIN_CONFIG.SHEET_CONSOLIDATION, [
    'Report Date',
    'Fund Name',
    'Patrimônio',
    'Direitos Creditório',
    'Aquisição DC',
    'Recebimento DC',
    'Ajustes',
    'Fundo DI Bruto',
    'Aquisição DI',
    'Resgate DI',
    'Total Liquidação',
    'Fonte',
    'Processado em'
  ]);
  
  // Clear existing data (except headers)
  const lastRow = consolidatedSheet.getLastRow();
  if (lastRow > 1) {
    consolidatedSheet.getRange(2, 1, lastRow - 1, consolidatedSheet.getLastColumn()).clear();
  }
  
  // Build consolidated data by consolidating BTG and Genial data separately
  const allData = buildConsolidatedDataFixed_(ss);
  
  if (allData.length === 0) {
    log_('No data to consolidate');
    return;
  }
  
  // Sort by Date (A-Z) then by Fund
  allData.sort((a, b) => {
    // First by date
    const dateCompare = (a[0] || '').localeCompare(b[0] || '');
    if (dateCompare !== 0) return dateCompare;
    
    // Then by fund
    return (a[2] || '').localeCompare(b[2] || '');
  });
  
  // Write consolidated data
  consolidatedSheet.getRange(2, 1, allData.length, allData[0].length).setValues(allData);
  
  // Format the sheet
  formatConsolidationSheet_(consolidatedSheet, allData.length);
  
  // Log summary
  const summary = summarizeConsolidation_(allData);
  log_('CONSOLIDATION COMPLETE:', summary);
  
  // Show summary to user (only if UI context available)
  try {
    SpreadsheetApp.getUi().alert(
      'Consolidation Complete',
      `Processed ${allData.length} total records\n\n${summary}`,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (e) {
    // Running from script editor or trigger - just log
    log_('Consolidation Complete: ' + summary);
  }
}

/**
 * Build consolidated data with fixed column structure - consolidate BTG and Genial separately
 */
function buildConsolidatedDataFixed_(ss) {
  const consolidatedData = [];
  
  // Consolidate BTG data first
  const btgData = consolidateBtgDataFixed_(ss);
  consolidatedData.push(...btgData);
  
  // Then consolidate Genial data
  const genialData = consolidateGenialDataFixed_(ss);
  consolidatedData.push(...genialData);
  
  log_(`Consolidated ${btgData.length} BTG records and ${genialData.length} Genial records`);
  return consolidatedData;
}

/**
 * Consolidate BTG data with fixed column structure
 */
function consolidateBtgDataFixed_(ss) {
  const consolidatedData = [];
  
  // Get BTG sheets
  const btgSubSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_BTG_SUB);
  const btgClassSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_BTG_CLASS);
  const btgExtrSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_BTG_EXTR);
  
  // Build indexes for BTG sheets
  const btgSubIndex = btgSubSheet ? buildIndexFixed_(btgSubSheet, 'BTG_SUB') : new Map();
  const btgClassIndex = btgClassSheet ? buildIndexFixed_(btgClassSheet, 'BTG_CLASS') : new Map();
  const btgExtrIndex = btgExtrSheet ? buildIndexFixed_(btgExtrSheet, 'BTG_EXTR') : new Map();
  
  // Get all unique date/fund combinations from BTG sheets
  const allKeys = new Set([
    ...btgSubIndex.keys(),
    ...btgClassIndex.keys(),
    ...btgExtrIndex.keys()
  ]);
  
  log_(`Found ${allKeys.size} unique BTG date/fund combinations to consolidate`);
  
  // Process each unique combination
  for (const key of allKeys) {
    const [date, fund] = key.split('||');
    
    // Get data from all BTG sources
    const subData = btgSubIndex.get(key) || {};
    const classData = btgClassIndex.get(key) || {};
    const extrData = btgExtrIndex.get(key) || {};
    
    // Create consolidated row with fixed structure
    consolidatedData.push([
      date, // Report Date
      fund, // Fund Name
      subData.patrimonio || '', // Patrimônio (from SUB)
      classData.direitosCreditorio || '', // Direitos Creditório (from CLASS)
      extrData.aquisicaoDC || '', // Aquisição DC (from EXTR)
      extrData.recebimentoDC || '', // Recebimento DC (from EXTR)
      classData.ajuste || extrData.ajuste || '', // Ajustes (from CLASS or EXTR)
      classData.fundoDI || '', // Fundo DI Bruto (from CLASS)
      extrData.aquisicaoDI || '', // Aquisição DI (from EXTR)
      extrData.resgateDI || '', // Resgate DI (from EXTR)
      classData.totalLiquidacao || '', // Total Liquidação (from CLASS)
      `${subData.fonte || ''}${classData.fonte ? ' | ' + classData.fonte : ''}${extrData.fonte ? ' | ' + extrData.fonte : ''}`.trim(), // Fonte
      new Date().toISOString() // Processado em
    ]);
  }
  
  return consolidatedData;
}

/**
 * Consolidate Genial data with fixed column structure
 */
function consolidateGenialDataFixed_(ss) {
  const consolidatedData = [];
  
  // Get Genial sheets
  const genialSubSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_GENIAL_SUB);
  const genialClassSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_GENIAL_CLASS);
  const genialExtrSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_GENIAL_EXTR);
  
  // Build indexes for Genial sheets
  const genialSubIndex = genialSubSheet ? buildIndexFixed_(genialSubSheet, 'GENIAL_SUB') : new Map();
  const genialClassIndex = genialClassSheet ? buildIndexFixed_(genialClassSheet, 'GENIAL_CLASS') : new Map();
  const genialExtrIndex = genialExtrSheet ? buildIndexFixed_(genialExtrSheet, 'GENIAL_EXTR') : new Map();
  
  // Get all unique date/fund combinations from Genial sheets
  const allKeys = new Set([
    ...genialSubIndex.keys(),
    ...genialClassIndex.keys(),
    ...genialExtrIndex.keys()
  ]);
  
  log_(`Found ${allKeys.size} unique Genial date/fund combinations to consolidate`);
  
  // Process each unique combination
  for (const key of allKeys) {
    const [date, fund] = key.split('||');
    
    // Get data from all Genial sources
    const subData = genialSubIndex.get(key) || {};
    const classData = genialClassIndex.get(key) || {};
    const extrData = genialExtrIndex.get(key) || {};
    
    // Create consolidated row with fixed structure
    consolidatedData.push([
      date, // Report Date
      fund, // Fund Name
      subData.patrimonio || '', // Patrimônio (from SUB)
      classData.direitosCreditorio || '', // Direitos Creditório (from CLASS)
      extrData.aquisicaoDC || '', // Aquisição DC (from EXTR)
      extrData.recebimentoDC || '', // Recebimento DC (from EXTR)
      classData.ajuste || extrData.ajuste || '', // Ajustes (from CLASS or EXTR)
      classData.fundoDI || '', // Fundo DI Bruto (from CLASS)
      extrData.aquisicaoDI || '', // Aquisição DI (from EXTR)
      extrData.resgateDI || '', // Resgate DI (from EXTR)
      classData.totalLiquidacao || '', // Total Liquidação (from CLASS)
      `${subData.fonte || ''}${classData.fonte ? ' | ' + classData.fonte : ''}${extrData.fonte ? ' | ' + extrData.fonte : ''}`.trim(), // Fonte
      new Date().toISOString() // Processado em
    ]);
  }
  
  return consolidatedData;
}

/**
 * Build consolidated data by merging BTG and Genial data
 */
function buildConsolidatedData_(ss) {
  const consolidatedData = [];
  
  // Get all sheets
  const btgSubSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_BTG_SUB);
  const btgClassSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_BTG_CLASS);
  const btgExtrSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_BTG_EXTR);
  const genialSubSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_GENIAL_SUB);
  const genialClassSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_GENIAL_CLASS);
  const genialExtrSheet = ss.getSheetByName(MAIN_CONFIG.SHEET_GENIAL_EXTR);
  
  // Build indexes for all sheets
  const btgSubIndex = btgSubSheet ? buildIndex_(btgSubSheet, 'SUB') : new Map();
  const btgClassIndex = btgClassSheet ? buildIndex_(btgClassSheet, 'CLASS') : new Map();
  const btgExtrIndex = btgExtrSheet ? buildIndex_(btgExtrSheet, 'EXTR') : new Map();
  const genialSubIndex = genialSubSheet ? buildIndex_(genialSubSheet, 'SUB') : new Map();
  const genialClassIndex = genialClassSheet ? buildIndex_(genialClassSheet, 'CLASS') : new Map();
  const genialExtrIndex = genialExtrSheet ? buildIndex_(genialExtrSheet, 'EXTR') : new Map();
  
  // Get all unique date/fund combinations from all sheets
  const allKeys = new Set([
    ...btgSubIndex.keys(),
    ...btgClassIndex.keys(),
    ...btgExtrIndex.keys(),
    ...genialSubIndex.keys(),
    ...genialClassIndex.keys(),
    ...genialExtrIndex.keys()
  ]);
  
  log_(`Found ${allKeys.size} unique date/fund combinations to consolidate`);
  
  // Process each unique combination
  for (const key of allKeys) {
    const [date, fund] = key.split('||');
    
    // Get data from all sources
    const btgSubData = btgSubIndex.get(key) || {};
    const btgClassData = btgClassIndex.get(key) || {};
    const btgExtrData = btgExtrIndex.get(key) || {};
    const genialSubData = genialSubIndex.get(key) || {};
    const genialClassData = genialClassIndex.get(key) || {};
    const genialExtrData = genialExtrIndex.get(key) || {};
    
    // Merge data from all sources
    const mergedData = mergeAllData_({
      btgSub: btgSubData,
      btgClass: btgClassData,
      btgExtr: btgExtrData,
      genialSub: genialSubData,
      genialClass: genialClassData,
      genialExtr: genialExtrData
    });
    
    // Create consolidated row
    consolidatedData.push([
      date, // Data do Relatório
      date, // Data do Fundo (same as report date)
      fund, // Fundo
      mergedData.aplicacao, // Aplicação (from BTG/Genial Extrato)
      mergedData.resgate, // Resgate (from BTG/Genial Extrato)
      mergedData.liberacao, // Liberação (from BTG/Genial Extrato)
      mergedData.liquidacao, // Liquidação (from BTG/Genial Extrato)
      mergedData.ajuste, // Ajuste (from BTG/Genial Classe/Extrato)
      mergedData.patrimonio, // Patrimônio (from BTG/Genial Sub)
      mergedData.fonte, // Fonte (combined from all sources)
      new Date().toISOString() // Processado em
    ]);
  }
  
  return consolidatedData;
}

/**
 * Build index from sheet data with fixed column mapping
 */
function buildIndexFixed_(sheet, sheetType) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return new Map();
  
  const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const index = new Map();
  
  log_(`Building fixed index for ${sheet.getName()} (${sheetType})...`);
  
  // Debug: show headers
  if (values.length > 0) {
    const headers = values[0];
    log_(`${sheetType} headers:`, headers.slice(0, 10).join(' | '));
  }
  
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const date = String(row[0] || '').trim(); // Report Date (column A)
    const fund = String(row[2] || '').trim(); // Fund (column C)
    
    if (!date || !fund) continue;
    
    const key = `${date}||${fund}`;
    
    // Parse data based on sheet type with correct column mappings
    let data = { hasData: false };
    
    if (sheetType === 'BTG_SUB' || sheetType === 'GENIAL_SUB') {
      data = {
        patrimonio: row[3] || '', // Patrimônio Fechamento (Subclasse)
        fonte: row[4] || '', // Fonte
        hasData: !!(row[3])
      };
    } else if (sheetType === 'BTG_CLASS' || sheetType === 'GENIAL_CLASS') {
      data = {
        direitosCreditorio: row[4] || '', // Direito Creditório
        ajuste: row[6] || '', // Ajuste
        fundoDI: row[3] || '', // Fundo DI Bruto
        totalLiquidacao: row[5] || '', // Total Liquidação
        fonte: row[8] || '', // Fonte
        hasData: !!(row[3] || row[4] || row[5] || row[6])
      };
    } else if (sheetType === 'BTG_EXTR' || sheetType === 'GENIAL_EXTR') {
      data = {
        aquisicaoDC: row[5] || '', // Aquisição DC
        recebimentoDC: row[6] || '', // Recebimento DC
        ajuste: row[7] || '', // Ajuste
        aquisicaoDI: row[3] || '', // Aquisições DI
        resgateDI: row[4] || '', // Resgate DI
        fonte: row[8] || '', // Fonte
        hasData: !!(row[3] || row[4] || row[5] || row[6] || row[7])
      };
    }
    
    // Handle duplicates by merging
    if (index.has(key)) {
      const existing = index.get(key);
      data = mergeIndexDataFixed_(existing, data, sheetType);
    }
    
    index.set(key, data);
  }
  
  log_(`Fixed index built with ${index.size} entries for ${sheetType}`);
  return index;
}

/**
 * Merge duplicate index entries with fixed structure
 */
function mergeIndexDataFixed_(existing, newData, sheetType) {
  const merged = { ...existing };
  
  // Merge each field, preferring non-empty values
  for (const [key, value] of Object.entries(newData)) {
    if (value && !merged[key]) {
      merged[key] = value;
    } else if (value && merged[key] && key === 'fonte') {
      // Combine fonte information
      merged[key] = `${merged[key]} | ${value}`;
    }
  }
  
  // Update hasData flag
  merged.hasData = existing.hasData || newData.hasData;
  
  return merged;
}

/**
 * Build index from sheet data
 */
function buildIndex_(sheet, sheetType) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return new Map();
  
  const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const index = new Map();
  
  log_(`Building index for ${sheet.getName()} (${sheetType})...`);
  
  // Debug: show headers for CLASSE sheets
  if (sheetType === 'CLASS' && values.length > 0) {
    const headers = values[0];
    log_(`CLASSE sheet headers:`, headers.slice(0, 10).join(' | '));
  }
  
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const date = String(row[0] || '').trim(); // Report Date (column A)
    const fund = String(row[2] || '').trim(); // Fund (column C)
    
    if (!date || !fund) continue;
    
    const key = `${date}||${fund}`;
    
    // Parse data based on sheet type
    let data = { hasData: false };
    
    if (sheetType === 'SUB') {
      data = {
        patrimonio: row[3] || '',
        fonte: row[4] || '',
        hasData: !!(row[3])
      };
    } else if (sheetType === 'CLASS') {
      data = {
        aplicacao: '', // CLASSE sheets don't have aplicação
        resgate: '', // CLASSE sheets don't have resgate
        liberacao: '', // CLASSE sheets don't have liberação
        liquidacao: row[5] || '', // Total Liquidação
        ajuste: row[6] || '', // Ajuste
        patrimonio: '', // CLASSE sheets don't have patrimônio
        fonte: row[8] || '', // Fonte
        hasData: !!(row[3] || row[4] || row[5] || row[6]) // Fundo DI, Direito Creditório, Total Liquidação, Ajuste
      };
      
      // Debug: show extracted CLASSE data
      if (data.hasData) {
        log_(`CLASSE data extracted for ${key}:`, {
          liquidacao: data.liquidacao,
          ajuste: data.ajuste,
          fonte: data.fonte,
          rawValues: [row[3], row[4], row[5], row[6]]
        });
      }
    } else if (sheetType === 'EXTR') {
      data = {
        aplicacao: row[3] || '',
        resgate: row[4] || '',
        liberacao: row[5] || '',
        liquidacao: row[6] || '',
        ajuste: row[7] || '',
        fonte: row[8] || '',
        hasData: !!(row[3] || row[4] || row[5] || row[6] || row[7])
      };
    }
    
    // Handle duplicates by merging
    if (index.has(key)) {
      const existing = index.get(key);
      data = mergeIndexData_(existing, data, sheetType);
    }
    
    index.set(key, data);
  }
  
  log_(`Index built with ${index.size} entries for ${sheetType}`);
  return index;
}

/**
 * Merge data from all sources (BTG and Genial)
 */
function mergeAllData_(sources) {
  const merged = {
    aplicacao: '',
    resgate: '',
    liberacao: '',
    liquidacao: '',
    ajuste: '',
    patrimonio: '',
    fonte: ''
  };
  
  // Merge values from all sources, preferring non-empty values
  const allSources = [
    sources.btgSub,
    sources.btgClass,
    sources.btgExtr,
    sources.genialSub,
    sources.genialClass,
    sources.genialExtr
  ];
  
  for (const source of allSources) {
    if (!source || !source.hasData) continue;
    
    // Merge each field
    if (source.aplicacao && !merged.aplicacao) merged.aplicacao = source.aplicacao;
    if (source.resgate && !merged.resgate) merged.resgate = source.resgate;
    if (source.liberacao && !merged.liberacao) merged.liberacao = source.liberacao;
    if (source.liquidacao && !merged.liquidacao) merged.liquidacao = source.liquidacao;
    if (source.ajuste && !merged.ajuste) merged.ajuste = source.ajuste;
    if (source.patrimonio && !merged.patrimonio) merged.patrimonio = source.patrimonio;
    
    // Combine fonte information
    if (source.fonte) {
      if (merged.fonte) {
        merged.fonte += ` | ${source.fonte}`;
      } else {
        merged.fonte = source.fonte;
      }
    }
  }
  
  return merged;
}

/**
 * Merge duplicate index entries
 */
function mergeIndexData_(existing, newData, sheetType) {
  const merged = { ...existing };
  
  // Merge each field, preferring non-empty values
  for (const [key, value] of Object.entries(newData)) {
    if (value && !merged[key]) {
      merged[key] = value;
    } else if (value && merged[key] && key === 'fonte') {
      // Combine fonte information
      merged[key] = `${merged[key]} | ${value}`;
    }
  }
  
  // Update hasData flag
  merged.hasData = existing.hasData || newData.hasData;
  
  return merged;
}

/**
 * Format the consolidation sheet
 */
function formatConsolidationSheet_(sheet, dataRows) {
  // Set all cells as text format to preserve values
  sheet.getRange(1, 1, dataRows + 1, sheet.getLastColumn()).setNumberFormat('@');
  
  // Make header row bold
  sheet.getRange(1, 1, 1, sheet.getLastColumn()).setFontWeight('bold');
  
  // Freeze header row
  sheet.setFrozenRows(1);
  
  // Auto-resize columns for better visibility
  for (let col = 1; col <= sheet.getLastColumn(); col++) {
    sheet.autoResizeColumn(col);
  }
  
  // Set reasonable max widths for some columns
  const wideColumns = [9, 10]; // Fonte and Processado em columns
  wideColumns.forEach(col => {
    if (sheet.getColumnWidth(col) > 300) {
      sheet.setColumnWidth(col, 300);
    }
  });
}

/**
 * Summarize consolidation results
 */
function summarizeConsolidation_(data) {
  const summary = {
    total: data.length,
    byFund: {},
    dates: new Set(),
    hasData: {
      aplicacao: 0,
      resgate: 0,
      liberacao: 0,
      liquidacao: 0,
      ajuste: 0,
      patrimonio: 0
    }
  };
  
  for (const row of data) {
    const [date, , fund, aplicacao, resgate, liberacao, liquidacao, ajuste, patrimonio] = row;
    
    // Count by fund
    summary.byFund[fund] = (summary.byFund[fund] || 0) + 1;
    
    // Collect unique dates
    summary.dates.add(date);
    
    // Count data availability
    if (aplicacao && aplicacao !== '') summary.hasData.aplicacao++;
    if (resgate && resgate !== '') summary.hasData.resgate++;
    if (liberacao && liberacao !== '') summary.hasData.liberacao++;
    if (liquidacao && liquidacao !== '') summary.hasData.liquidacao++;
    if (ajuste && ajuste !== '') summary.hasData.ajuste++;
    if (patrimonio && patrimonio !== '') summary.hasData.patrimonio++;
  }
  
  // Format summary text
  let summaryText = `Consolidation Summary:\n`;
  summaryText += `- Total Records: ${summary.total}\n`;
  summaryText += `- Unique Dates: ${summary.dates.size}\n`;
  summaryText += `- Date Range: ${Array.from(summary.dates).sort()[0]} to ${Array.from(summary.dates).sort().pop()}\n\n`;
  
  summaryText += `Data Availability:\n`;
  summaryText += `- Aplicação: ${summary.hasData.aplicacao}/${summary.total}\n`;
  summaryText += `- Resgate: ${summary.hasData.resgate}/${summary.total}\n`;
  summaryText += `- Liberação: ${summary.hasData.liberacao}/${summary.total}\n`;
  summaryText += `- Liquidação: ${summary.hasData.liquidacao}/${summary.total}\n`;
  summaryText += `- Ajuste: ${summary.hasData.ajuste}/${summary.total}\n`;
  summaryText += `- Patrimônio: ${summary.hasData.patrimonio}/${summary.total}\n\n`;
  
  summaryText += `By Fund:\n`;
  for (const [fund, count] of Object.entries(summary.byFund)) {
    summaryText += `- ${fund}: ${count}\n`;
  }
  
  return summaryText;
}
