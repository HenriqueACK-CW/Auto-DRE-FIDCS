/**
 * Google Apps Script to convert Financeiro column (E) to numbers
 * for all BTG _E sheets starting from row 3
 */

function convertFinanceiroToNumbers() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = spreadsheet.getSheets();
  
  // Find all BTG _E sheets
  const btgESheets = sheets.filter(sheet => {
    const sheetName = sheet.getName();
    return sheetName.includes('B') && sheetName.includes('_E_');
  });
  
  console.log(`Found ${btgESheets.length} BTG _E sheets:`, btgESheets.map(s => s.getName()));
  
  btgESheets.forEach(sheet => {
    try {
      console.log(`Processing sheet: ${sheet.getName()}`);
      
      // Get the data range for column E starting from row 3
      const lastRow = sheet.getLastRow();
      if (lastRow < 3) {
        console.log(`Sheet ${sheet.getName()} has no data rows, skipping`);
        return;
      }
      
      const range = sheet.getRange(3, 5, lastRow - 2, 1); // Column E, starting from row 3
      const values = range.getValues();
      
      console.log(`Found ${values.length} rows in column E for ${sheet.getName()}`);
      
      // Convert text values to numbers
      const convertedValues = values.map(row => {
        const value = row[0];
        
        // Skip empty cells
        if (!value || value === '') {
          return value;
        }
        
        // If it's already a number, keep it
        if (typeof value === 'number') {
          return value;
        }
        
        // Convert text to number
        if (typeof value === 'string') {
          // Remove common text suffixes and convert
          let cleanValue = value.toString()
            .replace(/ MOM/g, '')  // Remove " MOM" suffix
            .replace(/,/g, '')     // Remove commas
            .replace(/ /g, '')     // Remove spaces
            .trim();
          
          // Try to convert to number
          const numberValue = parseFloat(cleanValue);
          
          if (!isNaN(numberValue)) {
            console.log(`Converted "${value}" to ${numberValue}`);
            return numberValue;
          } else {
            console.log(`Could not convert "${value}" to number, keeping as text`);
            return value;
          }
        }
        
        return value;
      });
      
      // Write the converted values back to the sheet
      range.setValues(convertedValues);
      
      // Format the column as numbers with 2 decimal places
      range.setNumberFormat('#,##0.00');
      
      console.log(`Successfully converted column E for ${sheet.getName()}`);
      
    } catch (error) {
      console.error(`Error processing sheet ${sheet.getName()}:`, error);
    }
  });
  
  console.log('Conversion completed!');
}

/**
 * Helper function to run the conversion for a specific sheet
 */
function convertSingleSheet(sheetName) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(sheetName);
  
  if (!sheet) {
    console.error(`Sheet "${sheetName}" not found`);
    return;
  }
  
  console.log(`Converting single sheet: ${sheetName}`);
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) {
    console.log(`Sheet ${sheetName} has no data rows`);
    return;
  }
  
  const range = sheet.getRange(3, 5, lastRow - 2, 1);
  const values = range.getValues();
  
  const convertedValues = values.map(row => {
    const value = row[0];
    
    if (!value || value === '' || typeof value === 'number') {
      return value;
    }
    
    if (typeof value === 'string') {
      let cleanValue = value.toString()
        .replace(/ MOM/g, '')
        .replace(/,/g, '')
        .replace(/ /g, '')
        .trim();
      
      const numberValue = parseFloat(cleanValue);
      
      if (!isNaN(numberValue)) {
        return numberValue;
      }
    }
    
    return value;
  });
  
  range.setValues(convertedValues);
  range.setNumberFormat('#,##0.00');
  
  console.log(`Successfully converted ${sheetName}`);
}
