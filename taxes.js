/**
 * Gets tax tables from the Tax Tables sheet based on filing status
 */
function getTaxTables(sheet, filingStatus) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taxTables = {};
  
  // Get federal income tax brackets
  try {
    const bracketRange = ss.getRangeByName('FederalTaxBrackets_' + filingStatus);
    if (bracketRange) {
      const values = bracketRange.getValues();
      taxTables.federalBrackets = values.map(row => ({min: row[0], rate: row[1]}));
    } else {
      // Fallback to finding table in sheet
      taxTables.federalBrackets = findTaxBracketTable(sheet, 'Federal Tax Brackets - ' + filingStatus);
    }
  } catch (e) {
    taxTables.federalBrackets = [];
    console.log('Error getting federal tax brackets: ' + e);
  }
  
  // Get capital gains brackets
  try {
    const cgRange = ss.getRangeByName('CapitalGainsBrackets_' + filingStatus);
    if (cgRange) {
      const values = cgRange.getValues();
      taxTables.capitalGainsBrackets = values.map(row => ({min: row[0], rate: row[1]}));
    } else {
      // Fallback to finding table in sheet
      taxTables.capitalGainsBrackets = findTaxBracketTable(sheet, 'Capital Gains Brackets - ' + filingStatus);
    }
  } catch (e) {
    taxTables.capitalGainsBrackets = [];
    console.log('Error getting capital gains brackets: ' + e);
  }
  
  // Get standard deduction
  try {
    const sdRange = ss.getRangeByName('StandardDeduction_' + filingStatus);
    if (sdRange) {
      taxTables.standardDeduction = sdRange.getValue();
    } else {
      // Find in standard deduction table
      const data = sheet.getDataRange().getValues();
      for (let i = 0; i < data.length; i++) {
        if (data[i].includes(filingStatus)) {
          taxTables.standardDeduction = data[i][data[i].indexOf(filingStatus) + 1];
          break;
        }
      }
    }
  } catch (e) {
    taxTables.standardDeduction = 0;
    console.log('Error getting standard deduction: ' + e);
  }
  
  // Get Social Security taxation thresholds
  try {
    taxTables.ssBaseAmount = ss.getRangeByName('SSBaseAmount_' + filingStatus).getValue();
    taxTables.ssThresholdAmount = ss.getRangeByName('SSThresholdAmount_' + filingStatus).getValue();
  } catch (e) {
    // Set default values based on filing status
    if (filingStatus === 'Married Filing Jointly') {
      taxTables.ssBaseAmount = 32000;
      taxTables.ssThresholdAmount = 44000;
    } else {
      taxTables.ssBaseAmount = 25000;
      taxTables.ssThresholdAmount = 34000;
    }
    console.log('Error getting SS taxation thresholds: ' + e);
  }
  
  return taxTables;
}

/**
 * Helper function to find tax bracket tables in the sheet
 */
function findTaxBracketTable(sheet, headerText) {
  const data = sheet.getDataRange().getValues();
  
  for (let i = 0; i < data.length; i++) {
    const rowText = data[i].join(' ');
    if (rowText.includes(headerText)) {
      // Found the header, now extract the table
      const brackets = [];
      let row = i + 2; // Skip header + column header rows
      
      while (row < data.length && data[row][0] !== "") {
        brackets.push({min: data[row][0], rate: data[row][1]});
        row++;
      }
      
      return brackets;
    }
  }
  
  return [];
}


