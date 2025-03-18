/**
 * Creates named ranges for the key inputs and tables
 */
function createNamedRanges(ss) {
  // Remove existing named ranges to prevent duplicates

return;

  const firstSheet = ss.getSheets()[0];
  firstSheet.activate();
  const singleCell = firstSheet.getRange("A1");
  singleCell.activate();
  SpreadsheetApp.flush(); // Force changes to take effect

  const existingRanges = ss.getNamedRanges();
  existingRanges.forEach(range => range.remove());
  
  // Get input sheet
  const inputsSheet = ss.getSheetByName('Inputs');
  
  
  // Get tax tables sheet
  const taxTablesSheet = ss.getSheetByName('Tax Tables');
  
  // Tax Brackets
  ss.setNamedRange('FederalTaxBrackets_Married Filing Jointly', taxTablesSheet.getRange('A5:B11'));
  ss.setNamedRange('FederalTaxBrackets_Single', taxTablesSheet.getRange('D5:E11'));
  ss.setNamedRange('CapitalGainsBrackets_Married Filing Jointly', taxTablesSheet.getRange('A16:B18'));
  ss.setNamedRange('CapitalGainsBrackets_Single', taxTablesSheet.getRange('D16:E18'));
  
  // Standard Deductions by filing status
  ss.setNamedRange('StandardDeduction_Single', taxTablesSheet.getRange('B23'));
  ss.setNamedRange('StandardDeduction_Married Filing Jointly', taxTablesSheet.getRange('B24'));
  ss.setNamedRange('StandardDeduction_Married Filing Separately', taxTablesSheet.getRange('B25'));
  ss.setNamedRange('StandardDeduction_Head of Household', taxTablesSheet.getRange('B26'));
  
  // Social Security Taxation Thresholds
  ss.setNamedRange('SSBaseAmount_Single', taxTablesSheet.getRange('E23'));
  ss.setNamedRange('SSThresholdAmount_Single', taxTablesSheet.getRange('F23'));
  ss.setNamedRange('SSBaseAmount_Married Filing Jointly', taxTablesSheet.getRange('E24'));
  ss.setNamedRange('SSThresholdAmount_Married Filing Jointly', taxTablesSheet.getRange('F24'));
  
  // Get RMD table sheet
  const rmdTableSheet = ss.getSheetByName('RMD Table');
  
  // RMD Table
  ss.setNamedRange('RMDTable', rmdTableSheet.getRange('A6:B54'));
}


