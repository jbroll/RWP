/**
 * Gets tax tables from the Tax Tables sheet based on filing status
 */
function getTaxTables(sheet, filingStatus) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taxTables = {};
  
  // Convert filing status to remove spaces for named ranges
  const formattedFilingStatus = filingStatus.replace(/ /g, '');
  
  // Get federal income tax brackets
  try {
    const bracketRange = ss.getRangeByName('FederalTaxBrackets_' + formattedFilingStatus);
    const values = bracketRange.getValues();
    taxTables.federalBrackets = values.map(row => ({min: row[0], rate: row[1]}));
  } catch (e) {
    console.error('Error getting federal tax brackets: ' + e);
    throw new Error('Could not retrieve federal tax brackets. Please run initialization first.');
  }
  
  // Get capital gains brackets
  try {
    const cgRange = ss.getRangeByName('CapitalGainsBrackets_' + formattedFilingStatus);
    const values = cgRange.getValues();
    taxTables.capitalGainsBrackets = values.map(row => ({min: row[0], rate: row[1]}));
  } catch (e) {
    console.error('Error getting capital gains brackets: ' + e);
    throw new Error('Could not retrieve capital gains brackets. Please run initialization first.');
  }
  
  // Get standard deduction
  try {
    taxTables.standardDeduction = ss.getRangeByName('StandardDeduction_' + formattedFilingStatus).getValue();
  } catch (e) {
    console.error('Error getting standard deduction: ' + e);
    throw new Error('Could not retrieve standard deduction. Please run initialization first.');
  }
  
  // Get Social Security taxation thresholds
  try {
    taxTables.ssBaseAmount = ss.getRangeByName('SSBaseAmount_' + formattedFilingStatus).getValue();
    taxTables.ssThresholdAmount = ss.getRangeByName('SSThresholdAmount_' + formattedFilingStatus).getValue();
  } catch (e) {
    console.error('Error getting SS taxation thresholds: ' + e);
    throw new Error('Could not retrieve Social Security taxation thresholds. Please run initialization first.');
  }
  
  return taxTables;
}