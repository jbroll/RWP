
/**
 * Main function to generate the retirement plan based on inputs
 */
function generateRetirementPlan() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputsSheet = ss.getSheetByName('Inputs');
  const taxTablesSheet = ss.getSheetByName('Tax Tables');
  const rmdTableSheet = ss.getSheetByName('RMD Table');
  const modelingSheet = ss.getSheetByName('Withdrawal Modeling');
  
  // Check if sheets exist
  if (!inputsSheet || !taxTablesSheet || !rmdTableSheet || !modelingSheet) {
    SpreadsheetApp.getUi().alert('Missing required sheets. Please run "Initialize Planner" from the Retirement Planner menu.');
    return;
  }
  
  // Check if critical inputs are filled
  if (isEmpty(SpreadsheetApp.getActiveSpreadsheet().getRangeByName('CurrentAge1')) || 
      isEmpty(SpreadsheetApp.getActiveSpreadsheet().getRangeByName('TaxableBalance')) || 
      isEmpty(SpreadsheetApp.getActiveSpreadsheet().getRangeByName('TotalExpenses'))) {
    SpreadsheetApp.getUi().alert('Please fill in all required inputs in the Inputs tab.');
    return;
  }
  
  // Clear previous data (keeping the header row)
  clearPreviousData(modelingSheet);
  
  // Get inputs 
  const inputs = getInputValues(inputsSheet);
  
  // Get tax tables
  const taxTables = getTaxTables(taxTablesSheet, inputs.filingStatus);
  
  // Get RMD table
  const rmdTable = getRmdTable(rmdTableSheet);
  
  // Generate year-by-year projections
  generateYearByYearProjections(modelingSheet, inputs, taxTables, rmdTable);
  
  // Create charts
  createCharts(modelingSheet);
  
  // Show success message
  SpreadsheetApp.getUi().alert('Base retirement plan has been generated. Review the results in the Withdrawal Modeling tab.');
}


