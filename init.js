
/**
 * Retirement Planning Calculator Setup
 * Creates and configures all necessary spreadsheet structure
 */

// Function to initialize the entire retirement planner
function initializeRetirementPlanner() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Create all required sheets if they don't exist
  createRequiredSheets(ss);

  // Set up each sheet with proper structure
  setupInputsSheet(ss.getSheetByName('Inputs'));
  setupTaxTablesSheet(ss.getSheetByName('Tax Tables'));
  setupRMDTableSheet(ss.getSheetByName('RMD Table'));
  setupWithdrawalModelingSheet(ss.getSheetByName('Withdrawal Modeling'));
  setupStrategyComparisonSheet(ss.getSheetByName('Strategy Comparison'));
  
  // Create named ranges for easier reference
  createNamedRanges(ss);
  return;

  // Apply formatting to make the sheet look professional
  applyFormatting(ss);
  
  // Add a welcome message and instructions
  addWelcomeMessage(ss);
  
  // Show a success message
  SpreadsheetApp.getUi().alert('Retirement Planner has been successfully set up. Start by entering your information in the Inputs tab.');
}

/**
 * Creates all required sheets if they don't exist
 */
function createRequiredSheets(ss) {
  const requiredSheets = ['Inputs', 'Tax Tables', 'RMD Table', 'Withdrawal Modeling', 'Strategy Comparison'];
  const existingSheets = ss.getSheets().map(sheet => sheet.getName());
  
  requiredSheets.forEach(sheetName => {
    if (!existingSheets.includes(sheetName)) {
      ss.insertSheet(sheetName);
    }
  });
  
  // Reorder sheets for logical flow
  for (let i = 0; i < requiredSheets.length; i++) {
    const sheet = ss.getSheetByName(requiredSheets[i]);
    sheet.activate();
    for (let j = 0; j < i; j++) {
      SpreadsheetApp.getActive().moveActiveSheet(j + 1);
    }
  }
  
  // Activate the first sheet
  ss.getSheetByName('Inputs').activate();
}
