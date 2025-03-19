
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
  setupTaxTablesSheet();
  setupRMDTableSheet(ss.getSheetByName('RMD Table'));
  setupWithdrawalModelingSheet(ss.getSheetByName('Withdrawal Modeling'));
  setupStrategyComparisonSheet(ss.getSheetByName('Strategy Comparison'));
  
  // Create named ranges for easier reference
  createNamedRanges(ss);
  
  // Apply formatting to make the sheet look professional
  try {
    applyFormatting(ss);
  } catch (e) {
    console.log('Warning: Could not apply some formatting: ' + e);
  }
  
  // Add a welcome message and instructions
  try {
    addWelcomeMessage(ss);
  } catch (e) {
    console.log('Warning: Could not add welcome message: ' + e);
  }
  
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
  try {
    for (let i = 0; i < requiredSheets.length; i++) {
      const sheet = ss.getSheetByName(requiredSheets[i]);
      sheet.activate();
      for (let j = 0; j < i; j++) {
        SpreadsheetApp.getActive().moveActiveSheet(j + 1);
      }
    }
  } catch (e) {
    console.log('Warning: Could not reorder sheets: ' + e);
  }
  
  // Activate the first sheet
  ss.getSheetByName('Inputs').activate();
}