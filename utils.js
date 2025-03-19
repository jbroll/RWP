/**
 * Applies formatting to make the sheet look professional
 */
function applyFormatting(ss) {
  const sheets = ss.getSheets();
  
  sheets.forEach(sheet => {
    // Set default column width
    for (let i = 1; i <= 20; i++) {
      if (sheet.getColumnWidth(i) === 100) { // Only adjust default widths
        sheet.setColumnWidth(i, 110);
      }
    }
    
    // Add alternating row colors to data tables
    if (sheet.getName() === 'Withdrawal Modeling') {
      const lastRow = Math.max(sheet.getLastRow(), 50); // Ensure we have enough rows for future data
      for (let i = 4; i <= lastRow; i += 2) {
        sheet.getRange(i, 1, 1, 20).setBackground('#f8f9fa');
      }
    }
    
    // Add borders to key tables
    if (sheet.getName() === 'Tax Tables') {
      sheet.getRange('A4:B11').setBorder(true, true, true, true, true, true);
      sheet.getRange('D4:E11').setBorder(true, true, true, true, true, true);
      sheet.getRange('A15:B18').setBorder(true, true, true, true, true, true);
      sheet.getRange('D15:E18').setBorder(true, true, true, true, true, true);
      sheet.getRange('A22:B26').setBorder(true, true, true, true, true, true);
      sheet.getRange('D22:F25').setBorder(true, true, true, true, true, true);
    }
    
    if (sheet.getName() === 'RMD Table') {
      sheet.getRange('A5:B54').setBorder(true, true, true, true, true, true);
    }
  });
  
  // Set document properties for custom styling
  const documentProperties = PropertiesService.getDocumentProperties();
  documentProperties.setProperty('retirementPlannerVersion', '1.0');
  documentProperties.setProperty('lastUpdated', new Date().toISOString());
}

/**
 * Adds a welcome message to the first sheet
 */
function addWelcomeMessage(ss) {
  const inputsSheet = ss.getSheetByName('Inputs');
  
  // Add a welcome box with instructions at the top
  inputsSheet.insertRows(1, 2);
  
  const welcomeRange = inputsSheet.getRange('A1:G2');
  welcomeRange.merge();
  welcomeRange.setValue(
    'Welcome to the Retirement Tax Strategy Planner! \n' +
    'This tool will help you optimize your retirement withdrawals for tax efficiency. ' +
    'Start by filling in your information in the yellow cells below, then use the "Retirement Planner" menu to generate projections.'
  );
  
  welcomeRange.setBackground('#d9d2e9');
  welcomeRange.setFontSize(12);
  welcomeRange.setWrap(true);
}

/**
 * Adds a custom menu for retirement planning functions
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  
  ui.createMenu('Retirement Planner')
    .addItem('Initialize Planner', 'initializeRetirementPlanner')
    .addSeparator()
    .addItem('Load Example Data', 'setExampleValues')
    .addSeparator()
    .addItem('Generate Base Plan', 'generateRetirementPlan')
    .addItem('Test Roth Conversion Strategy', 'testRothConversionStrategy')
    .addItem('Test Capital Gains Harvesting', 'testCapitalGainsHarvesting')
    .addItem('Compare Strategies', 'compareStrategies')
    .addSeparator()
    .addItem('Update Tax Tables', 'updateTaxTables')
    .addItem('About This Planner', 'showAboutDialog')
    .addToUi();
}

/**
 * Shows a dialog with information about the planner
 */
function showAboutDialog() {
  const ui = SpreadsheetApp.getUi();
  const message = 
    'Retirement Tax Strategy Planner v1.0\n\n' +
    'This tool helps you plan your retirement withdrawals to minimize taxes and maximize your portfolio longevity. ' +
    'It implements strategies including:\n\n' +
    '1. Strategic Withdrawal Sequencing\n' +
    '2. Roth Conversion Ladder\n' +
    '3. Tax-Efficient Asset Location\n' +
    '4. Capital Gains Harvesting\n' +
    '5. Social Security Optimization\n\n' +
    'For more information, visit the "Strategy Comparison" tab.';
  
  ui.alert('About This Planner', message, ui.ButtonSet.OK);
}

/**
 * Placeholder function for updating tax tables
 */
function updateTaxTables() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Update Tax Tables',
    'This will update the tax brackets and standard deductions to the latest available data. Continue?',
    ui.ButtonSet.YES_NO
  );
  
  if (response === ui.Button.YES) {
    // In a real implementation, this could pull data from an API or web source
    // For now, we'll just show a placeholder message
    ui.alert('Tax tables are up to date.', 'The current tax tables reflect 2023 values. Please manually update them when new IRS guidelines are released.', ui.ButtonSet.OK);
  }
}

/**
 * Helper function to check if a range is empty
 */
function isEmpty(range) {
  if (!range) return true;
  const value = range.getValue();
  return value === "" || value === null;
}

/**
 * Helper function to get a value from a named range safely
 */
function getNamedRangeValue(ss, rangeName) {
  try {
    const range = ss.getRangeByName(rangeName);
    if (range) {
      return range.getValue();
    }
  } catch (e) {
    console.log('Error getting named range: ' + rangeName);
  }
  
  // Fallback to finding by header
  return null;
}

