/**
 * Sets up the Withdrawal Modeling sheet with column headers
 */
function setupWithdrawalModelingSheet(sheet) {
  console.log('Starting setupWithdrawalModelingSheet');
  // Clear existing content
  sheet.clear();
  
  // Make sure we have enough columns
  const requiredColumns = 24;
  if (sheet.getMaxColumns() < requiredColumns) {
    sheet.insertColumns(sheet.getMaxColumns(), requiredColumns - sheet.getMaxColumns());
  }
  
  // Add title - no merging needed
  sheet.getRange('A1').setValue('Retirement Withdrawal Strategy Model');
  sheet.getRange('A1').setFontWeight('bold').setFontSize(16);
  
  // Add instruction row - no merging needed
  sheet.getRange('A2').setValue('This sheet will be populated when you run "Generate Base Plan" from the Retirement Planner menu.');
  sheet.getRange('A2').setFontStyle('italic');
  
  // Add column headers
  const headers = [
    'Year', 'Age P1', 'Age P2', 'Taxable Balance', '403(b) Balance', 'Roth Balance', 
    'Total Portfolio', 'Income Needed', 'SS Income', 'Pension', 'Other Income', 
    'Withdrawal Needed', 'From Taxable', 'From 403(b)', 'From Roth', 'Roth Conversion', 
    'Taxable Income', 'Tax Bracket', 'Est. Taxes', 'Net Withdrawal'
  ];
  
  for (let i = 0; i < headers.length; i++) {
    sheet.getRange(3, i + 1).setValue(headers[i]);
  }
  
  // Strategy control headers - no merging
  sheet.getRange('V3').setValue('Strategy Controls');
  sheet.getRange('V3').setFontWeight('bold').setBackground('#d9ead3');
  
  sheet.getRange('V4').setValue('Roth Conversion Targets');
  sheet.getRange('V4').setFontWeight('bold');
  
  sheet.getRange('V5').setValue('Year');
  sheet.getRange('W5').setValue('Amount');
  sheet.getRange('X5').setValue('Tax Bracket Limit');
  sheet.getRange('V5:X5').setBackground('#f3f3f3');
  
  // Format header row
  sheet.getRange(3, 1, 1, headers.length).setFontWeight('bold').setBackground('#f3f3f3');
  
  // Freeze headers
  // sheet.setFrozenRows(3);
  
  // Auto-resize columns
  for (let i = 1; i <= headers.length; i++) {
    sheet.autoResizeColumn(i);
  } 
  console.log('End setupWithdrawalModelingSheet');
}