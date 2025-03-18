/**
 * Sets up the Withdrawal Modeling sheet with column headers
 */
function setupWithdrawalModelingSheet(sheet) {
  // Clear existing content
  sheet.clear();
  
  // Add title
  sheet.getRange('A1').setValue('Retirement Withdrawal Strategy Model');
  sheet.getRange('A1:T1').merge().setFontWeight('bold').setFontSize(16);
  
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
  
  // Format header row
  sheet.getRange(3, 1, 1, headers.length).setFontWeight('bold').setBackground('#f3f3f3');
  
  // Add instruction row
  sheet.getRange('A2').setValue('This sheet will be populated when you run "Generate Base Plan" from the Retirement Planner menu.');
  sheet.getRange('A2:T2').merge().setFontStyle('italic');
  
  // Add strategy control section
  sheet.getRange('V3').setValue('Strategy Controls');
  sheet.getRange('V3:X3').merge().setFontWeight('bold').setBackground('#d9ead3');
  
  sheet.getRange('V4').setValue('Roth Conversion Targets');
  sheet.getRange('V4:X4').merge().setFontWeight('bold');
  
  sheet.getRange('V5').setValue('Year');
  sheet.getRange('W5').setValue('Amount');
  sheet.getRange('X5').setValue('Tax Bracket Limit');
  sheet.getRange('V5:X5').setBackground('#f3f3f3');
  
  // Freeze headers
  sheet.setFrozenRows(3);
  
  // Auto-resize columns
  sheet.autoResizeColumns(1, headers.length);
}


