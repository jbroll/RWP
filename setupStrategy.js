/**
 * Sets up the Strategy Comparison sheet
 */
function setupStrategyComparisonSheet(sheet) {
  // Clear existing content
  sheet.clear();
  
  // Add title
  sheet.getRange('A1').setValue('Strategy Comparison Dashboard');
  sheet.getRange('A1:H1').merge().setFontWeight('bold').setFontSize(16);
  
  // Add section headers
  sheet.getRange('A3').setValue('Strategy Summary');
  sheet.getRange('A3:H3').merge().setFontWeight('bold').setBackground('#d9ead3');
  
  // Add comparison table headers
  const headers = [
    'Strategy', 'Total Taxes Paid', 'Ending Portfolio Value', 'Years Until Depletion', 
    'Avg. Annual Withdrawal', 'Tax Efficiency Ratio', 'Legacy Value', 'Notes'
  ];
  
  for (let i = 0; i < headers.length; i++) {
    sheet.getRange(4, i + 1).setValue(headers[i]);
  }
  
  sheet.getRange(4, 1, 1, headers.length).setFontWeight('bold').setBackground('#f3f3f3');
  
  // Add placeholder strategies
  const strategies = [
    'Base Plan (No Optimization)',
    'Roth Conversion Strategy',
    'Capital Gains Harvesting',
    'Combined Strategy'
  ];
  
  for (let i = 0; i < strategies.length; i++) {
    sheet.getRange(5 + i, 1).setValue(strategies[i]);
  }
  
  // Add chart placeholders
  sheet.getRange('A10').setValue('Portfolio Value Comparison');
  sheet.getRange('A10:H10').merge().setFontWeight('bold').setBackground('#d9ead3');
  
  sheet.getRange('A11:H25').merge().setValue('Chart will be generated after strategies are analyzed');
  sheet.getRange('A11:H25').setHorizontalAlignment('center').setVerticalAlignment('middle');
  
  sheet.getRange('A27').setValue('Tax Burden Comparison');
  sheet.getRange('A27:H27').merge().setFontWeight('bold').setBackground('#d9ead3');
  
  sheet.getRange('A28:H42').merge().setValue('Chart will be generated after strategies are analyzed');
  sheet.getRange('A28:H42').setHorizontalAlignment('center').setVerticalAlignment('middle');
  
  // Auto-resize columns
  sheet.autoResizeColumns(1, headers.length);
}


