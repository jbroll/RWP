/**
 * Sets up the Tax Tables sheet with current tax brackets and rates
 */
function setupTaxTablesSheet(sheet) {
  // Clear existing content
  sheet.clear();
  
  // Add title
  sheet.getRange('A1').setValue('Tax Tables');
  //sheet.getRange('A1:F1').merge().setFontWeight('bold').setFontSize(16);
  
  // Set up federal tax brackets - Married Filing Jointly (2023)
  sheet.getRange('A3').setValue('Federal Tax Brackets - Married Filing Jointly (2023)');
  //sheet.getRange('A3:F3').merge().setBackground('#d9ead3').setFontWeight('bold');
  
  sheet.getRange('A4').setValue('Min Income');
  sheet.getRange('B4').setValue('Tax Rate');
  sheet.getRange('A4:B4').setFontWeight('bold').setBackground('#f3f3f3');
  
  const mfjBrackets = [
    [0, 0.10],
    [22000, 0.12],
    [89450, 0.22],
    [190750, 0.24],
    [364200, 0.32],
    [462500, 0.35],
    [693750, 0.37]
  ];
  
  for (let i = 0; i < mfjBrackets.length; i++) {
    sheet.getRange(i + 5, 1).setValue(mfjBrackets[i][0]);
    sheet.getRange(i + 5, 2).setValue(mfjBrackets[i][1]);
    sheet.getRange(i + 5, 1).setNumberFormat('$#,##0');
    sheet.getRange(i + 5, 2).setNumberFormat('0.0%');
  }
  
  // Set up federal tax brackets - Single (2023)
  sheet.getRange('D3').setValue('Federal Tax Brackets - Single (2023)');
  //sheet.getRange('D3:F3').merge().setBackground('#d9ead3').setFontWeight('bold');
  
  sheet.getRange('D4').setValue('Min Income');
  sheet.getRange('E4').setValue('Tax Rate');
  sheet.getRange('D4:E4').setFontWeight('bold').setBackground('#f3f3f3');
  
  const singleBrackets = [
    [0, 0.10],
    [11000, 0.12],
    [44725, 0.22],
    [95375, 0.24],
    [182100, 0.32],
    [231250, 0.35],
    [578125, 0.37]
  ];
  
  for (let i = 0; i < singleBrackets.length; i++) {
    sheet.getRange(i + 5, 4).setValue(singleBrackets[i][0]);
    sheet.getRange(i + 5, 5).setValue(singleBrackets[i][1]);
    sheet.getRange(i + 5, 4).setNumberFormat('$#,##0');
    sheet.getRange(i + 5, 5).setNumberFormat('0.0%');
  }
  
  // Set up capital gains brackets - Married Filing Jointly (2023)
  sheet.getRange('A14').setValue('Capital Gains Brackets - Married Filing Jointly (2023)');
  sheet.getRange('A14:F14').merge().setBackground('#d9ead3').setFontWeight('bold');
  
  sheet.getRange('A15').setValue('Min Income');
  sheet.getRange('B15').setValue('Tax Rate');
  sheet.getRange('A15:B15').setFontWeight('bold').setBackground('#f3f3f3');
  
  const mfjCGBrackets = [
    [0, 0.00],
    [89250, 0.15],
    [553850, 0.20]
  ];
  
  for (let i = 0; i < mfjCGBrackets.length; i++) {
    sheet.getRange(i + 16, 1).setValue(mfjCGBrackets[i][0]);
    sheet.getRange(i + 16, 2).setValue(mfjCGBrackets[i][1]);
    sheet.getRange(i + 16, 1).setNumberFormat('$#,##0');
    sheet.getRange(i + 16, 2).setNumberFormat('0.0%');
  }
  
  // Set up capital gains brackets - Single (2023)
  sheet.getRange('D14').setValue('Capital Gains Brackets - Single (2023)');
  //sheet.getRange('D14:F14').merge().setBackground('#d9ead3').setFontWeight('bold');
  
  sheet.getRange('D15').setValue('Min Income');
  sheet.getRange('E15').setValue('Tax Rate');
  sheet.getRange('D15:E15').setFontWeight('bold').setBackground('#f3f3f3');
  
  const singleCGBrackets = [
    [0, 0.00],
    [44625, 0.15],
    [492300, 0.20]
  ];
  
  for (let i = 0; i < singleCGBrackets.length; i++) {
    sheet.getRange(i + 16, 4).setValue(singleCGBrackets[i][0]);
    sheet.getRange(i + 16, 5).setValue(singleCGBrackets[i][1]);
    sheet.getRange(i + 16, 4).setNumberFormat('$#,##0');
    sheet.getRange(i + 16, 5).setNumberFormat('0.0%');
  }
  
  // Standard Deduction (2023)
  sheet.getRange('A21').setValue('Standard Deduction (2023)');
  sheet.getRange('A21:C21').merge().setBackground('#d9ead3').setFontWeight('bold');
  
  sheet.getRange('A22').setValue('Filing Status');
  sheet.getRange('B22').setValue('Amount');
  sheet.getRange('A22:B22').setFontWeight('bold').setBackground('#f3f3f3');
  
  const standardDeductions = [
    ['Single', 13850],
    ['Married Filing Jointly', 27700],
    ['Married Filing Separately', 13850],
    ['Head of Household', 20800]
  ];
  
  for (let i = 0; i < standardDeductions.length; i++) {
    sheet.getRange(i + 23, 1).setValue(standardDeductions[i][0]);
    sheet.getRange(i + 23, 2).setValue(standardDeductions[i][1]);
    sheet.getRange(i + 23, 2).setNumberFormat('$#,##0');
  }
  
  // Social Security Taxation Thresholds
  sheet.getRange('D21').setValue('Social Security Taxation Thresholds');
  sheet.getRange('D21:F21').merge().setBackground('#d9ead3').setFontWeight('bold');
  
  sheet.getRange('D22').setValue('Filing Status');
  sheet.getRange('E22').setValue('Base Amount');
  sheet.getRange('F22').setValue('Threshold Amount');
  sheet.getRange('D22:F22').setFontWeight('bold').setBackground('#f3f3f3');
  
  const ssThresholds = [
    ['Single', 25000, 34000],
    ['Married Filing Jointly', 32000, 44000],
    ['Married Filing Separately', 0, 0]
  ];
  
  for (let i = 0; i < ssThresholds.length; i++) {
    sheet.getRange(i + 23, 4).setValue(ssThresholds[i][0]);
    sheet.getRange(i + 23, 5).setValue(ssThresholds[i][1]);
    sheet.getRange(i + 23, 6).setValue(ssThresholds[i][2]);
    sheet.getRange(i + 23, 5, 1, 2).setNumberFormat('$#,##0');
  }
  
  // Add notes about updating
  sheet.getRange('A30').setValue('Notes:');
  sheet.getRange('A30').setFontWeight('bold');
  //sheet.getRange('A31:F33').merge().setValue(
  //  'These tax tables should be updated annually to reflect current tax law. The calculations in the retirement planner ' +
  //  'will automatically use the values from these tables.'
  //).setWrap(true);
  
  // Auto-resize columns
  sheet.autoResizeColumns(1, 6);
}

