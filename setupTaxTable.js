/**
 * Sets up the Tax Tables sheet with current tax brackets and rates
 */
function setupTaxTablesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Tax Tables');

  // Clear existing content
  sheet.clear();
  
  // Add title
  sheet.getRange('A1').setValue('Tax Tables');
  
  // Set up federal tax brackets - Married Filing Jointly (2023)
  sheet.getRange('A3').setValue('Federal Tax Brackets - Married Filing Jointly (2023)');
  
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
  
  // Create named range for MFJ federal brackets immediately
  ss.setNamedRange('FederalTaxBrackets_MarriedFilingJointly', sheet.getRange('A5:B11'));
  
  // Set up federal tax brackets - Single (2023)
  sheet.getRange('D3').setValue('Federal Tax Brackets - Single (2023)');
  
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
  
  // Create named range for Single federal brackets immediately
  ss.setNamedRange('FederalTaxBrackets_Single', sheet.getRange('D5:E11'));
  
  // Set up capital gains brackets - Married Filing Jointly (2023)
  sheet.getRange('A14').setValue('Capital Gains Brackets - Married Filing Jointly (2023)');
  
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
  
  // Create named range for MFJ capital gains brackets immediately
  ss.setNamedRange('CapitalGainsBrackets_MarriedFilingJointly', sheet.getRange('A16:B18'));
  
  // Set up capital gains brackets - Single (2023)
  sheet.getRange('D14').setValue('Capital Gains Brackets - Single (2023)');
  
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
  
  // Create named range for Single capital gains brackets immediately
  ss.setNamedRange('CapitalGainsBrackets_Single', sheet.getRange('D16:E18'));
  
  // Standard Deduction (2023)
  sheet.getRange('A21').setValue('Standard Deduction (2023)');
  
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
    
    // Create named range for each standard deduction immediately
    const filingStatus = standardDeductions[i][0].replace(/ /g, '');
    ss.setNamedRange('StandardDeduction_' + filingStatus, sheet.getRange(i + 23, 2));
  }
  
  // Social Security Taxation Thresholds
  sheet.getRange('D21').setValue('Social Security Taxation Thresholds');
  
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
    
    // Create named ranges for SS thresholds immediately
    const filingStatus = ssThresholds[i][0].replace(/ /g, '');
    ss.setNamedRange('SSBaseAmount_' + filingStatus, sheet.getRange(i + 23, 5));
    ss.setNamedRange('SSThresholdAmount_' + filingStatus, sheet.getRange(i + 23, 6));
  }

  // Auto-resize columns
  sheet.autoResizeColumns(1, 6);
}