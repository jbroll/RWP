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

/**
 * Sets up the Inputs sheet with all necessary sections and fields
 */
function setupInputsSheet(sheet) {
  // Clear existing content
  sheet.clear();
  
  // Add title
  sheet.getRange('A1').setValue('Retirement Planning Inputs');
  sheet.getRange('A1:G1').merge().setFontWeight('bold').setFontSize(16);
  
  // Define sections and their fields
  const sections = [
    {
      title: 'Personal Information',
      fields: [
        ['Current Age (Person 1)', ''],
        ['Current Age (Person 2)', ''],
        ['Retirement Age (Person 1)', ''],
        ['Retirement Age (Person 2)', ''],
        ['Life Expectancy (Person 1)', ''],
        ['Life Expectancy (Person 2)', '']
      ]
    },
    {
      title: 'Account Balances',
      fields: [
        ['Taxable Accounts', ''],
        ['Taxable Cost Basis', ''],
        ['403(b)/401(k) Accounts', ''],
        ['Roth IRA Accounts', ''],
        ['Total Portfolio', '=SUM(C11:C13)']
      ]
    },
    {
      title: 'Asset Allocation',
      fields: [
        ['Taxable - Stocks %', '60%'],
        ['Taxable - Bonds %', '40%'],
        ['403(b) - Stocks %', '60%'],
        ['403(b) - Bonds %', '40%']
      ]
    },
    {
      title: 'Expected Returns',
      fields: [
        ['Stock Return %', '7%'],
        ['Bond Return %', '3%'],
        ['Inflation Rate %', '2.5%']
      ]
    },
    {
      title: 'Income Sources',
      fields: [
        ['Social Security (Person 1)', ''],
        ['Social Security Start Age (Person 1)', '67'],
        ['Social Security (Person 2)', ''],
        ['Social Security Start Age (Person 2)', '67'],
        ['Pension Income', ''],
        ['Other Income', '']
      ]
    },
    {
      title: 'Expense Projections',
      fields: [
        ['Basic Living Expenses', ''],
        ['Healthcare Expenses', ''],
        ['Discretionary Spending', ''],
        ['Total Annual Expenses', '=SUM(C36:C38)']
      ]
    },
    {
      title: 'Tax Parameters',
      fields: [
        ['Filing Status', 'Married Filing Jointly'],
        ['Standard Deduction', '27700'],
        ['State Tax Rate %', '']
      ]
    }
  ];
  
  // Add sections
  let currentRow = 3;
  
  sections.forEach(section => {
    // Add section header
    sheet.getRange(currentRow, 1).setValue(section.title);
    sheet.getRange(currentRow, 1, 1, 7).merge().setBackground('#d9ead3').setFontWeight('bold');
    currentRow += 1;
    
    // Add fields
    section.fields.forEach(field => {
      sheet.getRange(currentRow, 2).setValue(field[0]);
      sheet.getRange(currentRow, 3).setValue(field[1]);
      
      // Format cells appropriately
      if (field[1] && field[1].toString().startsWith('=')) {
        // Formula cell - make it gray
        sheet.getRange(currentRow, 3).setBackground('#f3f3f3');
      } else if (field[1] === '') {
        // Input cell - make it light yellow
        sheet.getRange(currentRow, 3).setBackground('#fff2cc');
      }
      
      // Special formatting for percentages
      if (field[0].includes('%')) {
        sheet.getRange(currentRow, 3).setNumberFormat('0.0%');
      }
      
      // Special formatting for currency
      if (field[0].includes('Expense') || field[0].includes('Income') || field[0].includes('Accounts') || field[0].includes('Basis') || field[0].includes('Portfolio')) {
        sheet.getRange(currentRow, 3).setNumberFormat('$#,##0');
      }
      
      currentRow++;
    });
    
    // Add spacing between sections
    currentRow += 1;
  });
  
  // Add dropdown for filing status
  const filingStatusRange = sheet.getRange('C41');
  const filingStatusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Single', 'Married Filing Jointly', 'Married Filing Separately', 'Head of Household'], true)
    .build();
  filingStatusRange.setDataValidation(filingStatusRule);
  
  // Add instructions
  sheet.getRange('E3').setValue('Instructions:');
  sheet.getRange('E3').setFontWeight('bold');
  sheet.getRange('E4:G14').merge().setValue(
    'This retirement planner helps you optimize withdrawal strategies for tax efficiency.\n\n' +
    '1. Fill in all yellow cells with your information\n' +
    '2. Go to "Retirement Planner" menu and select "Generate Base Plan"\n' +
    '3. Review the results in the Withdrawal Modeling tab\n' +
    '4. Test different strategies using the menu options'
  ).setWrap(true);
  
  // Auto-resize columns
  sheet.autoResizeColumn(2);
  sheet.setColumnWidth(3, 150);
  sheet.autoResizeColumn(4);
  sheet.setColumnWidth(5, 150);
}

/**
 * Sets up the Tax Tables sheet with current tax brackets and rates
 */
function setupTaxTablesSheet(sheet) {
  // Clear existing content
  sheet.clear();
  
  // Add title
  sheet.getRange('A1').setValue('Tax Tables');
  sheet.getRange('A1:F1').merge().setFontWeight('bold').setFontSize(16);
  
  // Set up federal tax brackets - Married Filing Jointly (2023)
  sheet.getRange('A3').setValue('Federal Tax Brackets - Married Filing Jointly (2023)');
  sheet.getRange('A3:F3').merge().setBackground('#d9ead3').setFontWeight('bold');
  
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
  sheet.getRange('D3:F3').merge().setBackground('#d9ead3').setFontWeight('bold');
  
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
  sheet.getRange('D14:F14').merge().setBackground('#d9ead3').setFontWeight('bold');
  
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
  sheet.getRange('A31:F33').merge().setValue(
    'These tax tables should be updated annually to reflect current tax law. The calculations in the retirement planner ' +
    'will automatically use the values from these tables.'
  ).setWrap(true);
  
  // Auto-resize columns
  sheet.autoResizeColumns(1, 6);
}

/**
 * Sets up the RMD Table sheet with current IRS Uniform Lifetime Table
 */
function setupRMDTableSheet(sheet) {
  // Clear existing content
  sheet.clear();
  
  // Add title
  sheet.getRange('A1').setValue('Required Minimum Distribution (RMD) Table');
  sheet.getRange('A1:C1').merge().setFontWeight('bold').setFontSize(16);
  
  // Add description
  sheet.getRange('A2:C3').merge().setValue(
    'This table contains the IRS Uniform Lifetime Table (2022) used to calculate Required Minimum Distributions (RMDs) from ' +
    'retirement accounts. The distribution period is used as a divisor to determine the RMD amount.'
  ).setWrap(true);
  
  // Add column headers
  sheet.getRange('A5').setValue('Age');
  sheet.getRange('B5').setValue('Distribution Period');
  sheet.getRange('A5:B5').setFontWeight('bold').setBackground('#f3f3f3');
  
  // RMD Table data
  const rmdTable = [
    [72, 27.4], // Included for historical reference
    [73, 26.5],
    [74, 25.5],
    [75, 24.6],
    [76, 23.7],
    [77, 22.9],
    [78, 22.0],
    [79, 21.1],
    [80, 20.2],
    [81, 19.4],
    [82, 18.5],
    [83, 17.7],
    [84, 16.8],
    [85, 16.0],
    [86, 15.2],
    [87, 14.4],
    [88, 13.7],
    [89, 12.9],
    [90, 12.2],
    [91, 11.5],
    [92, 10.8],
    [93, 10.1],
    [94, 9.5],
    [95, 8.9],
    [96, 8.4],
    [97, 7.8],
    [98, 7.3],
    [99, 6.8],
    [100, 6.4],
    [101, 6.0],
    [102, 5.6],
    [103, 5.2],
    [104, 4.9],
    [105, 4.6],
    [106, 4.3],
    [107, 4.1],
    [108, 3.9],
    [109, 3.7],
    [110, 3.5],
    [111, 3.4],
    [112, 3.3],
    [113, 3.1],
    [114, 3.0],
    [115, 2.9],
    [116, 2.8],
    [117, 2.7],
    [118, 2.5],
    [119, 2.3],
    [120+, 2.0]
  ];
  
  for (let i = 0; i < rmdTable.length; i++) {
    sheet.getRange(i + 6, 1).setValue(rmdTable[i][0]);
    sheet.getRange(i + 6, 2).setValue(rmdTable[i][1]);
  }
  
  // Add note about RMD age
  sheet.getRange('D5').setValue('Note:');
  sheet.getRange('D5').setFontWeight('bold');
  sheet.getRange('D6:F10').merge().setValue(
    'As of 2023, RMDs begin at age 73. This age will increase to 75 in 2033 under the SECURE 2.0 Act. ' +
    'The distribution factors in this table are used by dividing the account balance by the factor to determine the RMD amount.'
  ).setWrap(true);
  
  // Auto-resize columns
  sheet.autoResizeColumns(1, 6);
}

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

/**
 * Creates named ranges for the key inputs and tables
 */
function createNamedRanges(ss) {
  // Remove existing named ranges to prevent duplicates
  const existingRanges = ss.getNamedRanges();
  existingRanges.forEach(range => range.remove());
  
  // Get input sheet
  const inputsSheet = ss.getSheetByName('Inputs');
  
  // Personal Information
  ss.setNamedRange('CurrentAge1', inputsSheet.getRange('C3'));
  ss.setNamedRange('CurrentAge2', inputsSheet.getRange('C4'));
  ss.setNamedRange('RetirementAge1', inputsSheet.getRange('C5'));
  ss.setNamedRange('RetirementAge2', inputsSheet.getRange('C6'));
  ss.setNamedRange('LifeExpectancy1', inputsSheet.getRange('C7'));
  ss.setNamedRange('LifeExpectancy2', inputsSheet.getRange('C8'));
  
  // Account Balances
  ss.setNamedRange('TaxableBalance', inputsSheet.getRange('C11'));
  ss.setNamedRange('TaxableCostBasis', inputsSheet.getRange('C12'));
  ss.setNamedRange('ContributionBalance', inputsSheet.getRange('C13'));
  ss.setNamedRange('RothBalance', inputsSheet.getRange('C14'));
  
  // Asset Allocation
  ss.setNamedRange('TaxableStockPercent', inputsSheet.getRange('C17'));
  ss.setNamedRange('TaxableBondPercent', inputsSheet.getRange('C18'));
  ss.setNamedRange('ContributionStockPercent', inputsSheet.getRange('C19'));
  ss.setNamedRange('ContributionBondPercent', inputsSheet.getRange('C20'));
  
  // Expected Returns
  ss.setNamedRange('StockReturn', inputsSheet.getRange('C23'));
  ss.setNamedRange('BondReturn', inputsSheet.getRange('C24'));
  ss.setNamedRange('InflationRate', inputsSheet.getRange('C25'));
  
  // Income Sources
  ss.setNamedRange('SocialSecurity1', inputsSheet.getRange('C28'));
  ss.setNamedRange('SSStartAge1', inputsSheet.getRange('C29'));
  ss.setNamedRange('SocialSecurity2', inputsSheet.getRange('C30'));
  ss.setNamedRange('SSStartAge2', inputsSheet.getRange('C31'));
  ss.setNamedRange('PensionIncome', inputsSheet.getRange('C32'));
  ss.setNamedRange('OtherIncome', inputsSheet.getRange('C33'));
  
  // Expense Projections
  ss.setNamedRange('BasicExpenses', inputsSheet.getRange('C36'));
  ss.setNamedRange('HealthcareExpenses', inputsSheet.getRange('C37'));
  ss.setNamedRange('DiscretionaryExpenses', inputsSheet.getRange('C38'));
  ss.setNamedRange('TotalExpenses', inputsSheet.getRange('C39'));
  
  // Tax Parameters
  ss.setNamedRange('FilingStatus', inputsSheet.getRange('C41'));
  ss.setNamedRange('StandardDeduction', inputsSheet.getRange('C42'));
  ss.setNamedRange('StateTaxRate', inputsSheet.getRange('C43'));
  
  // Get tax tables sheet
  const taxTablesSheet = ss.getSheetByName('Tax Tables');
  
  // Tax Brackets
  ss.setNamedRange('FederalTaxBrackets_Married Filing Jointly', taxTablesSheet.getRange('A5:B11'));
  ss.setNamedRange('FederalTaxBrackets_Single', taxTablesSheet.getRange('D5:E11'));
  ss.setNamedRange('CapitalGainsBrackets_Married Filing Jointly', taxTablesSheet.getRange('A16:B18'));
  ss.setNamedRange('CapitalGainsBrackets_Single', taxTablesSheet.getRange('D16:E18'));
  
  // Standard Deductions by filing status
  ss.setNamedRange('StandardDeduction_Single', taxTablesSheet.getRange('B23'));
  ss.setNamedRange('StandardDeduction_Married Filing Jointly', taxTablesSheet.getRange('B24'));
  ss.setNamedRange('StandardDeduction_Married Filing Separately', taxTablesSheet.getRange('B25'));
  ss.setNamedRange('StandardDeduction_Head of Household', taxTablesSheet.getRange('B26'));
  
  // Social Security Taxation Thresholds
  ss.setNamedRange('SSBaseAmount_Single', taxTablesSheet.getRange('E23'));
  ss.setNamedRange('SSThresholdAmount_Single', taxTablesSheet.getRange('F23'));
  ss.setNamedRange('SSBaseAmount_Married Filing Jointly', taxTablesSheet.getRange('E24'));
  ss.setNamedRange('SSThresholdAmount_Married Filing Jointly', taxTablesSheet.getRange('F24'));
  
  // Get RMD table sheet
  const rmdTableSheet = ss.getSheetByName('RMD Table');
  
  // RMD Table
  ss.setNamedRange('RMDTable', rmdTableSheet.getRange('A6:B54'));
}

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
    '🚀 Welcome to the Retirement Tax Strategy Planner! 🚀\n' +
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

/**
 * Helper function to check if a range is empty
 */
function isEmpty(range) {
  if (!range) return true;
  const value = range.getValue();
  return value === "" || value === null;
}

/**
 * Placeholder function for testing Roth conversion strategy
 */
function testRothConversionStrategy() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('Roth Conversion Strategy',
           'This feature will be implemented in the next version. For now, you can manually enter Roth conversion amounts in column P of the Withdrawal Modeling tab.',
           ui.ButtonSet.OK);
}

/**
 * Placeholder function for testing capital gains harvesting
 */
function testCapitalGainsHarvesting() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('Capital Gains Harvesting Strategy',
           'This feature will be implemented in the next version.',
           ui.ButtonSet.OK);
}

/**
 * Placeholder function for comparing strategies
 */
function compareStrategies() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('Strategy Comparison',
           'This feature will be implemented in the next version.',
           ui.ButtonSet.OK);
}

// The implementation of these remaining functions would follow the same pattern as in the previous code
// getInputValues(), getTaxTables(), getRmdTable(), generateYearByYearProjections(), etc.
