/**
 * Test function to verify tax calculations with precisely calculated expected values
 * Run this from the Apps Script editor to check tax calculations
 */
function testTaxCalculations() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let testSheet = ss.getSheetByName('Tax Test Results');
  
  if (testSheet) {
    ss.deleteSheet(testSheet);
  }
  
  testSheet = ss.insertSheet('Tax Test Results');
  
  // Set up headers
  const headers = [
    'Scenario', 'Ordinary Income', 'Capital Gains', 'Filing Status', 
    'Standard Deduction', 'Taxable Ordinary', 'Calculated Tax', 'Expected Tax', 'Difference', 'Pass/Fail'
  ];
  
  testSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  testSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#f3f3f3');
  
  // Get tax tables
  const taxTablesSheet = ss.getSheetByName('Tax Tables');
  if (!taxTablesSheet) {
    testSheet.getRange(2, 1).setValue('ERROR: Tax Tables sheet not found. Please run initialization first.');
    return;
  }
  
  // Test cases for Married Filing Jointly - with precisely calculated expected values
  const mfjTestCases = [
    {
      scenario: 'No Income',
      ordinaryIncome: 0,
      capitalGains: 0,
      expectedTax: 0 // No income = no tax
    },
    {
      scenario: 'Low Income - Below Standard Deduction',
      ordinaryIncome: 20000,
      capitalGains: 0,
      expectedTax: 0 // Below standard deduction
    },
    {
      scenario: 'Low Income - 10% Bracket',
      ordinaryIncome: 30000,
      capitalGains: 0,
      expectedTax: 230 // (30000 - 27700) * 0.10 = 230
    },
    {
      scenario: 'Mid Income - 12% Bracket',
      ordinaryIncome: 50000,
      capitalGains: 0,
      // (22000 - 0) * 0.10 + (50000 - 27700 - 22000) * 0.12
      // = 2200 + 36 = 2236
      expectedTax: 2236
    },
    {
      scenario: 'Mid Income - 22% Bracket',
      ordinaryIncome: 100000,
      capitalGains: 0,
      // (22000 - 0) * 0.10 + (89450 - 22000) * 0.12 + (100000 - 27700 - 89450) * 0.22
      // = 2200 + 8094 + 0 = 10294
      // Note: Since taxable income (72300) is less than 89450, no income falls in 22% bracket
      // = 2200 + (72300 - 22000) * 0.12
      // = 2200 + 6036 = 8236
      expectedTax: 8236
    },
    {
      scenario: 'High Income - 32% Bracket',
      ordinaryIncome: 400000,
      capitalGains: 0,
      // (22000 - 0) * 0.10 + (89450 - 22000) * 0.12 + (190750 - 89450) * 0.22 + 
      // (364200 - 190750) * 0.24 + (400000 - 27700 - 364200) * 0.32
      // = 2200 + 8094 + 22286 + 41628 + 2592 = 76800
      expectedTax: 76800
    },
    {
      scenario: 'Low Income with Capital Gains - 0% CG Rate',
      ordinaryIncome: 27700, // Exactly at standard deduction
      capitalGains: 20000,
      expectedTax: 0 // All capital gains in 0% bracket
    },
    {
      scenario: 'Low Income with Capital Gains - 0% CG Rate',
      ordinaryIncome: 50000,
      capitalGains: 20000,
      // Ordinary income: (22000 * 0.10) + (50000 - 27700 - 22000) * 0.12 = 2236
      // Capital gains: All fall in 0% bracket since (50000 - 27700) + 20000 = 42300 < 89250
      // Total: 2236 + 0 = 2236
      expectedTax: 2236
    },
    {
      scenario: 'Mid Income with Capital Gains - Split CG Rate',
      ordinaryIncome: 80000,
      capitalGains: 20000,
      // Ordinary income: (22000 * 0.10) + (80000 - 27700 - 22000) * 0.12 = 2200 + 3636 = 5836
      // Capital gains: 
      // - Taxable ordinary income = 80000 - 27700 = 52300
      // - Amount in 0% CG bracket: 89250 - 52300 = 36950 (more than enough for all 20000)
      // - So all capital gains are taxed at 0%
      // Total: 5836 + 0 = 5836
      expectedTax: 5836
    },
    {
      scenario: 'Higher Mid Income with Capital Gains - Split CG Rate',
      ordinaryIncome: 100000,
      capitalGains: 20000,
      // Ordinary income: (22000 * 0.10) + (89450 - 22000) * 0.12 + (100000 - 27700 - 89450) * 0.22
      // = 2200 + 8094 + 0 = 10294 (but only 72300 is taxable, so 2200 + 6036 = 8236)
      // Capital gains: 
      // - Taxable ordinary income = 100000 - 27700 = 72300
      // - Amount in 0% CG bracket: 89250 - 72300 = 16950
      // - Amount in 15% CG bracket: 20000 - 16950 = 3050 * 0.15 = 458
      // Total: 8236 + 458 = 8694
      expectedTax: 8694
    },
    {
      scenario: 'High Income with Capital Gains - 15% CG Rate',
      ordinaryIncome: 150000,
      capitalGains: 50000,
      // Ordinary income: (22000 * 0.10) + (89450 - 22000) * 0.12 + (150000 - 27700 - 89450) * 0.22
      // = 2200 + 8094 + 7227 = 17521
      // Capital gains:
      // - Taxable ordinary income = 150000 - 27700 = 122300
      // - Amount in 0% CG bracket: none (122300 > 89250)
      // - Amount in 15% CG bracket: 50000 * 0.15 = 7500
      // Total: 17521 + 7500 = 25021
      expectedTax: 25021
    },
    {
      scenario: 'Very High Income with Capital Gains - 20% CG Rate',
      ordinaryIncome: 600000, 
      capitalGains: 100000,
      // Ordinary income: (22000 * 0.10) + (89450 - 22000) * 0.12 + (190750 - 89450) * 0.22 + 
      // (364200 - 190750) * 0.24 + (462500 - 364200) * 0.32 + (600000 - 27700 - 462500) * 0.35
      // = 2200 + 8094 + 22286 + 41628 + 31456 + 38430 = 144094
      // Capital gains:
      // - Taxable ordinary income = 600000 - 27700 = 572300
      // - Amount in 15% CG bracket: (553850 - 572300) = none
      // - Amount in 20% CG bracket: 100000 * 0.20 = 20000
      // Total: 144094 + 20000 = 164094
      expectedTax: 164094
    }
  ];
  
  // Test cases for Single filers - with precisely calculated expected values
  const singleTestCases = [
    {
      scenario: 'Single - Below Standard Deduction',
      ordinaryIncome: 10000,
      capitalGains: 0,
      expectedTax: 0 // Below standard deduction
    },
    {
      scenario: 'Single - 10% Bracket',
      ordinaryIncome: 20000,
      capitalGains: 0,
      // (20000 - 13850) * 0.10 = 615
      expectedTax: 615
    },
    {
      scenario: 'Single - 12% Bracket',
      ordinaryIncome: 40000,
      capitalGains: 0,
      // (11000 * 0.10) + (40000 - 13850 - 11000) * 0.12
      // = 1100 + 1818 = 2918
      expectedTax: 2918
    },
    {
      scenario: 'Single - With Capital Gains in 0% Bracket',
      ordinaryIncome: 30000,
      capitalGains: 10000,
      // Ordinary income: (11000 * 0.10) + (30000 - 13850 - 11000) * 0.12 = 1100 + 618 = 1718
      // Capital gains: All in 0% bracket (30000 - 13850 + 10000 = 26150 < 44625)
      // Total: 1718 + 0 = 1718
      expectedTax: 1718
    },
    {
      scenario: 'Single - Split CG Brackets',
      ordinaryIncome: 40000,
      capitalGains: 15000,
      // Ordinary income: (11000 * 0.10) + (40000 - 13850 - 11000) * 0.12 = 1100 + 1818 = 2918
      // Capital gains:
      // - Taxable ordinary income = 40000 - 13850 = 26150
      // - Amount in 0% CG bracket: 44625 - 26150 = 18475 (more than the 15000 CG)
      // - Amount in 15% CG bracket: none
      // Total: 2918 + 0 = 2918
      expectedTax: 2918
    },
    {
      scenario: 'Single - Higher Split CG Brackets',
      ordinaryIncome: 50000,
      capitalGains: 20000,
      // Ordinary income: (11000 * 0.10) + (44725 - 11000) * 0.12 + (50000 - 13850 - 44725) * 0.22
      // = 1100 + 4047 + 0 = 5147 (but only 36150 is taxable)
      // = 1100 + (36150 - 11000) * 0.12 = 1100 + 3018 = 4118
      // Capital gains:
      // - Taxable ordinary income = 50000 - 13850 = 36150
      // - Amount in 0% CG bracket: 44625 - 36150 = 8475
      // - Amount in 15% CG bracket: 20000 - 8475 = 11525 * 0.15 = 1729
      // Total: 4118 + 1729 = 5847
      expectedTax: 5847
    }
  ];
  
  // Run test cases for MFJ
  const mfjTaxTables = getTaxTables(taxTablesSheet, 'Married Filing Jointly');
  let row = 2;
  for (const test of mfjTestCases) {
    const taxableOrdinary = Math.max(0, test.ordinaryIncome - mfjTaxTables.standardDeduction);
    const calculatedTax = calculateFederalTax(
      taxableOrdinary, 
      test.capitalGains, 
      mfjTaxTables
    );
    
    const difference = Math.abs(calculatedTax - test.expectedTax);
    const passFail = difference <= 10 ? 'PASS' : 'FAIL';
    
    testSheet.getRange(row, 1, 1, 10).setValues([[
      test.scenario,
      test.ordinaryIncome,
      test.capitalGains,
      'Married Filing Jointly',
      mfjTaxTables.standardDeduction,
      taxableOrdinary,
      calculatedTax,
      test.expectedTax,
      difference,
      passFail
    ]]);
    
    row++;
  }
  
  // Add a separator
  testSheet.getRange(row, 1, 1, 10).setBackground('#d9d9d9');
  row++;
  
  // Run test cases for Single
  const singleTaxTables = getTaxTables(taxTablesSheet, 'Single');
  for (const test of singleTestCases) {
    const taxableOrdinary = Math.max(0, test.ordinaryIncome - singleTaxTables.standardDeduction);
    const calculatedTax = calculateFederalTax(
      taxableOrdinary, 
      test.capitalGains, 
      singleTaxTables
    );
    
    const difference = Math.abs(calculatedTax - test.expectedTax);
    const passFail = difference <= 10 ? 'PASS' : 'FAIL';
    
    testSheet.getRange(row, 1, 1, 10).setValues([[
      test.scenario,
      test.ordinaryIncome,
      test.capitalGains,
      'Single',
      singleTaxTables.standardDeduction,
      taxableOrdinary,
      calculatedTax,
      test.expectedTax,
      difference,
      passFail
    ]]);
    
    row++;
  }
  
  // Add a separator and summary
  testSheet.getRange(row, 1, 1, 10).setBackground('#d9d9d9');
  row++;
  
  // Format the results
  testSheet.getRange(2, 2, row - 2, 5).setNumberFormat('$#,##0');
  testSheet.getRange(2, 7, row - 2, 2).setNumberFormat('$#,##0.00');
  
  // Add conditional formatting for pass/fail
  const range = testSheet.getRange(2, 10, row - 2, 1);
  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('PASS')
      .setBackground('#d9ead3')
      .setRanges([range])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('FAIL')
      .setBackground('#f4cccc')
      .setRanges([range])
      .build()
  ];
  testSheet.setConditionalFormatRules(rules);
  
  // Auto-resize columns
  for (let i = 1; i <= headers.length; i++) {
    testSheet.autoResizeColumn(i);
  }
  
  // Show the test sheet
  testSheet.activate();
  
  // Log completion
  console.log('Tax calculation tests completed. Results are in the Tax Test Results sheet.');
}