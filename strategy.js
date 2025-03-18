/**
 * Updates strategy control section with tax bracket information
 */
function updateStrategyControls(sheet, taxTables) {
  try {
    // Get the range for the tax bracket limit column
    const taxBracketRange = sheet.getRange("X5:X25");
    
    // Get the years from the strategy controls
    const yearsRange = sheet.getRange("V5:V25");
    const years = yearsRange.getValues();
    
    // For each year with a value, calculate the tax bracket limits
    const limits = [];
    for (let i = 0; i < years.length; i++) {
      if (years[i][0] !== "") {
        // Default to 22% bracket upper limit (common target for Roth conversions)
        let limit = "---";
        if (taxTables && taxTables.federalBrackets) {
          // Find the 22% bracket
          for (let j = 0; j < taxTables.federalBrackets.length; j++) {
            if (Math.abs(taxTables.federalBrackets[j].rate - 0.22) < 0.01) {
              const nextBracketMin = j + 1 < taxTables.federalBrackets.length ? 
                taxTables.federalBrackets[j + 1].min : Infinity;
              limit = nextBracketMin - 1;
              break;
            }
          }
        }
        limits.push([limit]);
      } else {
        limits.push([""]);
      }
    }
    
    // Update the range with the limits
    if (limits.length > 0) {
      taxBracketRange.setValues(limits);
      // Format as currency
      taxBracketRange.setNumberFormat('$#,##0');
    }
    
  } catch (e) {
    console.log('Error updating strategy controls: ' + e);
  }
}

/**
 * Implementation of Roth conversion strategy testing
 */
function testRothConversionStrategy() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputsSheet = ss.getSheetByName('Inputs');
  const taxTablesSheet = ss.getSheetByName('Tax Tables');
  const rmdTableSheet = ss.getSheetByName('RMD Table');
  const modelingSheet = ss.getSheetByName('Withdrawal Modeling');
  
  // Ensure we have a base plan first
  if (modelingSheet.getLastRow() <= 4) {
    SpreadsheetApp.getUi().alert('Please generate a base plan first before testing Roth conversion strategies.');
    return;
  }
  
  // Ask the user which tax bracket to target
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'Roth Conversion Strategy',
    'Which tax bracket would you like to fill up?\n\n' +
    '1: 10% (up to $22,000)\n' +
    '2: 12% (up to $89,450)\n' +
    '3: 22% (up to $190,750)\n' +
    '4: 24% (up to $364,200)\n\n' +
    'Enter a number 1-4:',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  // Get the user's choice
  let bracketChoice = parseInt(response.getResponseText());
  if (isNaN(bracketChoice) || bracketChoice < 1 || bracketChoice > 4) {
    ui.alert('Invalid selection. Please enter a number 1-4.');
    return;
  }
  
  // Get inputs and tax tables
  const inputs = getInputValues(inputsSheet);
  const taxTables = getTaxTables(taxTablesSheet, inputs.filingStatus);
  
  // Get the target bracket limit
  let targetBracketLimit = 0;
  switch (bracketChoice) {
    case 1:
      targetBracketLimit = 22000;
      break;
    case 2:
      targetBracketLimit = 89450;
      break;
    case 3:
      targetBracketLimit = 190750;
      break;
    case 4:
      targetBracketLimit = 364200;
      break;
  }
  
  // Clear existing strategy controls
  modelingSheet.getRange("V5:W25").clear();
  
  // Get the years when Roth conversions make sense (before RMDs start)
  const data = modelingSheet.getRange(4, 1, modelingSheet.getLastRow() - 3, 20).getValues();
  
  // Find pre-RMD years with available 403(b) balance
  const conversionYears = [];
  for (let i = 0; i < data.length; i++) {
    const year = data[i][0];
    const age = data[i][1];
    const contributionBalance = data[i][4];
    const ordinaryIncome = data[i][9] + data[i][10] + data[i][13]; // Pension + Other + 403(b) withdrawal
    
    // Check if before RMD age and has 403(b) balance
    if (age < 73 && contributionBalance > 0) {
      // Calculate how much room is available in the target bracket
      const taxableIncome = Math.max(0, ordinaryIncome - taxTables.standardDeduction);
      const roomInBracket = Math.max(0, targetBracketLimit - taxableIncome);
      
      // Only add if there's room
      if (roomInBracket > 0) {
        conversionYears.push({
          year: year,
          roomInBracket: roomInBracket,
          contributionBalance: contributionBalance
        });
      }
    }
  }
  
  // Update strategy controls with recommended conversion amounts
  for (let i = 0; i < Math.min(conversionYears.length, 20); i++) {
    modelingSheet.getRange(5 + i, 22).setValue(conversionYears[i].year);
    
    // Recommended conversion is min of available room and balance
    const recommendedConversion = Math.min(conversionYears[i].roomInBracket, conversionYears[i].contributionBalance);
    modelingSheet.getRange(5 + i, 23).setValue(recommendedConversion);
  }
  
  // Format and update the tax bracket limits
  updateStrategyControls(modelingSheet, taxTables);
  
  // Ask if the user wants to regenerate the plan with these conversions
  const regenerateResponse = ui.alert(
    'Roth Conversion Strategy',
    'Roth conversion amounts have been added to the Strategy Controls section. ' +
    'Would you like to regenerate the retirement plan with these conversions?',
    ui.ButtonSet.YES_NO
  );
  
  if (regenerateResponse === ui.Button.YES) {
    generateRetirementPlan();
  }
}

/**
 * Implementation of capital gains harvesting strategy
 */
function testCapitalGainsHarvesting() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputsSheet = ss.getSheetByName('Inputs');
  const taxTablesSheet = ss.getSheetByName('Tax Tables');
  const modelingSheet = ss.getSheetByName('Withdrawal Modeling');
  
  // Ensure we have a base plan first
  if (modelingSheet.getLastRow() <= 4) {
    SpreadsheetApp.getUi().alert('Please generate a base plan first before testing capital gains harvesting strategies.');
    return;
  }
  
  // Get inputs and tax tables
  const inputs = getInputValues(inputsSheet);
  const taxTables = getTaxTables(taxTablesSheet, inputs.filingStatus);
  
  // Create a new sheet for the capital gains harvesting strategy
  let cgSheet = ss.getSheetByName('Capital Gains Harvesting');
  if (cgSheet) {
    // Sheet exists, clear it
    cgSheet.clear();
  } else {
    // Create new sheet
    cgSheet = ss.insertSheet('Capital Gains Harvesting');
  }
  
  // Set up the header
  cgSheet.getRange('A1').setValue('Capital Gains Harvesting Strategy');
  cgSheet.getRange('A1:G1').merge().setFontWeight('bold').setFontSize(16);
  
  // Add description
  cgSheet.getRange('A2:G3').merge().setValue(
    'This strategy involves realizing capital gains up to the 0% capital gains tax bracket limit each year. ' +
    'This allows you to reset your cost basis and potentially reduce future taxes when you need to sell assets for income.'
  ).setWrap(true);
  
  // Add column headers
  const headers = [
    'Year', 'Age', 'Taxable Balance', 'Current Cost Basis', 'Unrealized Gains', 
    'Ordinary Income', 'Room in 0% CG Bracket', 'Harvesting Amount', 'New Cost Basis', 'Tax Impact'
  ];
  
  for (let i = 0; i < headers.length; i++) {
    cgSheet.getRange(5, i + 1).setValue(headers[i]);
  }
  
  // Format header row
  cgSheet.getRange(5, 1, 1, headers.length).setFontWeight('bold').setBackground('#f3f3f3');
  
  // Get the 0% capital gains bracket limit
  let zeroCGBracketLimit = 0;
  if (taxTables.capitalGainsBrackets && taxTables.capitalGainsBrackets.length > 0) {
    zeroCGBracketLimit = taxTables.capitalGainsBrackets[1].min; // Index 1 should be the 15% bracket start
  } else {
    // Default to 2023 value if not found
    zeroCGBracketLimit = inputs.filingStatus === 'Married Filing Jointly' ? 89250 : 44625;
  }
  
  // Get the data from the modeling sheet
  const data = modelingSheet.getRange(4, 1, modelingSheet.getLastRow() - 3, 20).getValues();
  
  // Calculate harvesting opportunities
  let taxableCostBasis = inputs.taxableCostBasis || (inputs.taxableBalance * 0.5); // Default to 50% cost basis
  let taxableBalance = inputs.taxableBalance;
  
  const harvestingData = [];
  for (let i = 0; i < data.length; i++) {
    const year = data[i][0];
    const age = data[i][1];
    const thisYearTaxableBalance = data[i][3];
    
    // Skip if balance is too low or after depletion
    if (thisYearTaxableBalance < 1000) continue;
    
    // Calculate unrealized gains
    const unrealizedGains = Math.max(0, thisYearTaxableBalance - taxableCostBasis);
    
    // Calculate ordinary income
    const ordinaryIncome = data[i][9] + data[i][10] + data[i][13]; // Pension + Other + 403(b) withdrawal
    
    // Calculate room in 0% capital gains bracket
    const taxableOrdinaryIncome = Math.max(0, ordinaryIncome - taxTables.standardDeduction);
    const roomIn0CGBracket = Math.max(0, zeroCGBracketLimit - taxableOrdinaryIncome);
    
    // Calculate harvesting amount
    const harvestingAmount = Math.min(roomIn0CGBracket, unrealizedGains);
    
    // Calculate new cost basis
    const newCostBasis = taxableCostBasis + harvestingAmount;
    
    // Calculate tax impact
    const taxImpact = 0; // Zero in the 0% bracket
    
    harvestingData.push([
      year,
      age,
      thisYearTaxableBalance,
      taxableCostBasis,
      unrealizedGains,
      ordinaryIncome,
      roomIn0CGBracket,
      harvestingAmount,
      newCostBasis,
      taxImpact
    ]);
    
    // Update cost basis for next year
    taxableCostBasis = newCostBasis;
    taxableBalance = thisYearTaxableBalance;
  }
  
  // Write harvesting data to sheet
  if (harvestingData.length > 0) {
    cgSheet.getRange(6, 1, harvestingData.length, harvestingData[0].length).setValues(harvestingData);
    
    // Format the data
    cgSheet.getRange(6, 3, harvestingData.length, 8).setNumberFormat('$#,##0');
    
    // Add conditional formatting to highlight good harvesting years
    const harvestingAmountRange = cgSheet.getRange(6, 8, harvestingData.length, 1);
    const goodHarvestingRule = SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThan(5000)
      .setBackground('#d9ead3')
      .build();
    
    const cgRules = cgSheet.getConditionalFormatRules();
    cgRules.push(goodHarvestingRule);
    cgSheet.setConditionalFormatRules(cgRules);
    
    // Create chart
    const harvestingChart = cgSheet.newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(cgSheet.getRange(5, 1, harvestingData.length + 1, 1))
      .addRange(cgSheet.getRange(5, 8, harvestingData.length + 1, 1))
      .setPosition(harvestingData.length + 8, 1, 0, 0)
      .setOption('title', 'Capital Gains Harvesting Opportunities')
      .setOption('legend', {position: 'none'})
      .setOption('vAxes', {0: {title: 'Harvesting Amount ($)'}})
      .setOption('hAxis', {title: 'Year'})
      .build();
    
    cgSheet.insertChart(harvestingChart);
    
    // Add instructions
    cgSheet.getRange(harvestingData.length + 8, 6).setValue('Implementation Instructions:');
    cgSheet.getRange(harvestingData.length + 8, 6).setFontWeight('bold');
    
    cgSheet.getRange(harvestingData.length + 9, 6, 5, 5).merge().setValue(
      '1. Each year, sell investments with gains equal to the "Harvesting Amount"\n' +
      '2. Immediately repurchase similar (but not identical) investments to avoid wash sale rules\n' +
      '3. This resets your cost basis higher without incurring any tax\n' +
      '4. When you eventually need to sell for income, you\'ll have less taxable gain'
    ).setWrap(true);
    
    // Auto-resize columns
    for (let i = 1; i <= headers.length; i++) {
      cgSheet.autoResizeColumn(i);
    }
    
    // Show success message
    SpreadsheetApp.getUi().alert(
      'Capital Gains Harvesting Analysis',
      'Capital gains harvesting opportunities have been calculated and are available in the "Capital Gains Harvesting" tab.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    
    // Activate the sheet
    cgSheet.activate();
  } else {
    SpreadsheetApp.getUi().alert(
      'No Harvesting Opportunities',
      'No significant capital gains harvesting opportunities were found given your inputs.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}


