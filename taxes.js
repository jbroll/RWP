/**
 * Gets tax tables from the Tax Tables sheet based on filing status
 */
function getTaxTables(sheet, filingStatus) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const taxTables = {};
  
  // Convert filing status to remove spaces for named ranges
  const formattedFilingStatus = filingStatus.replace(/ /g, '');
  
  // Get federal income tax brackets
  try {
    const bracketRange = ss.getRangeByName('FederalTaxBrackets_' + formattedFilingStatus);
    const values = bracketRange.getValues();
    taxTables.federalBrackets = values.map(row => ({min: row[0], rate: row[1]}));
  } catch (e) {
    console.error('Error getting federal tax brackets: ' + e);
    throw new Error('Could not retrieve federal tax brackets. Please run initialization first.');
  }
  
  // Get capital gains brackets
  try {
    const cgRange = ss.getRangeByName('CapitalGainsBrackets_' + formattedFilingStatus);
    const values = cgRange.getValues();
    taxTables.capitalGainsBrackets = values.map(row => ({min: row[0], rate: row[1]}));
  } catch (e) {
    console.error('Error getting capital gains brackets: ' + e);
    throw new Error('Could not retrieve capital gains brackets. Please run initialization first.');
  }
  
  // Get standard deduction
  try {
    taxTables.standardDeduction = ss.getRangeByName('StandardDeduction_' + formattedFilingStatus).getValue();
  } catch (e) {
    console.error('Error getting standard deduction: ' + e);
    throw new Error('Could not retrieve standard deduction. Please run initialization first.');
  }
  
  // Get Social Security taxation thresholds
  try {
    taxTables.ssBaseAmount = ss.getRangeByName('SSBaseAmount_' + formattedFilingStatus).getValue();
    taxTables.ssThresholdAmount = ss.getRangeByName('SSThresholdAmount_' + formattedFilingStatus).getValue();
  } catch (e) {
    console.error('Error getting SS taxation thresholds: ' + e);
    throw new Error('Could not retrieve Social Security taxation thresholds. Please run initialization first.');
  }
  
  return taxTables;
}

/**
 * Calculates federal tax based on taxable ordinary income and capital gains
 * This implementation follows the reference function in testTaxes.js
 */
function calculateFederalTax(ordinaryIncome, capitalGains, taxTables) {
  // Step 1: Calculate tax on ordinary income using progressive brackets
  let ordinaryIncomeTax = 0;
  
  if (ordinaryIncome > 0) {
    for (let i = 0; i < taxTables.federalBrackets.length; i++) {
      const bracket = taxTables.federalBrackets[i];
      const nextBracketMin = i < taxTables.federalBrackets.length - 1 ? 
        taxTables.federalBrackets[i + 1].min : Infinity;
      
      if (ordinaryIncome > bracket.min) {
        const amountInBracket = Math.min(ordinaryIncome - bracket.min, nextBracketMin - bracket.min);
        ordinaryIncomeTax += amountInBracket * bracket.rate;
      }
    }
  }
  
  // Step 2: Calculate tax on capital gains
  // Capital gains use special rates (0%, 15%, 20%) and "stack on top" of ordinary income
  let capitalGainsTax = 0;
  
  if (capitalGains > 0) {
    // Process each capital gains bracket
    for (let i = 0; i < taxTables.capitalGainsBrackets.length; i++) {
      const cgBracket = taxTables.capitalGainsBrackets[i];
      const nextCGBracketMin = i < taxTables.capitalGainsBrackets.length - 1 ? 
        taxTables.capitalGainsBrackets[i + 1].min : Infinity;
      
      // Determine how much of capital gains falls into this bracket
      // This considers the "stacking order" - ordinary income fills brackets first
      const startingPoint = Math.max(cgBracket.min, ordinaryIncome);
      const endingPoint = Math.min(nextCGBracketMin, ordinaryIncome + capitalGains);
      
      if (endingPoint > startingPoint) {
        const amountInBracket = endingPoint - startingPoint;
        capitalGainsTax += amountInBracket * cgBracket.rate;
      }
    }
  }
  
  // Step 3: Return total tax (ordinary income tax + capital gains tax)
  return Math.round(ordinaryIncomeTax + capitalGainsTax);
}