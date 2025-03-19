/**
 * Sets example values in all input fields
 */
function setExampleValues() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Define example values structure similar to what getInputValues returns
  const exampleInputs = {
    // Personal Information
    currentAge1: 62,
    currentAge2: 60,
    retirementAge1: 65,
    retirementAge2: 65,
    lifeExpectancy1: 90,
    lifeExpectancy2: 92,
    
    // Account Balances
    taxableBalance: 350000,
    taxableCostBasis: 200000,
    contributionBalance: 850000,
    rothBalance: 200000,
    
    // Asset Allocation
    taxableStockPercent: 0.6,
    taxableBondPercent: 0.4,
    contributionStockPercent: 0.5,
    contributionBondPercent: 0.5,
    
    // Expected Returns
    stockReturn: 0.07,
    bondReturn: 0.03,
    inflationRate: 0.025,
    
    // Income Sources
    socialSecurity1: 32000,
    ssStartAge1: 67,
    socialSecurity2: 24000,
    ssStartAge2: 67,
    pensionIncome: 18000,
    otherIncome: 5000,
    
    // Expense Projections
    basicExpenses: 60000,
    healthcareExpenses: 15000,
    discretionaryExpenses: 20000,
    
    // Tax Parameters
    filingStatus: "Married Filing Jointly",
    standardDeduction: 27700,
    stateTaxRate: 0.05
  };
  
  // Call setInputValues with our example data
  setInputValues(exampleInputs);
  
  // Show success message
  SpreadsheetApp.getUi().alert('Example values have been loaded. You can now generate a retirement plan based on these sample inputs.');
}

/**
 * Sets values to input fields using named ranges
 * @param {Object} inputs - Object containing input values
 */
function setInputValues(inputs) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Function to safely set value to a named range
  const setNamedRangeValue = (rangeName, value) => {
    try {
      const range = ss.getRangeByName(rangeName);
      if (range) {
        range.setValue(value);
      } else {
        console.log('Named range not found: ' + rangeName);
        
        // Fallback to finding by label
        const inputsSheet = ss.getSheetByName('Inputs');
        const data = inputsSheet.getDataRange().getValues();
        for (let i = 0; i < data.length; i++) {
          const row = data[i];
          for (let j = 0; j < row.length; j++) {
            if (row[j] && row[j].toString().includes(rangeName)) {
              inputsSheet.getRange(i + 1, j + 2).setValue(value);
              break;
            }
          }
        }
      }
    } catch (e) {
      console.log('Error setting value for ' + rangeName + ': ' + e);
    }
  };
  
  // Set each input value
  if (inputs.currentAge1 !== undefined) setNamedRangeValue('CurrentAge1', inputs.currentAge1);
  if (inputs.currentAge2 !== undefined) setNamedRangeValue('CurrentAge2', inputs.currentAge2);
  if (inputs.retirementAge1 !== undefined) setNamedRangeValue('RetirementAge1', inputs.retirementAge1);
  if (inputs.retirementAge2 !== undefined) setNamedRangeValue('RetirementAge2', inputs.retirementAge2);
  if (inputs.lifeExpectancy1 !== undefined) setNamedRangeValue('LifeExpectancy1', inputs.lifeExpectancy1);
  if (inputs.lifeExpectancy2 !== undefined) setNamedRangeValue('LifeExpectancy2', inputs.lifeExpectancy2);
  
  if (inputs.taxableBalance !== undefined) setNamedRangeValue('TaxableBalance', inputs.taxableBalance);
  if (inputs.taxableCostBasis !== undefined) setNamedRangeValue('TaxableCostBasis', inputs.taxableCostBasis);
  if (inputs.contributionBalance !== undefined) setNamedRangeValue('ContributionBalance', inputs.contributionBalance);
  if (inputs.rothBalance !== undefined) setNamedRangeValue('RothBalance', inputs.rothBalance);
  
  if (inputs.taxableStockPercent !== undefined) setNamedRangeValue('TaxableStockPercent', inputs.taxableStockPercent);
  if (inputs.taxableBondPercent !== undefined) setNamedRangeValue('TaxableBondPercent', inputs.taxableBondPercent);
  if (inputs.contributionStockPercent !== undefined) setNamedRangeValue('ContributionStockPercent', inputs.contributionStockPercent);
  if (inputs.contributionBondPercent !== undefined) setNamedRangeValue('ContributionBondPercent', inputs.contributionBondPercent);
  
  if (inputs.stockReturn !== undefined) setNamedRangeValue('StockReturn', inputs.stockReturn);
  if (inputs.bondReturn !== undefined) setNamedRangeValue('BondReturn', inputs.bondReturn);
  if (inputs.inflationRate !== undefined) setNamedRangeValue('InflationRate', inputs.inflationRate);
  
  if (inputs.socialSecurity1 !== undefined) setNamedRangeValue('SocialSecurity1', inputs.socialSecurity1);
  if (inputs.ssStartAge1 !== undefined) setNamedRangeValue('SSStartAge1', inputs.ssStartAge1);
  if (inputs.socialSecurity2 !== undefined) setNamedRangeValue('SocialSecurity2', inputs.socialSecurity2);
  if (inputs.ssStartAge2 !== undefined) setNamedRangeValue('SSStartAge2', inputs.ssStartAge2);
  if (inputs.pensionIncome !== undefined) setNamedRangeValue('PensionIncome', inputs.pensionIncome);
  if (inputs.otherIncome !== undefined) setNamedRangeValue('OtherIncome', inputs.otherIncome);
  
  if (inputs.basicExpenses !== undefined) setNamedRangeValue('BasicExpenses', inputs.basicExpenses);
  if (inputs.healthcareExpenses !== undefined) setNamedRangeValue('HealthcareExpenses', inputs.healthcareExpenses);
  if (inputs.discretionaryExpenses !== undefined) setNamedRangeValue('DiscretionaryExpenses', inputs.discretionaryExpenses);
  
  if (inputs.filingStatus !== undefined) setNamedRangeValue('FilingStatus', inputs.filingStatus);
  if (inputs.standardDeduction !== undefined) setNamedRangeValue('StandardDeduction', inputs.standardDeduction);
  if (inputs.stateTaxRate !== undefined) setNamedRangeValue('StateTaxRate', inputs.stateTaxRate);
}