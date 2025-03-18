/**
 * Gets all input values from the Inputs sheet using named ranges
 */
function getInputValues(sheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputs = {};
  
  // Personal Information
  inputs.currentAge1 = getNamedRangeValue(ss, 'CurrentAge1');
  inputs.currentAge2 = getNamedRangeValue(ss, 'CurrentAge2');
  inputs.retirementAge1 = getNamedRangeValue(ss, 'RetirementAge1');
  inputs.retirementAge2 = getNamedRangeValue(ss, 'RetirementAge2');
  inputs.lifeExpectancy1 = getNamedRangeValue(ss, 'LifeExpectancy1');
  inputs.lifeExpectancy2 = getNamedRangeValue(ss, 'LifeExpectancy2');
  
  // Account Balances
  inputs.taxableBalance = getNamedRangeValue(ss, 'TaxableBalance');
  inputs.taxableCostBasis = getNamedRangeValue(ss, 'TaxableCostBasis');
  inputs.contributionBalance = getNamedRangeValue(ss, 'ContributionBalance');
  inputs.rothBalance = getNamedRangeValue(ss, 'RothBalance');
  
  // Asset Allocation
  inputs.taxableStockPercent = getNamedRangeValue(ss, 'TaxableStockPercent');
  inputs.taxableBondPercent = getNamedRangeValue(ss, 'TaxableBondPercent');
  inputs.contributionStockPercent = getNamedRangeValue(ss, 'ContributionStockPercent');
  inputs.contributionBondPercent = getNamedRangeValue(ss, 'ContributionBondPercent');
  
  // Expected Returns
  inputs.stockReturn = getNamedRangeValue(ss, 'StockReturn');
  inputs.bondReturn = getNamedRangeValue(ss, 'BondReturn');
  inputs.inflationRate = getNamedRangeValue(ss, 'InflationRate');
  
  // Income Sources
  inputs.socialSecurity1 = getNamedRangeValue(ss, 'SocialSecurity1');
  inputs.ssStartAge1 = getNamedRangeValue(ss, 'SSStartAge1');
  inputs.socialSecurity2 = getNamedRangeValue(ss, 'SocialSecurity2');
  inputs.ssStartAge2 = getNamedRangeValue(ss, 'SSStartAge2');
  inputs.pensionIncome = getNamedRangeValue(ss, 'PensionIncome');
  inputs.otherIncome = getNamedRangeValue(ss, 'OtherIncome');
  
  // Expense Projections
  inputs.basicExpenses = getNamedRangeValue(ss, 'BasicExpenses');
  inputs.healthcareExpenses = getNamedRangeValue(ss, 'HealthcareExpenses');
  inputs.discretionaryExpenses = getNamedRangeValue(ss, 'DiscretionaryExpenses');
  inputs.totalExpenses = inputs.basicExpenses + inputs.healthcareExpenses + inputs.discretionaryExpenses;
  
  // Tax Parameters
  inputs.filingStatus = getNamedRangeValue(ss, 'FilingStatus');
  inputs.standardDeduction = getNamedRangeValue(ss, 'StandardDeduction');
  inputs.stateTaxRate = getNamedRangeValue(ss, 'StateTaxRate');
  
  // Get current year
  inputs.currentYear = new Date().getFullYear();
  
  return inputs;
}

