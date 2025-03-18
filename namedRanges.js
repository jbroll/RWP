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


