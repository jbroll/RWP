/**
 * Clears previous data from the modeling sheet
 */
function clearPreviousData(sheet) {
  // Preserve headers in row 3
  const lastRow = Math.max(sheet.getLastRow(), 4);
  const lastCol = sheet.getLastColumn();
  
  if (lastRow > 4) {
    sheet.getRange(4, 1, lastRow - 3, lastCol).clear();
  }
  
  // Also clear any existing charts
  const charts = sheet.getCharts();
  for (let i = 0; i < charts.length; i++) {
    sheet.removeChart(charts[i]);
  }
}

/**
 * Generates year-by-year projections based on inputs
 */
function generateYearByYearProjections(sheet, inputs, taxTables, rmdTable) {
  const currentYear = inputs.currentYear;
  const maxAge = Math.max(inputs.lifeExpectancy1, inputs.lifeExpectancy2);
  const projectionYears = maxAge - inputs.currentAge1 + 1;
  
  // Starting values
  let taxableBalance = inputs.taxableBalance || 0;
  let taxableCostBasis = inputs.taxableCostBasis || taxableBalance * 0.5; // Default to 50% of balance if not provided
  let contributionBalance = inputs.contributionBalance || 0;
  let rothBalance = inputs.rothBalance || 0;
  
  for (let i = 0; i < projectionYears; i++) {
    const year = currentYear + i;
    const ageP1 = inputs.currentAge1 + i;
    const ageP2 = inputs.currentAge2 + i;
    
    // Calculate inflation-adjusted expenses
    const inflationFactor = Math.pow(1 + inputs.inflationRate, i);
    const inflatedExpenses = inputs.totalExpenses * inflationFactor;
    
    // Calculate Social Security income based on start age
    const ssIncome = calculateSocialSecurityIncome(
      ageP1, ageP2, 
      inputs.ssStartAge1, inputs.ssStartAge2,
      inputs.socialSecurity1, inputs.socialSecurity2,
      inputs.inflationRate, i
    );
    
    // Calculate inflation-adjusted pension and other income
    const inflatedPension = (inputs.pensionIncome || 0) * inflationFactor;
    const inflatedOtherIncome = (inputs.otherIncome || 0) * inflationFactor;
    
    // Calculate total income before withdrawals
    const preWithdrawalIncome = ssIncome + inflatedPension + inflatedOtherIncome;
    
    // Calculate withdrawal needed
    const withdrawalNeeded = Math.max(0, inflatedExpenses - preWithdrawalIncome);
    
    // Calculate RMD if applicable
    let rmdAmount = 0;
    if (ageP1 >= 73) {
      rmdAmount = calculateRMD(contributionBalance, ageP1, rmdTable);
    }
    
    // Apply withdrawal strategy (taxable first, then 403b/401k, then Roth)
    const { 
      fromTaxable, 
      fromContribution, 
      fromRoth, 
      capitalGains,
      ordinaryIncome,
      taxableSSIncome,
      federalTax,
      stateTax
    } = calculateWithdrawals(
      withdrawalNeeded,
      rmdAmount,
      taxableBalance,
      taxableCostBasis,
      contributionBalance,
      rothBalance,
      preWithdrawalIncome,
      ssIncome,
      taxTables,
      inputs.stateTaxRate
    );
    
    // Get Roth conversion amount (default to 0, will be overridden if user inputted values)
    const rothConversion = getRothConversionAmount(sheet, year) || 0;
    
    // Calculate total tax
    const totalTax = federalTax + stateTax;
    
    // Calculate net withdrawal (after tax)
    const netWithdrawal = withdrawalNeeded - totalTax;
    
    // Calculate taxable income for tax bracket determination
    const taxableIncome = ordinaryIncome + capitalGains;
    
    // Determine tax bracket
    const taxBracket = determineTaxBracket(ordinaryIncome - taxTables.standardDeduction, taxTables.federalBrackets);
    
    // Update account balances for the next year
    // First, calculate returns on the money that remains after withdrawals
    const taxableReturn = (taxableBalance - fromTaxable) * 
      (inputs.taxableStockPercent * inputs.stockReturn + inputs.taxableBondPercent * inputs.bondReturn);
      
    const contributionReturn = (contributionBalance - fromContribution - rothConversion) * 
      (inputs.contributionStockPercent * inputs.stockReturn + inputs.contributionBondPercent * inputs.bondReturn);
      
    const rothReturn = (rothBalance - fromRoth + rothConversion) * 
      (inputs.contributionStockPercent * inputs.stockReturn + inputs.contributionBondPercent * inputs.bondReturn);
    
    // Update balances for next year
    const nextTaxableBalance = Math.max(0, taxableBalance - fromTaxable + taxableReturn);
    const nextContributionBalance = Math.max(0, contributionBalance - fromContribution - rothConversion + contributionReturn);
    const nextRothBalance = Math.max(0, rothBalance - fromRoth + rothConversion + rothReturn);
    
    // Update cost basis for taxable account
    // Assumption: Withdrawals come from gains first, then basis
    const gainsWithdrawn = Math.min(fromTaxable, taxableBalance - taxableCostBasis);
    const basisWithdrawn = fromTaxable - gainsWithdrawn;
    const nextTaxableCostBasis = Math.max(0, taxableCostBasis - basisWithdrawn);
    
    // Calculate total portfolio value
    const totalPortfolio = nextTaxableBalance + nextContributionBalance + nextRothBalance;
    
    // Write row to sheet
    const rowData = [
      year,
      ageP1,
      ageP2,
      nextTaxableBalance,
      nextContributionBalance,
      nextRothBalance,
      totalPortfolio,
      inflatedExpenses,
      ssIncome,
      inflatedPension,
      inflatedOtherIncome,
      withdrawalNeeded,
      fromTaxable,
      fromContribution,
      fromRoth,
      rothConversion,
      taxableIncome,
      taxBracket,
      totalTax,
      netWithdrawal
    ];
    
    sheet.getRange(i + 4, 1, 1, rowData.length).setValues([rowData]);
    
    // Update values for next iteration
    taxableBalance = nextTaxableBalance;
    taxableCostBasis = nextTaxableCostBasis;
    contributionBalance = nextContributionBalance;
    rothBalance = nextRothBalance;
  }
  
  // Format the sheet
  formatModelingSheet(sheet);
}

/**
 * Calculates Social Security income based on age
 */
function calculateSocialSecurityIncome(ageP1, ageP2, ssStartAge1, ssStartAge2, ss1, ss2, inflationRate, yearIndex) {
  let total = 0;
  
  // Social Security for person 1
  if (ageP1 >= ssStartAge1) {
    // Social Security benefits have COLA adjustments typically matching inflation
    total += (ss1 || 0) * Math.pow(1 + inflationRate, yearIndex);
  }
  
  // Social Security for person 2
  if (ageP2 >= ssStartAge2) {
    total += (ss2 || 0) * Math.pow(1 + inflationRate, yearIndex);
  }
  
  return total;
}

/**
 * Calculates RMD based on age and account balance
 */
function calculateRMD(balance, age, rmdTable) {
  // Get the distribution factor for this age
  let factor = rmdTable[age];
  
  // If factor not found, use approximation
  if (!factor) {
    // Linear interpolation between known values or approximation
    if (age < 73) {
      return 0; // No RMD before age 73
    } else if (age > 120) {
      factor = 2.0; // Maximum age factor
    } else {
      // Approximate the factor using a simple formula
      factor = 18.0 - (age - 80) * 0.35;
      if (factor < 2.0) factor = 2.0;
    }
  }
  
  return balance / factor;
}

/**
 * Gets any user-entered Roth conversion amount for a specific year
 */
function getRothConversionAmount(sheet, year) {
  // Check the strategy controls section for Roth conversion amounts
  try {
    const strategiesData = sheet.getRange("V5:W25").getValues();
    for (let i = 0; i < strategiesData.length; i++) {
      if (strategiesData[i][0] === year) {
        return strategiesData[i][1] || 0;
      }
    }
  } catch (e) {
    console.log('Error getting Roth conversion amount: ' + e);
  }
  
  return 0;
}

/**
 * Calculates withdrawals from different account types and tax implications
 */
function calculateWithdrawals(withdrawalNeeded, rmdAmount, taxableBalance, taxableCostBasis, contributionBalance, rothBalance, otherIncome, ssIncome, taxTables, stateTaxRate) {
  // Start with required withdrawals (RMDs)
  let fromContribution = Math.min(rmdAmount, contributionBalance);
  let remainingNeeded = withdrawalNeeded - fromContribution;
  
  // Then take from taxable accounts
  let fromTaxable = Math.min(remainingNeeded, taxableBalance);
  remainingNeeded -= fromTaxable;
  
  // If more is needed, take additional amounts from 403(b)/401(k)
  let additionalFromContribution = Math.min(remainingNeeded, contributionBalance - fromContribution);
  fromContribution += additionalFromContribution;
  remainingNeeded -= additionalFromContribution;
  
  // Finally, take from Roth if necessary
  let fromRoth = Math.min(remainingNeeded, rothBalance);
  
  // Calculate capital gains (assume withdrawals come from gains first)
  const totalGains = Math.max(0, taxableBalance - taxableCostBasis);
  const capitalGains = Math.min(fromTaxable, totalGains);
  
  // Calculate ordinary income (403b/401k withdrawals, pension, other income)
  const ordinaryIncome = fromContribution + otherIncome;
  
  // Calculate taxable portion of Social Security
  const taxableSSIncome = calculateTaxableSocialSecurity(ordinaryIncome, capitalGains, ssIncome, taxTables);
  
  // Calculate federal tax
  const federalTax = calculateFederalTax(ordinaryIncome + taxableSSIncome - taxTables.standardDeduction, capitalGains, taxTables);
  
  // Calculate state tax (simplified)
  const stateTax = (ordinaryIncome + taxableSSIncome + capitalGains) * (stateTaxRate || 0);
  
  return {
    fromTaxable,
    fromContribution,
    fromRoth,
    capitalGains,
    ordinaryIncome,
    taxableSSIncome,
    federalTax,
    stateTax
  };
}

/**
 * Calculates taxable portion of Social Security benefits
 */
function calculateTaxableSocialSecurity(ordinaryIncome, capitalGains, ssIncome, taxTables) {
  if (!ssIncome) return 0;
  
  const baseAmount = taxTables.ssBaseAmount || 32000; // Default to MFJ if not found
  const thresholdAmount = taxTables.ssThresholdAmount || 44000;
  
  // Calculate provisional income
  const provisionalIncome = ordinaryIncome + capitalGains + (ssIncome * 0.5);
  
  if (provisionalIncome <= baseAmount) {
    // None of SS is taxable
    return 0;
  } else if (provisionalIncome <= thresholdAmount) {
    // Up to 50% of SS can be taxable
    return Math.min(ssIncome * 0.5, (provisionalIncome - baseAmount) * 0.5);
  } else {
    // Up to 85% of SS can be taxable
    const firstTier = Math.min(ssIncome * 0.5, (thresholdAmount - baseAmount) * 0.5);
    const secondTier = Math.min(ssIncome * 0.85 - firstTier, (provisionalIncome - thresholdAmount) * 0.85);
    return firstTier + secondTier;
  }
}

/**
 * Calculates federal tax based on ordinary income and capital gains
 */
function calculateFederalTax(ordinaryIncome, capitalGains, taxTables) {
  // Calculate tax on ordinary income using brackets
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
  
  // Calculate tax on capital gains
  let capitalGainsTax = 0;
  
  if (capitalGains > 0) {
    // First determine which capital gains bracket applies based on ordinary income plus capital gains
    const totalIncome = ordinaryIncome + capitalGains;
    
    for (let i = 0; i < taxTables.capitalGainsBrackets.length; i++) {
      const bracket = taxTables.capitalGainsBrackets[i];
      const nextBracketMin = i < taxTables.capitalGainsBrackets.length - 1 ? 
        taxTables.capitalGainsBrackets[i + 1].min : Infinity;
      
      if (totalIncome > bracket.min) {
        // Calculate how much capital gains fall into this bracket
        const totalInThisBracket = Math.min(totalIncome, nextBracketMin) - Math.max(ordinaryIncome, bracket.min);
        if (totalInThisBracket > 0) {
          capitalGainsTax += totalInThisBracket * bracket.rate;
        }
      }
    }
  }
  
  return ordinaryIncomeTax + capitalGainsTax;
}

/**
 * Determines the tax bracket based on taxable income
 */
function determineTaxBracket(taxableIncome, brackets) {
  for (let i = brackets.length - 1; i >= 0; i--) {
    if (taxableIncome >= brackets[i].min) {
      return (brackets[i].rate * 100).toFixed(1) + '%';
    }
  }
  return '0%';
}

/**
 * Formats the modeling sheet for better readability
 */
function formatModelingSheet(sheet) {
  const lastRow = sheet.getLastRow();
  
  // Only proceed with formatting if we have data rows
  if (lastRow <= 3) {
    return; // No data to format
  }
  
  // Format currency columns
  sheet.getRange(4, 4, lastRow - 3, 3).setNumberFormat('$#,##0');  // Account balances
  sheet.getRange(4, 7, lastRow - 3, 1).setNumberFormat('$#,##0');  // Total portfolio
  sheet.getRange(4, 8, lastRow - 3, 5).setNumberFormat('$#,##0');  // Income and needed
  sheet.getRange(4, 13, lastRow - 3, 4).setNumberFormat('$#,##0'); // Withdrawals and conversion
  sheet.getRange(4, 17, lastRow - 3, 1).setNumberFormat('$#,##0'); // Taxable income
  sheet.getRange(4, 19, lastRow - 3, 2).setNumberFormat('$#,##0'); // Taxes and net withdrawal
  
  // Format tax bracket column
  sheet.getRange(4, 18, lastRow - 3, 1).setHorizontalAlignment('center');
  
  // Add conditional formatting for depleted accounts
  // Create rules for the sheet
  const taxableRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(1000)
    .setBackground('#f4cccc')
    .setRanges([sheet.getRange(4, 4, lastRow - 3, 1)])
    .build();
  
  const contributionRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(1000)
    .setBackground('#f4cccc')
    .setRanges([sheet.getRange(4, 5, lastRow - 3, 1)])
    .build();
    
  const rothRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(1000)
    .setBackground('#f4cccc')
    .setRanges([sheet.getRange(4, 6, lastRow - 3, 1)])
    .build();
  
  // Highlight RMD years
  const rmdRule = SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThanOrEqualTo(73)
    .setBackground('#d9ead3')
    .setRanges([sheet.getRange(4, 2, lastRow - 3, 1)])
    .build();
  
  // Apply all rules to the sheet
  sheet.setConditionalFormatRules([taxableRule, contributionRule, rothRule, rmdRule]);
  
  // Add alternating row colors for better readability
  for (let i = 4; i <= lastRow; i += 2) {
    sheet.getRange(i, 1, 1, 20).setBackground('#f8f9fa');
  }
  
  // Auto-resize columns
  for (let i = 2; i <= 20; i++) {
    sheet.autoResizeColumn(i);
  }
}