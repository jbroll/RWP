
/**
 * Sets up the Inputs sheet with all necessary sections and fields
 * With improved parameterization for named ranges and dropdowns
 */
function setupInputsSheet(sheet) {
  // Clear existing content
  sheet.clear();
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Add title
  sheet.getRange('A1').setValue('Retirement Planning Inputs')
    .setFontWeight('bold').setFontSize(16);
  
  // Define sections and their fields with named ranges and dropdown options
  const sections = [
    {
      title: 'Personal Information',
      fields: [
        {label: 'Current Age (Person 1)', value: '', namedRange: 'CurrentAge1'},
        {label: 'Current Age (Person 2)', value: '', namedRange: 'CurrentAge2'},
        {label: 'Retirement Age (Person 1)', value: '', namedRange: 'RetirementAge1'},
        {label: 'Retirement Age (Person 2)', value: '', namedRange: 'RetirementAge2'},
        {label: 'Life Expectancy (Person 1)', value: '', namedRange: 'LifeExpectancy1'},
        {label: 'Life Expectancy (Person 2)', value: '', namedRange: 'LifeExpectancy2'}
      ]
    },
    {
      title: 'Account Balances',
      fields: [
        {label: 'Taxable Accounts', value: '', namedRange: 'TaxableBalance'},
        {label: 'Taxable Cost Basis', value: '', namedRange: 'TaxableCostBasis'},
        {label: '403(b)/401(k) Accounts', value: '', namedRange: 'ContributionBalance'},
        {label: 'Roth IRA Accounts', value: '', namedRange: 'RothBalance'},
        {label: 'Total Portfolio', value: '=SUM(C11:C13)', namedRange: 'TotalPortfolio'}
      ]
    },
    {
      title: 'Asset Allocation',
      fields: [
        {label: 'Taxable - Stocks %', value: '60%', namedRange: 'TaxableStockPercent'},
        {label: 'Taxable - Bonds %', value: '40%', namedRange: 'TaxableBondPercent'},
        {label: '403(b) - Stocks %', value: '60%', namedRange: 'ContributionStockPercent'},
        {label: '403(b) - Bonds %', value: '40%', namedRange: 'ContributionBondPercent'}
      ]
    },
    {
      title: 'Expected Returns',
      fields: [
        {label: 'Stock Return %', value: '7%', namedRange: 'StockReturn'},
        {label: 'Bond Return %', value: '3%', namedRange: 'BondReturn'},
        {label: 'Inflation Rate %', value: '2.5%', namedRange: 'InflationRate'}
      ]
    },
    {
      title: 'Income Sources',
      fields: [
        {label: 'Social Security (Person 1)', value: '', namedRange: 'SocialSecurity1'},
        {label: 'Social Security Start Age (Person 1)', value: '67', namedRange: 'SSStartAge1'},
        {label: 'Social Security (Person 2)', value: '', namedRange: 'SocialSecurity2'},
        {label: 'Social Security Start Age (Person 2)', value: '67', namedRange: 'SSStartAge2'},
        {label: 'Pension Income', value: '', namedRange: 'PensionIncome'},
        {label: 'Other Income', value: '', namedRange: 'OtherIncome'}
      ]
    },
    {
      title: 'Expense Projections',
      fields: [
        {label: 'Basic Living Expenses', value: '', namedRange: 'BasicExpenses'},
        {label: 'Healthcare Expenses', value: '', namedRange: 'HealthcareExpenses'},
        {label: 'Discretionary Spending', value: '', namedRange: 'DiscretionaryExpenses'},
        {label: 'Total Annual Expenses', value: '=BasicExpenses+HealthcareExpenses+DiscretionaryExpenses', namedRange: 'TotalExpenses'}
      ]
    },
    {
      title: 'Tax Parameters',
      fields: [
        {
          label: 'Filing Status', 
          value: ['Single', 'Married Filing Jointly', 'Married Filing Separately', 'Head of Household'],
          default: 'Married Filing Jointly',
          namedRange: 'FilingStatus'
        },
        {label: 'Standard Deduction', value: '27700', namedRange: 'StandardDeduction'},
        {label: 'State Tax Rate %', value: '', namedRange: 'StateTaxRate'}
      ]
    }
  ];
  
  // Add sections
  let currentRow = 3;
  
  sections.forEach(section => {
    // Add section header
    sheet.getRange(currentRow, 1).setValue(section.title)
      .setBackground('#d9ead3').setFontWeight('bold');
    // Style the entire row for the section header
    sheet.getRange(currentRow, 1, 1, 7).setBackground('#d9ead3');
    currentRow += 1;

    // Add fields
    section.fields.forEach(field => {
      sheet.getRange(currentRow, 2).setValue(field.label);
      
      // Handle different types of field values
      if (Array.isArray(field.value)) {
        // This is a dropdown field
        const validationRule = SpreadsheetApp.newDataValidation()
          .requireValueInList(field.value, true)
          .build();
        
        const cellRange = sheet.getRange(currentRow, 3);
        cellRange.setValue(field.default || field.value[0]);
        cellRange.setDataValidation(validationRule);
        
        // Set the named range for this dropdown field
        if (field.namedRange) {
          ss.setNamedRange(field.namedRange, cellRange);
        }
      } else {
        // This is a regular field
        sheet.getRange(currentRow, 3).setValue(field.value);
        
        // Format cell appropriately
        if (field.value && field.value.toString().startsWith('=')) {
          // Formula cell - make it gray
          sheet.getRange(currentRow, 3).setBackground('#f3f3f3');
        } else if (field.value === '') {
          // Input cell - make it light yellow
          sheet.getRange(currentRow, 3).setBackground('#fff2cc');
        }
        
        // Set the named range for this field
        if (field.namedRange) {
          ss.setNamedRange(field.namedRange, sheet.getRange(currentRow, 3));
        }
      }
      
      // Special formatting for percentages
      if (field.label.includes('%')) {
        sheet.getRange(currentRow, 3).setNumberFormat('0.0%');
      }
      
      // Special formatting for currency
      if (field.label.includes('Expense') || 
          field.label.includes('Income') || 
          field.label.includes('Accounts') || 
          field.label.includes('Basis') || 
          field.label.includes('Portfolio') ||
          field.label.includes('Deduction')) {
        sheet.getRange(currentRow, 3).setNumberFormat('$#,##0');
      }
    
      currentRow++;
    });
    
    // Add spacing between sections
    currentRow += 1;
  });
  
  // Auto-resize columns
  sheet.autoResizeColumn(2);
  sheet.setColumnWidth(3, 150);
  sheet.autoResizeColumn(4);
  sheet.setColumnWidth(5, 150);
}