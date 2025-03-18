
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


