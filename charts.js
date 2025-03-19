/* Creates charts for visualizing the retirement plan
 */
function createCharts(sheet) {
  const lastRow = sheet.getLastRow();
  
  // Only create charts if we have data
  if (lastRow <= 4) return;
  
  try {
    // Calculate effective tax rate and add to the sheet
    for (let i = 4; i <= lastRow; i++) {
      const taxes = sheet.getRange(i, 19).getValue();
      const income = sheet.getRange(i, 17).getValue();
      let effectiveRate = 0;
      if (income > 0) {
        effectiveRate = taxes / income * 100;
      }
      // Write the effective tax rate to the column after Tax Bracket (column 19)
      sheet.getRange(i, 20).setValue(effectiveRate);
    }
    
    // Format the effective tax rate column
    sheet.getRange(4, 20, lastRow - 3, 1).setNumberFormat('0.0"%"');
    
    // Create portfolio balance chart - using only the data rows, not headers
    const balanceChart = sheet.newChart()
      .setChartType(Charts.ChartType.AREA)
      .addRange(sheet.getRange(3, 1, lastRow - 3, 1))  // Years from data rows
      .addRange(sheet.getRange(3, 4, lastRow - 3, 3))  // Account balances from data rows
      .setPosition(lastRow + 5, 1, 0, 0)
      .setNumHeaders(1)
      .setOption('title', 'Portfolio Balance Over Time')
      .setOption('isStacked', true)
      .setOption('legend', {position: 'bottom'})
      .setOption('vAxes', {0: {title: 'Balance ($)'}})
      .setOption('hAxis', {title: 'Year'})
      .setOption('useFirstColumnAsDomain', true)
      .build();
    
    sheet.insertChart(balanceChart);
    
    // Create income sources chart with proper legend labels
    const incomeChart = sheet.newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(sheet.getRange(3, 1, lastRow - 3, 1))  // Years
      .addRange(sheet.getRange(3, 9, lastRow - 3, 3))  // SS, Pension, Other data
      .addRange(sheet.getRange(3, 13, lastRow - 3, 3)) // Withdrawals data
      .setNumHeaders(1)
      .setPosition(lastRow + 5, 9, 0, 0)
      .setOption('title', 'Income Sources Over Time')
      .setOption('legend', {position: 'bottom'})
      .setOption('isStacked', true)
      .setOption('vAxes', {0: {title: 'Amount ($)'}})
      .setOption('hAxis', {title: 'Year'})
      .setOption('useFirstColumnAsDomain', true)
      .build();
    
    sheet.insertChart(incomeChart);
    
    // Create tax burden chart
    const taxChart = sheet.newChart()
      .setChartType(Charts.ChartType.LINE)
      .addRange(sheet.getRange(3, 1, lastRow - 3, 1))  // Years (only data rows)
      .addRange(sheet.getRange(3, 19, lastRow - 3, 1)) // Taxes (only data rows)
      .setNumHeaders(1)
      .setPosition(lastRow + 25, 1, 0, 0)
      .setOption('title', 'Annual Tax Burden')
      .setOption('legend', {position: 'none'})
      .setOption('vAxes', {0: {title: 'Tax Amount ($)'}})
      .setOption('hAxis', {title: 'Year'})
      .build();
    
    sheet.insertChart(taxChart);
    
    // Create effective tax rate chart
    const taxRateChart = sheet.newChart()
      .setChartType(Charts.ChartType.LINE)
      .addRange(sheet.getRange(3, 1, lastRow - 3, 1))    // Years (only data rows)
      .addRange(sheet.getRange(3, 20, lastRow - 3, 1))   // Effective Tax Rate (only data rows)
      .setNumHeaders(1)
      .setPosition(lastRow + 25, 9, 0, 0)
      .setOption('title', 'Effective Tax Rate Over Time')
      .setOption('legend', {position: 'none'})
      .setOption('vAxes', {0: {title: 'Effective Rate (%)', minValue: 0, maxValue: 40}})
      .setOption('hAxis', {title: 'Year'})
      .build();
    
    sheet.insertChart(taxRateChart);
    
    // Restore original instruction in row 2 after charts are created
    sheet.getRange("A2").setValue('This sheet will be populated when you run "Generate Base Plan" from the Retirement Planner menu.');
    sheet.getRange("A2").setFontStyle('italic');
    
    // Clear the temporary labels we added (except for A2)
    sheet.getRange("B2:Z2").clearContent();
    
  } catch (e) {
    console.log('Error creating charts: ' + e);
  }
}