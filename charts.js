/**
 * Creates charts for visualizing the retirement plan
 */
function createCharts(sheet) {
  const lastRow = sheet.getLastRow();
  
  // Only create charts if we have data
  if (lastRow <= 4) return;
  
  try {
    // Create portfolio balance chart
    const balanceChart = sheet.newChart()
      .setChartType(Charts.ChartType.AREA)
      .addRange(sheet.getRange(3, 1, lastRow - 2, 1))  // Years
      .addRange(sheet.getRange(3, 4, lastRow - 2, 3))  // Account balances
      .setPosition(lastRow + 5, 1, 0, 0)
      .setOption('title', 'Portfolio Balance Over Time')
      .setOption('isStacked', true)
      .setOption('legend', {position: 'bottom'})
      .setOption('vAxes', {0: {title: 'Balance ($)'}})
      .setOption('hAxis', {title: 'Year'})
      .build();
    
    sheet.insertChart(balanceChart);
    
    // Create income sources chart
    const incomeChart = sheet.newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(sheet.getRange(3, 1, lastRow - 2, 1))  // Years
      .addRange(sheet.getRange(3, 9, lastRow - 2, 3))  // SS, Pension, Other
      .addRange(sheet.getRange(3, 13, lastRow - 2, 3)) // Withdrawals
      .setPosition(lastRow + 5, 8, 0, 0)
      .setOption('title', 'Income Sources Over Time')
      .setOption('legend', {position: 'bottom'})
      .setOption('isStacked', true)
      .setOption('vAxes', {0: {title: 'Amount ($)'}})
      .setOption('hAxis', {title: 'Year'})
      .build();
    
    sheet.insertChart(incomeChart);
    
    // Create tax burden chart
    const taxChart = sheet.newChart()
      .setChartType(Charts.ChartType.LINE)
      .addRange(sheet.getRange(3, 1, lastRow - 2, 1))  // Years
      .addRange(sheet.getRange(3, 19, lastRow - 2, 1)) // Taxes
      .setPosition(lastRow + 25, 1,/**
 * Creates charts for visualizing the retirement plan (continued)
 */
function createCharts(sheet) {
  const lastRow = sheet.getLastRow();
  
  // Only create charts if we have data
  if (lastRow <= 4) return;
  
  try {
    // Create portfolio balance chart
    const balanceChart = sheet.newChart()
      .setChartType(Charts.ChartType.AREA)
      .addRange(sheet.getRange(3, 1, lastRow - 2, 1))  // Years
      .addRange(sheet.getRange(3, 4, lastRow - 2, 3))  // Account balances
      .setPosition(lastRow + 5, 1, 0, 0)
      .setOption('title', 'Portfolio Balance Over Time')
      .setOption('isStacked', true)
      .setOption('legend', {position: 'bottom'})
      .setOption('vAxes', {0: {title: 'Balance ($)'}})
      .setOption('hAxis', {title: 'Year'})
      .build();
    
    sheet.insertChart(balanceChart);
    
    // Create income sources chart
    const incomeChart = sheet.newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(sheet.getRange(3, 1, lastRow - 2, 1))  // Years
      .addRange(sheet.getRange(3, 9, lastRow - 2, 3))  // SS, Pension, Other
      .addRange(sheet.getRange(3, 13, lastRow - 2, 3)) // Withdrawals
      .setPosition(lastRow + 5, 8, 0, 0)
      .setOption('title', 'Income Sources Over Time')
      .setOption('legend', {position: 'bottom'})
      .setOption('isStacked', true)
      .setOption('vAxes', {0: {title: 'Amount ($)'}})
      .setOption('hAxis', {title: 'Year'})
      .build();
    
    sheet.insertChart(incomeChart);
    
    // Create tax burden chart
    const taxChart = sheet.newChart()
      .setChartType(Charts.ChartType.LINE)
      .addRange(sheet.getRange(3, 1, lastRow - 2, 1))  // Years
      .addRange(sheet.getRange(3, 19, lastRow - 2, 1)) // Taxes
      .setPosition(lastRow + 25, 1, 0, 0)
      .setOption('title', 'Annual Tax Burden')
      .setOption('legend', {position: 'none'})
      .setOption('vAxes', {0: {title: 'Tax Amount ($)'}})
      .setOption('hAxis', {title: 'Year'})
      .build();
    
    sheet.insertChart(taxChart);
    
    // Create effective tax rate chart
    // Calculate effective tax rate first
    const taxRateData = [];
    for (let i = 4; i <= lastRow; i++) {
      const taxes = sheet.getRange(i, 19).getValue();
      const income = sheet.getRange(i, 17).getValue();
      let effectiveRate = 0;
      if (income > 0) {
        effectiveRate = taxes / income * 100;
      }
      taxRateData.push([sheet.getRange(i, 1).getValue(), effectiveRate]);
    }
    
    // Create a temporary range for the effective tax rate data
    const tempSheet = SpreadsheetApp.getActiveSpreadsheet().insertSheet('TempData');
    tempSheet.getRange(1, 1).setValue('Year');
    tempSheet.getRange(1, 2).setValue('Effective Tax Rate');
    
    for (let i = 0; i < taxRateData.length; i++) {
      tempSheet.getRange(i + 2, 1).setValue(taxRateData[i][0]);
      tempSheet.getRange(i + 2, 2).setValue(taxRateData[i][1]);
    }
    
    const taxRateChart = tempSheet.newChart()
      .setChartType(Charts.ChartType.LINE)
      .addRange(tempSheet.getRange(1, 1, taxRateData.length + 1, 2))
      .setPosition(lastRow + 25, 8, 0, 0)
      .setOption('title', 'Effective Tax Rate Over Time')
      .setOption('legend', {position: 'none'})
      .setOption('vAxes', {0: {title: 'Effective Rate (%)', minValue: 0, maxValue: 40}})
      .setOption('hAxis', {title: 'Year'})
      .build();
    
    sheet.insertChart(taxRateChart.getAs('EmbeddedChart'));
    
    // Clean up by removing the temporary sheet
    SpreadsheetApp.getActiveSpreadsheet().deleteSheet(tempSheet);
    
  } catch (e) {
    console.log('Error creating charts: ' + e);
  }
}

