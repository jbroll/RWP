
/**
 * Sets up the RMD Table sheet with current IRS Uniform Lifetime Table
 */
function setupRMDTableSheet(sheet) {
  // Clear existing content
  sheet.clear();
  
  // Add title
  sheet.getRange('A1').setValue('Required Minimum Distribution (RMD) Table');
  //sheet.getRange('A1:C1').merge().setFontWeight('bold').setFontSize(16);
  
  // Add description
  //sheet.getRange('A2:C3').merge().setValue(
  //  'This table contains the IRS Uniform Lifetime Table (2022) used to calculate Required Minimum Distributions (RMDs) from ' +
  //  'retirement accounts. The distribution period is used as a divisor to determine the RMD amount.'
  //).setWrap(true);
  
  // Add column headers
  sheet.getRange('A5').setValue('Age');
  sheet.getRange('B5').setValue('Distribution Period');
  sheet.getRange('A5:B5').setFontWeight('bold').setBackground('#f3f3f3');
  
  // RMD Table data
  const rmdTable = [
    [72, 27.4], // Included for historical reference
    [73, 26.5],
    [74, 25.5],
    [75, 24.6],
    [76, 23.7],
    [77, 22.9],
    [78, 22.0],
    [79, 21.1],
    [80, 20.2],
    [81, 19.4],
    [82, 18.5],
    [83, 17.7],
    [84, 16.8],
    [85, 16.0],
    [86, 15.2],
    [87, 14.4],
    [88, 13.7],
    [89, 12.9],
    [90, 12.2],
    [91, 11.5],
    [92, 10.8],
    [93, 10.1],
    [94, 9.5],
    [95, 8.9],
    [96, 8.4],
    [97, 7.8],
    [98, 7.3],
    [99, 6.8],
    [100, 6.4],
    [101, 6.0],
    [102, 5.6],
    [103, 5.2],
    [104, 4.9],
    [105, 4.6],
    [106, 4.3],
    [107, 4.1],
    [108, 3.9],
    [109, 3.7],
    [110, 3.5],
    [111, 3.4],
    [112, 3.3],
    [113, 3.1],
    [114, 3.0],
    [115, 2.9],
    [116, 2.8],
    [117, 2.7],
    [118, 2.5],
    [119, 2.3],
    [120, 2.0]
  ];
  
  for (let i = 0; i < rmdTable.length; i++) {
    sheet.getRange(i + 6, 1).setValue(rmdTable[i][0]);
    sheet.getRange(i + 6, 2).setValue(rmdTable[i][1]);
  }
  
  // Add note about RMD age
  sheet.getRange('D5').setValue('Note:');
  sheet.getRange('D5').setFontWeight('bold');
  sheet.getRange('D6:F10').merge().setValue(
    'As of 2023, RMDs begin at age 73. This age will increase to 75 in 2033 under the SECURE 2.0 Act. ' +
    'The distribution factors in this table are used by dividing the account balance by the factor to determine the RMD amount.'
  ).setWrap(true);
  
  // Auto-resize columns
  sheet.autoResizeColumns(1, 6);
}


