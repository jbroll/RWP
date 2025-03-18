/**
 * Gets RMD table from the RMD Table sheet
 */
function getRmdTable(sheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rmdTable = {};
  
  try {
    const rmdRange = ss.getRangeByName('RMDTable');
    if (rmdRange) {
      const values = rmdRange.getValues();
      values.forEach(row => {
        if (row[0] && !isNaN(row[0])) {
          rmdTable[row[0]] = row[1];
        }
      });
    } else {
      // Find the table in the sheet
      const data = sheet.getDataRange().getValues();
      let tableStart = -1;
      
      for (let i = 0; i < data.length; i++) {
        if (data[i][0] === 'Age' && data[i][1] === 'Distribution Period') {
          tableStart = i + 1;
          break;
        }
      }
      
      if (tableStart >= 0) {
        for (let i = tableStart; i < data.length; i++) {
          if (data[i][0] && !isNaN(data[i][0])) {
            rmdTable[data[i][0]] = data[i][1];
          } else {
            // End of table
            break;
          }
        }
      }
    }
  } catch (e) {
    console.log('Error getting RMD table: ' + e);
    
    // Provide default RMD factors for critical ages
    const defaultRmdFactors = {
      73: 26.5, 74: 25.5, 75: 24.6, 80: 20.2, 85: 16.0, 90: 12.2, 95: 8.9
    };
    
    for (const age in defaultRmdFactors) {
      rmdTable[age] = defaultRmdFactors[age];
    }
  }
  
  return rmdTable;
}


