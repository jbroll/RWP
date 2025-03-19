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
    } 
  } catch (e) {
    console.log('Error getting RMD table: ' + e);
    throw new Error('Could not retrieve RMD table. Please run initialization first.');
  }
  
  return rmdTable;
}


