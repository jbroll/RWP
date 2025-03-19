/**
 * Creates named ranges for the key inputs and tables
 */
function createNamedRanges(ss) {

  // Get RMD table sheet
  const rmdTableSheet = ss.getSheetByName('RMD Table');
  
  // RMD Table
  ss.setNamedRange('RMDTable', rmdTableSheet.getRange('A6:B54'));
}