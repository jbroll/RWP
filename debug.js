function diagnoseSpreadsheetIssue() {
  console.log("Starting diagnosis");
  
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    console.log("Got spreadsheet object");
    
    // Try to access basic properties
    const name = ss.getName();
    console.log("Spreadsheet name: " + name);
    
    const sheets = ss.getSheets();
    console.log("Number of sheets: " + sheets.length);
    
    for (let i = 0; i < sheets.length; i++) {
      const sheet = sheets[i];
      console.log("Sheet " + i + ": " + sheet.getName());
      
      // Check if the sheet has any data
      const dataRange = sheet.getDataRange();
      const numRows = dataRange.getNumRows();
      const numCols = dataRange.getNumColumns();
      console.log("  Data dimensions: " + numRows + " rows x " + numCols + " columns");
      
      // Try to access a specific range
      try {
        const a1Range = sheet.getRange("A1");
        console.log("  Can access A1 range");
      } catch (e) {
        console.log("  Error accessing A1 range: " + e.message);
      }
    }
    
    // Now carefully try to get named ranges
    try {
      // This is where the error seems to be happening
      console.log("About to call getNamedRanges()");
      const namedRanges = ss.getNamedRanges();
      console.log("Named ranges count: " + namedRanges.length);
    } catch (e) {
      console.log("Error getting named ranges: " + e.message);
    }
    
    console.log("Diagnosis complete");
  } catch (e) {
    console.log("Error during diagnosis: " + e.message);
  }
}