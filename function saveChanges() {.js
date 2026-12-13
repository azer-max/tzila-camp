function saveChanges() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sourceSheet = ss.getSheetByName("Approve payment");
    var targetSheet = ss.getSheetByName("Sheet1");
  
    if (!sourceSheet || !targetSheet) {
      Logger.log("Error: One or both sheets not found.");
      return;
    }
  
    var sourceData = sourceSheet.getDataRange().getValues();
    var targetData = targetSheet.getDataRange().getValues();
  
    var serialColumnIndex = 0; // Assuming Serial Number is in Column A (0-based indexing)
    var sourceColumnIndex = 8; // Column I (0-based indexing)
    var targetColumnIndex = 20; // Column U (0-based indexing)
  
    // Map serial numbers in "Sheet1" to their respective row indexes for fast lookup
    var serialToRowMap = {};
    for (var i = 1; i < targetData.length; i++) {
      var serial = targetData[i][serialColumnIndex];
      if (serial) {
        serialToRowMap[serial] = i + 1; // Store 1-based row index
      }
    }
  
    // Track rows to delete in "Approve Payment"
    var rowsToDelete = [];
  
    // Iterate through rows in "Approve Payment" to find changes in Column I
    for (var i = 1; i < sourceData.length; i++) {
      var serial = sourceData[i][serialColumnIndex];
      var sourceValue = sourceData[i][sourceColumnIndex];
  
      if (serial && serialToRowMap[serial]) {
        var targetRow = serialToRowMap[serial];
        var targetValue = targetSheet.getRange(targetRow, targetColumnIndex + 1).getValue(); // Adjust for 1-based column index
  
        // Check if the value in column I (source) differs from column U (target)
        if (sourceValue !== targetValue) {
          // Update the value in "Sheet1"
          targetSheet.getRange(targetRow, targetColumnIndex + 1).setValue(sourceValue);
          // Mark the row for deletion in "Approve Payment"
          rowsToDelete.push(i + 1); // Adjust for 1-based indexing
        }
      }
    }
  
    // Delete rows from "Approve Payment" starting from the bottom to avoid index shifts
    for (var i = rowsToDelete.length - 1; i >= 0; i--) {
      sourceSheet.deleteRow(rowsToDelete[i]);
    }
  
    Logger.log("Changes saved to Sheet1 and corresponding rows removed from Approve Payment.");
    generateTicketsInSlides();
  }
  