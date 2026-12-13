function transferFalseData() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sourceSheet = ss.getSheetByName("Sheet1");
    var targetSheet = ss.getSheetByName("Approve payment");
  
    if (!sourceSheet || !targetSheet) {
      Logger.log("Error: One or both sheets not found.");
      return;
    }
  
    var sourceData = sourceSheet.getDataRange().getValues();
    var targetData = targetSheet.getDataRange().getValues();
  
    // Columns to copy (G, I, J, M, N, O, P, T, U)
    var columnsToCopy = [ 2, 4, 16, 17, 18, 19, 20,21]; // 1-based indexing
    var serialColumnIndex = 0; // Assuming Serial Number is in Column A (0-based)
    var statusColumnIndex = 20; // Column T is 20th column (0-based)
    var rowsToTransfer = [];
    var existingSerials = new Set();
  
    // Collect all serial numbers already in "Approve Payment"
    for (var i = 1; i < targetData.length; i++) {
      var serial = targetData[i][serialColumnIndex];
      if (serial) existingSerials.add(serial);
    }
  
    // Ensure every row in "Sheet1" has a serial number
    for (var i = 1; i < sourceData.length; i++) {
      if (!sourceData[i][serialColumnIndex]) {
        sourceData[i][serialColumnIndex] = "SN-" + (i + 1); // Assign unique serial number
        sourceSheet.getRange(i + 1, serialColumnIndex + 1).setValue(sourceData[i][serialColumnIndex]);
      }
    }
  
    // Identify rows with FALSE status in column T and not already transferred
    for (var i = 1; i < sourceData.length; i++) {
      var serial = sourceData[i][serialColumnIndex];
      var status = sourceData[i][statusColumnIndex];
      if (status === false && !existingSerials.has(serial)) {
        var filteredRow = columnsToCopy.map(colIndex => sourceData[i][colIndex - 1]); // Adjust for 0-based indexing
        filteredRow.unshift(serial); // Add serial number to the beginning
        rowsToTransfer.push(filteredRow);
        existingSerials.add(serial);
      }
    }
  
    // Append rows to the target sheet
    if (rowsToTransfer.length > 0) {
      targetSheet.getRange(targetSheet.getLastRow() + 1, 1, rowsToTransfer.length, rowsToTransfer[0].length).setValues(rowsToTransfer);
      Logger.log("Rows transferred successfully.");
    } else {
      Logger.log("No new rows to transfer.");
    }
  }
  