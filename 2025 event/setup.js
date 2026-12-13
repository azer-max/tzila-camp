
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  
  if (sheet.getLastRow() === 0) {
    var headers = [
      'Timestamp', 'Full Name', 'Email', 'Phone', 'Gender', 'Age',
      'Ticket Option', 'Number of People', 'Safari',
      'Group Members', 'Number of Males', 'Number of Females',
      'How Did You Hear', 'Special Notes', 
      'Payment Method', 'Instapay ID', 'Bank Transfer Number', 
      'Payment Proof URL', 'Total Cost', 'Status', 'Serial Number'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    
    // Set column widths
    sheet.setColumnWidth(1, 180); // Timestamp
    sheet.setColumnWidth(2, 150); // Full Name
    sheet.setColumnWidth(3, 200); // Email
    sheet.setColumnWidth(18, 300); // Payment Proof URL
  }
  
  return 'Sheet setup complete. Columns: ' + sheet.getLastColumn();
}