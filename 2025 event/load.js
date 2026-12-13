var SHEET_NAME = 'Sheet1';
var FOLDER_ID = '1aDBByM65RqMgC7YMtCJT_euX1CQzaHew';

function doPost(e) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    
    // Setup headers if sheet is empty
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
    }
    
    // Get form data
    var data = e.parameter;
    
    // Generate serial number
    var serialNumber = 'REG-' + new Date().getTime() + '-' + Math.floor(Math.random() * 1000);
    
    // Handle file upload
    var fileUrl = '';
    if (data.media && data.media !== '') {
      try {
        var folder = DriveApp.getFolderById(FOLDER_ID);
        var fileName = serialNumber + '_payment.jpg';
        var fileBlob = Utilities.newBlob(
          Utilities.base64Decode(data.media),
          'image/jpeg',
          fileName
        );
        var file = folder.createFile(fileBlob);
        fileUrl = file.getUrl();
      } catch (fileError) {
        console.error('File upload error:', fileError);
        fileUrl = 'Upload Failed';
      }
    }
    
    // Calculate total cost based on ticket option
    var totalCost = 0;
    var ticketCost = 0;
    var numPeople = parseInt(data.numPeople) || 1;
    var safariCost = (data.safari === 'Yes') ? (1000 * numPeople) : 0;
    
    // Ticket pricing - ONLY 3 OPTIONS
    switch(data.ticketOption) {
      case 'Party Only':
        ticketCost = 1200;
        break;
      case 'Overnight':
        ticketCost = 2700;
        break;
      case 'Two Nights':
        ticketCost = 5000;
        break;
      default:
        ticketCost = 0;
    }
    
    totalCost = (ticketCost * numPeople) + safariCost;
    
    // Prepare row data with gender breakdown
    var rowData = [
      new Date(),
      data.fullName || '',
      data.email || '',
      data.phone || '',
      data.gender || '',
      data.age || '',
      data.ticketOption || '',
      data.numPeople || '1',
      data.safari || 'No',
      data.groupMembers || '',
      data.numMales || '0',
      data.numFemales || '0',
      data.hearAbout || '',
      data.notes || '',
      data.paymentMethod || '',
      data.instapayId || '',
      data.banktransfer || '',
      fileUrl,
      totalCost,
      'Pending',
      serialNumber
    ];
    
    // Append to sheet
    sheet.appendRow(rowData);
    
    // Format timestamp
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    
    lock.releaseLock();
    
    // Return success response
    return ContentService
      .createTextOutput(JSON.stringify({
        success: true,
        message: 'Registration successful!',
        serial: serialNumber,
        row: lastRow,
        totalCost: totalCost
      }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    console.error('Error:', error);
    
    return ContentService
      .createTextOutput(JSON.stringify({
        success: false,
        error: error.toString(),
        message: 'Failed to save data. Please try again.'
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Run this from Apps Script editor (select getAllSheetData → Run).
 * Shows all saved Sheet1 rows in Execution log / returns the object.
 * No web deploy needed.
 */
function getAllSheetData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();

  if (lastRow === 0 || lastCol === 0) {
    Logger.log('Sheet is empty');
    return { success: true, count: 0, headers: [], data: [] };
  }

  var values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var headers = values[0];
  var rows = [];

  for (var i = 1; i < values.length; i++) {
    var row = {};
    for (var j = 0; j < headers.length; j++) {
      var cell = values[i][j];
      row[headers[j]] = (cell instanceof Date) ? cell.toISOString() : cell;
    }
    rows.push(row);
  }

  var result = { success: true, count: rows.length, headers: headers, data: rows };
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getAll';

    // Default / ?action=getAll → return every saved row from the sheet
    if (action === 'getAll' || action === 'data') {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
      var lastRow = sheet.getLastRow();
      var lastCol = sheet.getLastColumn();

      if (lastRow === 0 || lastCol === 0) {
        return ContentService
          .createTextOutput(JSON.stringify({
            success: true,
            count: 0,
            headers: [],
            data: []
          }))
          .setMimeType(ContentService.MimeType.JSON);
      }

      var values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
      var headers = values[0];
      var rows = [];

      for (var i = 1; i < values.length; i++) {
        var row = {};
        for (var j = 0; j < headers.length; j++) {
          var cell = values[i][j];
          // Serialize dates as ISO strings for JSON
          row[headers[j]] = (cell instanceof Date) ? cell.toISOString() : cell;
        }
        rows.push(row);
      }

      return ContentService
        .createTextOutput(JSON.stringify({
          success: true,
          count: rows.length,
          headers: headers,
          data: rows
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // ?action=status → health check only
    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'active',
        message: 'Form submission endpoint is ready',
        ticketOptions: [
          {name: 'Party Only', price: 1200},
          {name: 'Overnight', price: 2700},
          {name: 'Two Nights', price: 5000}
        ]
      }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({
        success: false,
        error: error.toString(),
        message: 'Failed to read sheet data.'
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
