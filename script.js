function doPost(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var nextRow = sheet.getLastRow() + 1;
  var rowData = [];
  
  for (var i = 0; i < headers.length; i++) {
    var key = headers[i];
    rowData.push(e.parameter[key] || "");
  }
  
  sheet.getRange(nextRow, 1, 1, rowData.length).setValues([rowData]);
  return ContentService.createTextOutput(JSON.stringify({"status":"success"})).setMimeType(ContentService.MimeType.JSON);
}