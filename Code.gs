function doGet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('data');
  const values = sheet.getDataRange().getValues();
  const headers = values.shift();
  const data = values.map(row => Object.fromEntries(headers.map((h, i) => [h, row[i] || ''])));
  return ContentService
    .createTextOutput(JSON.stringify({ data }))
    .setMimeType(ContentService.MimeType.JSON);
}
