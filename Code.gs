const SHEET_ID = '1oDlULOFkvO9ZQqv3zwxz0LoaBtg3jJL6iIRZfOjCM-c';
const SHEET_NAME = 'Exit Interview Form';

function doGet() {
  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Metro Exit Interview Tracker')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (e) {
    return HtmlService.createHtmlOutput('Setup error: add an HTML file named exactly Index. ' + e.message);
  }
}

// Select this function and press Run to test the connection to the sheet.
function testConnection() {
  Logger.log(getData().records.length + ' records found');
}

// Reads the sheet fresh on every call. Columns are read by position (A to W).
function getData() {
  const book = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SHEET_ID);
  const sheet = book.getSheetByName(SHEET_NAME) ||
    book.getSheets().find(x => x.getSheetId() === 1314373539);
  if (!sheet) throw new Error('Tab "' + SHEET_NAME + '" was not found');
  const rows = sheet.getDataRange().getDisplayValues();
  const questions = rows[0].slice(9, 19);
  const records = rows.slice(1)
    .filter(r => (r[2].trim() || r[3].trim()) && !['', '0'].includes(r[4].trim()) && !['', '0'].includes(r[22].trim()))
    .map(r => ({
      ts: r[0], email: r[1], emp: r[2].trim(), name: r[3].trim(), sbu: r[4].trim(), date: r[5].trim(),
      type: r[6].trim(), reason: (r[7] || r[8]).trim(), ratings: r.slice(9, 19),
      recommend: r[19].trim(), suggestion: r[20].trim(), note: r[22].trim()
    }));
  return { questions, records };
}
