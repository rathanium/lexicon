/**
 * Jargon & Lexicon data feed.
 * Paste this into your sheet: Extensions > Apps Script. Then Deploy > New deployment >
 * type "Web app", Execute as "Me", Who has access "Anyone". Copy the /exec link into the app's Settings.
 * The sheet itself stays private; only someone with this exact link can read the word list.
 */
const SHEET_NAME = 'Sheet1';

function doGet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) return json({ error: 'Tab "' + SHEET_NAME + '" not found' });
  const values = sheet.getRange(1, 1, sheet.getLastRow(), 5).getDisplayValues();
  return json({ values: values, updated: new Date().toISOString() });
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
