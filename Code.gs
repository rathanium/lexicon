/**
 * Jargon & Lexicon data feed.
 * Replace EVERYTHING in Code.gs with this file. Then Deploy > New deployment >
 * type "Web app", Execute as "Me", Who has access "Anyone". Copy the /exec link into the app's Settings.
 * The sheet itself stays private; only someone with this exact link can read the word list.
 */
const SHEET_ID = '1BioDkMSveBPKwJK0CVwuesHv0o_CZJiC4e_22L9Ziew';
const SHEET_NAME = 'Terms'; // the tab with your words; falls back to the first tab if renamed

function doGet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const values = sheet.getRange(1, 1, sheet.getLastRow(), 5).getDisplayValues();
  return json({ values: values, updated: new Date().toISOString() });
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Run this once from the editor (pick "test" next to Run) to grant access and check it works.
function test() {
  Logger.log(doGet().getContent().slice(0, 300));
}
