/**
 * Jargon & Lexicon data feed.
 * Replace EVERYTHING in Code.gs with this file, Save, then Deploy > Manage deployments > ✏️ > Version: New version > Deploy.
 * The sheet itself stays private; only someone with the /exec link can read the word list.
 */
const SHEET_ID = '1BioDkMSveBPKwJK0CVwuesHv0o_CZJiC4e_22L9Ziew';
const SHEET_NAME = 'Terms'; // the tab with your words; falls back to the first tab if renamed

function doGet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const range = sheet.getDataRange();
  const values = range.getDisplayValues();
  const formulas = range.getFormulas();
  // Cells using =IMAGE("https://...") show as blank text, so send the formula instead.
  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[r].length; c++) {
      if (/^=IMAGE\(/i.test(formulas[r][c])) values[r][c] = formulas[r][c];
    }
  }
  return json({ values: values, updated: new Date().toISOString() });
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function test() {
  Logger.log(doGet().getContent().slice(0, 300));
}
