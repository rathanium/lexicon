/**
 * Googalli data feed.
 * Replace EVERYTHING in Code.gs with this file, Save, then Deploy > Manage deployments > ✏️ > Version: New version > Deploy.
 */
const SHEET_ID = '1BioDkMSveBPKwJK0CVwuesHv0o_CZJiC4e_22L9Ziew';
const SHEET_NAME = 'Terms';

function doGet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const range = sheet.getDataRange();
  const values = range.getDisplayValues();
  const formulas = range.getFormulas();
  const richCells = range.getRichTextValues();
  const rich = [];
  for (let r = 0; r < values.length; r++) {
    const row = [];
    for (let c = 0; c < values[r].length; c++) {
      if (/^=IMAGE\(/i.test(formulas[r][c])) values[r][c] = formulas[r][c];
      row.push(r === 0 ? null : runsOf(richCells[r][c]));
    }
    rich.push(row);
  }
  return json({ values: values, rich: rich, updated: new Date().toISOString() });
}

// Turns a cell's formatting into simple pieces: t=text, b=bold, i=italic, u=underline, s=strikethrough, c=colour, l=link.
function runsOf(rt) {
  if (!rt || !rt.getText()) return null;
  let styled = false;
  const runs = rt.getRuns().map(function (run) {
    const st = run.getTextStyle(), o = { t: run.getText() };
    if (st.isBold()) o.b = 1;
    if (st.isItalic()) o.i = 1;
    if (st.isUnderline()) o.u = 1;
    if (st.isStrikethrough()) o.s = 1;
    try { const col = st.getForegroundColor(); if (col && col.toLowerCase() !== '#000000') o.c = col; } catch (e) {}
    const link = run.getLinkUrl(); if (link) o.l = link;
    if (Object.keys(o).length > 1) styled = true;
    return o;
  });
  return styled ? runs : null;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
