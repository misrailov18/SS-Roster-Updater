function updateAbridgedSquads() {
  const SHEET_NAME = "SU'26 FULL Roster"; // change this
  const SOURCE_START_COL = 20; // Column T
  const SOURCE_END_COL = 26;   // Column Z
  const TARGET_COL = 6;        // Column F
  const EOF_COL = 16;          // Column P
  const HEADER_ROWS = 885;

  const NO_PLACEMENT_TEXT = "*no math placement";
  const NO_PLACEMENT_COLOR = "red";
  const NORMAL_COLOR = "black";

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    throw new Error(`Sheet named "${SHEET_NAME}" was not found.`);
  }

  const lastRow = sheet.getLastRow();

  if (lastRow <= HEADER_ROWS) {
    return;
  }

  const startRow = HEADER_ROWS + 1;
  const numRows = lastRow - HEADER_ROWS;
  const numSourceCols = SOURCE_END_COL - SOURCE_START_COL + 1;

  const sourceValues = sheet
    .getRange(startRow, SOURCE_START_COL, numRows, numSourceCols)
    .getValues();

  const eofValues = sheet
    .getRange(startRow, EOF_COL, numRows, 1)
    .getValues();

  const outputValues = [];
  const fontColors = [];

  sourceValues.forEach((row, index) => {
  const eofValue = String(eofValues[index][0]).trim().toLowerCase();

  if (eofValue === "yes") {
    const actualRow = startRow + index;

    sheet.getRange(actualRow, 4).setValue("N/A");  // Column D
    sheet.getRange(actualRow, 5).setValue("N/A");  // Column E
    sheet.getRange(actualRow, 7).setValue("-EOF"); // Column G
    sheet.getRange(actualRow, 8).setValue("EOF");  // Column H

    outputValues.push(["-EOF"]);
    fontColors.push([NORMAL_COLOR]);
    return;
  }

  const filledCell = row.find(cell => String(cell).trim() !== "");

  if (!filledCell) {
    outputValues.push([NO_PLACEMENT_TEXT]);
    fontColors.push([NO_PLACEMENT_COLOR]);
    return;
  }

  const text = String(filledCell).trim();

  const match = text.match(/^Squad\s+(\d+)\s+([A-Za-z]+)/i);

  if (!match) {
    outputValues.push([NO_PLACEMENT_TEXT]);
    fontColors.push([NO_PLACEMENT_COLOR]);
    return;
  }

  const squadNumber = match[1];
  const name = match[2];

  outputValues.push([`${name} Squad ${squadNumber}`]);
  fontColors.push([NORMAL_COLOR]);
});

  const targetRange = sheet.getRange(startRow, TARGET_COL, numRows, 1);

  targetRange.setValues(outputValues);
  targetRange.setFontColors(fontColors);
}