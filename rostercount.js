function countSquadInstancesOverwriteExact() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // CHANGE THESE SHEET NAMES
  const SOURCE_SHEET_NAME = "SU'26 FULL Roster";    
  const SUMMARY_SHEET_NAME = "Counts (DO NOT TOUCH)"; 

  const sourceSheet = ss.getSheetByName(SOURCE_SHEET_NAME);
  const summarySheet = ss.getSheetByName(SUMMARY_SHEET_NAME);

  if (!sourceSheet) {
    throw new Error(`Source sheet "${SOURCE_SHEET_NAME}" was not found.`);
  }

  if (!summarySheet) {
    throw new Error(`Summary sheet "${SUMMARY_SHEET_NAME}" was not found.`);
  }

  const HEADER_ROWS = 1;

  const sourceLastRow = sourceSheet.getLastRow();
  const summaryLastRow = summarySheet.getLastRow();

  if (summaryLastRow <= HEADER_ROWS) {
    return;
  }

  const squadCounts = {};

  // Read source column F
  if (sourceLastRow > HEADER_ROWS) {
    const sourceValues = sourceSheet
      .getRange(HEADER_ROWS + 1, 6, sourceLastRow - HEADER_ROWS, 1) // Column F
      .getValues()
      .flat();

    sourceValues.forEach(value => {
      const text = String(value).trim();

      if (!text) return;

      const match = text.match(/\bSquad\s+(\d+)\b/i);

      if (!match) return;

      const squadNumber = match[1];

      squadCounts[squadNumber] = (squadCounts[squadNumber] || 0) + 1;
    });
  }

  // Read summary column B
  const summarySquadNumbers = summarySheet
    .getRange(HEADER_ROWS + 1, 2, summaryLastRow - HEADER_ROWS, 1) // Column B
    .getValues();

  const outputCounts = summarySquadNumbers.map(row => {
    const squadNumber = String(row[0]).trim();

    if (!squadNumber) {
      return [""];
    }

    return [squadCounts[squadNumber] || 0];
  });

  // Overwrite summary column E
  summarySheet
    .getRange(HEADER_ROWS + 1, 5, outputCounts.length, 1) // Column E
    .setValues(outputCounts);
}