function initializeSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const numCols = sheet.getLastColumn();
  const numRows = sheet.getLastRow();

  for (let row = 2; row <= numRows; row++) { // Assuming row 1 is header
    const rowData = sheet.getRange(row, 1, 1, numCols).getValues()[0];
    const guidCell = sheet.getRange(row, 1);
    const dateCell = sheet.getRange(row, 2);
    const checkboxCell = sheet.getRange(row, 3);

    if (!guidCell.getValue() && rowData.some(cell => cell !== "")) {
      guidCell.setValue(Utilities.getUuid());
    }

    // Set or update timestamp
    dateCell.setValue(new Date());

    // Set checkbox to true
    checkboxCell.setValue(true);
  }
}
