function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  if (sheet.name !== "1_MASTER_LOG" || 1==0) return;
  
  // Don't update if row = 1
  const editedRow = e.range.getRow();
  if (editedRow === 1) return; // Never update the first row
  
  // Don't update is col 1 or 2
  const editedCol = e.range.getColumn();
  if (editedCol === 1 || editedCol === 2) return;
  

  const columns = ["property-name", "activity-date", "action-taken", "contact-email"];
  const values = columns.map(col => {
    const colIndex = getColumnIndexByName(sheet, col);
    const cellValue = sheet.getRange(editedRow, colIndex).getValue();
    return String(cellValue).replace(/\s+/g, ''); // remove all spaces
  });

  const compositeKey = values.join('');
  sheet.getRange(editedRow, 1).setValue(compositeKey); // Write to column A

}


function getColumnIndexByName(sheet,columnName) {
  const headers = sheet.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const i = headers.indexOf(columnName);
  return i === -1 ? -1 : i + 1;
}

function fillContactInfoWithLinks() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("MASTER_LOG");
  const data = sheet.getDataRange().getValues();
  const richText = sheet.getDataRange().getRichTextValues();

  const contactIndex = 6; // Column G (0-based index)
  const columnsToFill = [9, 10, 11, 12, 13, 14, 15, 16]; // J to Q (0-based)

  const contactMap = {};

  for (let i = 1; i < data.length; i++) {
    const contact = data[i][contactIndex];

    if (!contact) continue;

    // Store the first known full row for this contact
    if (!contactMap[contact]) {
      contactMap[contact] = {};
      for (const col of columnsToFill) {
        contactMap[contact][col] = {
          value: data[i][col],
          richText: richText[i][col]
        };
      }
    } else {
      for (const col of columnsToFill) {
        if (!data[i][col]) {
          sheet.getRange(i + 1, col + 1).setRichTextValue(contactMap[contact][col].richText);
        }
      }
    }
  }
}

