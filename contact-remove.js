function deleteRowsByContactName() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("MASTER_LOG");
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt("Delete Contact", "Enter the Contact Name to delete (exact match):", ui.ButtonSet.OK_CANCEL);

  if (response.getSelectedButton() !== ui.Button.OK) return;

  const targetName = response.getResponseText().trim().toLowerCase();
  if (!targetName) {
    ui.alert("❌ No name entered. Operation cancelled.");
    return;
  }

  const data = sheet.getRange(2, 4, sheet.getLastRow() - 1).getValues(); // Column D, skip header
  let rowsDeleted = 0;

  for (let i = data.length - 1; i >= 0; i--) {
    const cellValue = String(data[i][0]).trim().toLowerCase();
    if (cellValue === targetName) {
      sheet.deleteRow(i + 2); // +2 because we skipped header and are 0-indexed
      rowsDeleted++;
    }
  }

  if (rowsDeleted > 0) {
    ui.alert(`✅ Deleted ${rowsDeleted} row(s) containing contact name "${targetName}".`);
  } else {
    ui.alert(`⚠️ No rows found with contact name "${targetName}".`);
  }
}
