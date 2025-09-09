function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Shortcuts') // Name of the menu
    .addItem('Unmerge Cells', 'unmergeAllCells')

    .addSubMenu(ui.createMenu('Contacts')
      .addItem('Remove Contacts', 'deleteRowsByContactName')
      .addItem('Fills Contact Info', 'fillContactInfoWithLinks')
      .addSeparator()
      .addItem('Populate PDL-data Column', 'FetchPDLData')
      .addItem('Fetch Socials', 'contact-fetch-socials')
    )
    .addSeparator()
    .addSubMenu(ui.createMenu('Utilities')
      .addItem('Title Case', 'capitalizeWordsInSelectedCells')
      .addItem('Lowercase for Emails', 'lowercaseSelectedCells')
    )

    .addToUi();
}
