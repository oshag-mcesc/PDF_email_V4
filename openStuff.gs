function onOpen() {
  var ui = SpreadsheetApp.getUi();
  
  ui.createMenu('PDF helpers')
      .addItem('Create PDFs', 'toPDFv3')
      .addItem('Get List','getEm')
      .addItem('Settings', 'showSettings')
    .addToUi();
}
