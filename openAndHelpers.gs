function onOpen() {
  var ui = SpreadsheetApp.getUi();
  
  ui.createMenu('PDF helpers')
      .addItem('Instructions', 'showInstructions')
      .addItem('Set Folder ID', 'showSettings')
      .addItem('Create PDFs', 'toPDFv3')
    .addToUi();
}

//show instructions sidebar
function showInstructions() {
  var html = HtmlService.createHtmlOutputFromFile('instructions')
      .setTitle("");
  SpreadsheetApp.getUi().showSidebar(html);
}

//error handler
function errorhandler_(err, reason){
    Logger.log(reason + " : " + err);
    SpreadsheetApp.getUi().alert("ERROR: "+ reason +" " + err); 
}

//Time check helper function
//Google alows GSuite accounts scripts to run for 30 minutes!!  Free accounts are still 4 - 6 minutes
function isTimeUp_(start){
  let now = new Date();
  return now.getTime() - start.getTime() > 1500000; //5 min = 300000  25 min = 1500000 1 min = 60000
}

//get css and js into the web page (NOT used but here if needed)
function include(filename){
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

//get the OAuth token - Needed to get permissions!
function getOAuthToken() {
  DriveApp.getRootFolder();
  return ScriptApp.getOAuthToken();
}