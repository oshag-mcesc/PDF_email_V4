function onOpen() {
  var ui = SpreadsheetApp.getUi();
  
  ui.createMenu('PDF helpers')
      .addItem('Instructions', 'showInstructions')
      .addItem('Set Folder ID', 'showSettings')
      .addItem('Create PDFs', 'toPDFv4')
      .addItem('Fix Headers', 'fixHeaders')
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

//Prompt before user continues to make sure folder was set
function preCheck(){
  let ui = SpreadsheetApp.getUi(); // Same variations.

  let result = ui.alert(
     'Please confirm',
     'You are about to create PDFs...\nDid you set the right folder in settings?',
      ui.ButtonSet.YES_NO);

  // Process the user's response.
  if (result == ui.Button.YES) {
    // User clicked "Yes".
    return true;
  } else {
    // User clicked "No" or X in the title bar.
    ui.alert('Set the Folder ID','Please go to \"Set folder ID\" and set it.',ui.ButtonSet.OK);
    return false;
  }
}