/**
*
*This is all the code for working on settings!!
*
*/

function showSettings() {
  let props = PropertiesService.getScriptProperties();
  let html = HtmlService.createTemplateFromFile('settings');
  html.folderID = props.getProperty("folderID") ? props.getProperty("folderID"):"folderID";
  let thehtml = html.evaluate().setWidth(400).setHeight(200);
 
  SpreadsheetApp.getUi() // Or DocumentApp or SlidesApp or FormApp.
      .showModalDialog(thehtml, 'The Settings');
}


function saveSettings(info){
  let props = PropertiesService.getScriptProperties();
  //Logger.log(info);
  if(info.folderID){props.setProperty("folderID", info.folderID)};
  if(info.rowNum){props.setProperty("startRow", info.rowNum)};
  
}
  
//get css and js into the web page
function include(filename){
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}


function deleteProperties(){
  let sp = PropertiesService.getScriptProperties();
  sp.deleteAllProperties();
}