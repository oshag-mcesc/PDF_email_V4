//error handler
function errorhandler_(err, reason){
    Logger.log(reason + " : " + err);
    SpreadsheetApp.getUi().alert("ERROR: "+ reason +" " + err); 
}

//property getter!!
function getProps(){
  let props = PropertiesService.getScriptProperties();
  let theID = props.getProperty("folderID") ? props.getProperty("folderID"):"folderID";
  let rowNum = props.getProperty("startRow") ? props.getProperty("startRow"):"0";
  let rslts = {folderID:theID, 
               startRow:rowNum,
               };
  return rslts;
}
  
function getDestFolder(){
  let props = PropertiesService.getScriptProperties();
  let theID = props.getProperty("folderID") ? props.getProperty("folderID"):"folderID";
  return theID;
}

//Time check helper function
//Google alows GSuite accounts scripts to run for 30 minutes!!  Free accounts are still 4 - 6 minutes
function isTimeUp_(start){
  let now = new Date();
  return now.getTime() - start.getTime() > 1500000; //5 min = 300000  25 min = 1500000 1 min = 60000
}