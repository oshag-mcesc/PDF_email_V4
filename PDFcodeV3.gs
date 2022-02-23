//will create PDFs from a folder of Docs
function toPDFv3(){
  //Check to make sure folder has been set, get out if it has not!
  if(!preCheck()){return};
  //try to get destination folder
  let props = propsNS.getProps();
  let destFolderId = propsNS.getDestinationFolder();
  let colIDnum = 8; //HARD CODED!!!
  let startRow = parseInt(props.startRow);
  
  if(destFolderId == 'folderID'){
    errorhandler_("Please set the PDF folder Id.","PDF Folder ID ");
    return;
    }
  //set a message that we started
  SpreadsheetApp.getActiveSpreadsheet().toast("Working on it!", "Started!", 2)
  //get the data
  let ss = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  let theData = ss.getRange(2,colIDnum, ss.getLastRow()-1, 1).getValues();

  //flatten the 2d array to 1d and get length
  let theIDs = theData.flat();
  let rows = theIDs.length;
  
  let rslts = {};  //object to hold the results
  rslts.done = true; //set the done flag to be true to start with... get's set to false if not done
  let start = new Date();  //set start time
//  
  try{
  //for each fileId get it as a PDF and create a new file with it
  //then get the file, move it and delete it.
  for (let row = startRow; row < rows; row++){
    let temp = DriveApp.getFileById(theIDs[row]).getAs("application/pdf");
    let thePDF = DriveApp.createFile(temp);
    //get the new file
    let file = DriveApp.getFileById(thePDF.getId());
    //move it
    DriveApp.getFolderById(destFolderId).addFile(file);
    //delete it from root
    DriveApp.getRootFolder().removeFile(file);
    //check if time is up, get out if it is
    if(isTimeUp_(start)){
       rslts = {done:"false", rowNum: row+1};
       //Logger.log("Limit met!!!");
       break; //get out if time is up!!
       }//end if    
   }//end for loop
    switch(rslts.done){
      case true:
      case "true":
        PropertiesService.getScriptProperties().deleteProperty("startRow"); //get rid of the startRow property, not needed if all done
        getListOfDocURLs(destFolderId,ss); //add the info to the spreadsheet
        getParentEmail(ss); //get the parent emails
        SpreadsheetApp.getActiveSpreadsheet().toast("Got done in time!", "All done!", -1)
        break;
      case "false":
        saveSettings(rslts); //save the new start row
        SpreadsheetApp.getActiveSpreadsheet().toast("Exceeded time limit! Please run createPDfs again.", "NOT done yet!", -1)
        break;
    }//end switch    
  }//end Try
  catch(err){
    errorhandler_(err,"PDF creation ");
  }//end catch

}//end toPDFv3

/**
 * Generates a list of docIds and titles to check
 * 
 * @param {string} FolderID the id of the folder with the docs
 * @param {string} sheet reference to sheet where the info is to entered
 * @return {boolean} done returns true if done
 */
function getListOfDocURLs(FolderID, sheet, startCol){
  try{
    var fld = DriveApp.getFolderById(FolderID);
    var files = fld.getFiles();
    var rslts = [];
    while (files.hasNext()) {
     var file = files.next();
     rslts.push([file.getName(),file.getUrl()]);
  }
    rslts.sort();
    var col = startCol ? startCol : sheet.getLastColumn()+1;
    var rng = sheet.getRange(2, col, rslts.length, 2);
    rng.setValues(rslts);
    var headers = sheet.getRange(1,col,1,2);
    headers.setValues([['pdfDocName','pdfDocURL']]);
    return true;
  }
  catch(err){
  return false;
  } 
}

/**
 * Generates a list of parent emails based off student id
 * 
 * @param {string} sheet reference to sheet where the info is to entered
 */
function getParentEmail(theSheet){
  let ss = theSheet;
  let parentTab = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('parentEmails');
  //parent data has studIDs starting in column C and ends with emails in column G
  //get data studID is in 0 and email is in 4 (1st and 5th columns)
  let parentData = parentTab.getRange(2,3,parentTab.getLastRow()-1,5).getValues();
  
  //let ss = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('mrbg2');
  let theData = ss.getRange(2,1, ss.getLastRow()-1, 1).getValues();
  let theIDs = theData.flat();
  
  let rslt = [];

  theIDs.forEach(id =>{
    let ind = parentData.findIndex(k => k[0]==id);
    if(ind >=0){
      rslt.push([parentData[ind][4]]);
    }
    else{
      rslt.push(["Student ID missing"]);
    }
    
  });
  //console.log(rslt);
  let lastCol = ss.getLastColumn()+1;
  ss.getRange(2, lastCol,rslt.length,rslt[0].length).setValues(rslt);
  ss.getRange(1, lastCol,1,1).setValue('pEmail');
}









