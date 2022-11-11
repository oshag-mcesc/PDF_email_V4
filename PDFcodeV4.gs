//will create PDFs from a folder of Docs
function toPDFv4(){
  //Check to make sure folder has been set, get out if it has not!
  if(!preCheck()){return};
  //try to get destination folder
  let props = propsNS.getProps();
  let destFolderId = propsNS.getDestinationFolder();
  let startRow = parseInt(props.startRow);
  //If the student info was copied and pasted from the TCG tab this needs to be false.  IF it came from runggin "getDocList" then this needs to be true
  let byDocList = false
  
  if(destFolderId == 'folderID'){
    errorhandler_("Please set the PDF folder Id.","PDF Folder ID ");
    return;
    }
  //set a message that we started
  SpreadsheetApp.getActiveSpreadsheet().toast("Working on it!", "Started!", -1)
  //get the data
  let ss = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  //get col headers from the sheet
  let colHeaders = ss.getRange(1,1,1,ss.getLastColumn()).getValues()[0];
  let studentIDnum = colHeaders.indexOf("StudentNumber");
  //is there a col of student id's?  If not we need to get them
  if(studentIDnum==-1){
    //the student data is from docIDlist need to set flag
    byDocList=true
    //need to send theData to be processed for ID
    let newData = uts.cGetStudNumbers(ss.getRange(2,1,ss.getLastRow()-1,ss.getLastColumn()).getValues());
    let info = {
      sheetName: ss.getName(),
      headers: [['StudentNumber','StudLastFirst','DocID']],
      data: newData
    };
    let rslt = uts.cWriteData(info);
    //get new column headers
    colHeaders = ss.getRange(1,1,1,ss.getLastColumn()).getValues()[0];
  }
  //Get DocID index from col headers, add 1 since arrays are 0 based
  let colIDnum = colHeaders.indexOf("DocID")+1;
  //now get just the DocIDs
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
        if(byDocList){fixHeaders()}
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

}//end toPDFv4

/**
 * Generates a list of docIds and titles to check
 * 
 * @param {string} FolderID the id of the folder with the docs
 * @param {string} sheet reference to sheet where the info is to entered
 * @return {boolean} done returns true if done
 */
function getListOfDocURLs(FolderID, sheet, startCol){
  try{
    let fld = DriveApp.getFolderById(FolderID);
    let files = fld.getFiles();
    let rslts = [];
    while (files.hasNext()) {
     let file = files.next();
     rslts.push([file.getName(),file.getUrl()]);
  }
    rslts.sort();
    let col = startCol ? startCol : sheet.getLastColumn()+1;
    let headers = [['pdfDocName','pdfDocURL']];

    let info ={
      sheetName: sheet.getName(),
      headers: headers,
      data:rslts,
      startCol:col
    };
  
    let rslt = uts.cWriteData(info)
    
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
 * @param {int} studIDcol column index for where Student IDs are, defaults to 1
 */
function getParentEmail(theSheet,studIDcol){
  let ss = theSheet;
  let idCol = studIDcol ? studIDcol : 1;
  let parentTab = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('parentEmails');
  //parent data has studIDs starting in column C and ends with emails in column G
  //get data studID is in 0 and email is in 4 (1st and 5th columns)
  let parentData = parentTab.getRange(2,3,parentTab.getLastRow()-1,5).getValues();
  
  //let ss = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('mrbg2');
  let theData = ss.getRange(2,idCol, ss.getLastRow()-1, 1).getValues();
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


// const doEmials =()=>{
//   let tab = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SHSMidYear21-22")
//   getParentEmail(tab)
// }






