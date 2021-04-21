//Utilities namespace
const uts = (()=>{
  let cDocInfo_ = (aFolderID)=>{
      try{
      var fld = DriveApp.getFolderById(aFolderID);
      var files = fld.getFiles();
      var rslts = [];
      while (files.hasNext()) {
      var file = files.next();
      rslts.push([file.getName(),file.getUrl()]);
    }
      rslts.sort();
    }
    catch(err){
    rslts = false;
    } 
    return rslts;
  }
  /**
   * Writes data to a specific tab in the active spreadsheet
   * 
   * @param {Object} sheetInfo object with the following info
   * @param {string} sheetInfo.sheetName The name of the tab
   * @param {Array} sheetInfo.headers The header array
   * @param {Array} sheetInfo.data The 2D array of data to write
   * @param {int} sheetInfo.startCol The column number to start, defaults to 1 if missing
   * @return {boolean} done returns true if done
   */
  let cWriteData_ = (sheetInfo)=>{
    let done = false;
    try{
      const sheetName = sheetInfo.sheetName;
      const headers = sheetInfo.headers;
      const data = sheetInfo.data;
      const startCol = sheetInfo.startCol ? sheetInfo.startCol : 1;
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const ws = ss.getSheetByName(sheetName);
      ws.getRange(1, startCol, 1, headers[0].length).setValues(headers);
      ws.getRange(2, startCol, data.length, data[0].length).setValues(data);
      done = true;
    }
    catch(e){
      console.log(e);
      done = false;
    }
    return done;
  }
  /**
   *Gets student numbers from title
   * 
   * @param {Array} data The 2D array of data that has doc titles that have studentNumber in the first column
   * @return {Array} the new data with student ID
   */
  let cGetStudNumbers_ =(data)=>{
    let docInfo = data;
    let studIds = docInfo.map((row)=>{
     return row[0].match(/\d+/)[0];
    })
    docInfo.forEach((row,index)=>{
      row.unshift(studIds[index]);
    })
    return docInfo;
  }
  //return what is exposed by this namespace
  return {
    cDocInfo:cDocInfo_,
    cWriteData:cWriteData_,
    cGetStudNumbers: cGetStudNumbers_
  }
  
})();