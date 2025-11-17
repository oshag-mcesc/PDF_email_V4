//This fixes the headers when student data is copied from the FileIDs tab.
const fixHeaders = ()=>{
  let ss = SpreadsheetApp.getActiveSpreadsheet()
  let tb = ss.getActiveSheet()
  let dt = tb.getRange(2,2,tb.getLastRow()-1,1).getValues().flat()
  //hold the results
  let rslt = []
  //the regex to use
  let regex = /(\D+)(?:,\s)(\D+)/
  //loop through each and get what you need
  dt.forEach(item =>{
    let matches = regex.exec(item)
    rslt.push([matches[0], matches[1],matches[2]])
  })
  rslt.unshift(["StudLastFirst", "StudLast","StudFirst"])
  tb.getRange(1,tb.getLastColumn()+1,rslt.length,rslt[0].length).setValues(rslt)
  tb.getRange("B1").setValue("StudLastFirst_OLD")
  tb.getRange(1,tb.getLastColumn()+1,1,1).setValue("New")
  //console.log(rslt)
}