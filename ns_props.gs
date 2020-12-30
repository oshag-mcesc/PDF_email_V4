//Show the settings dialog
function showSettings() {
  let props = propsNS.getProps();
  let html = HtmlService.createTemplateFromFile('settings');
  html.folderID = props.folderID;
  let thehtml = html.evaluate().setWidth(700).setHeight(400);
 
  SpreadsheetApp.getUi() // Or DocumentApp or SlidesApp or FormApp.
      .showModalDialog(thehtml,"Info");
}

//property namespace
const propsNS = (()=>{
  let m_props = PropertiesService.getScriptProperties();
  let m_theID = m_props.getProperty("folderID") ? m_props.getProperty("folderID"):"folderID";
  let m_rowNum = m_props.getProperty("startRow") ? m_props.getProperty("startRow"):"0"; 

  const m_getProps=()=>{
    let rslts = {folderID:m_theID, 
               startRow:m_rowNum,
               };
  return rslts;
  }

  const m_getDestinationFolder =()=>{
    return m_theID;
  }

  const m_saveSettings=(info)=>{
    if(info.folderID){m_props.setProperty("folderID", info.folderID)};
    if(info.rowNum){m_props.setProperty("startRow", info.rowNum)};
  }
  //return what is exposed by this namespace
  return{
    getProps:m_getProps,
    getDestinationFolder:m_getDestinationFolder,
    saveSettings:m_saveSettings
  }
})();

//called from the web page/dialog
const saveSettings =(info)=>{
  propsNS.saveSettings(info);
  
}

//testing and t shoot helpers below
const checkProps = () =>{
  let allProps = PropertiesService.getScriptProperties().getProperties();
  for (var key in allProps) {
  console.log('Key: %s, Value: %s', key, allProps[key]);
  }
}

const delProps = ()=>{
  PropertiesService.getScriptProperties().deleteAllProperties();
}
folderID: string;