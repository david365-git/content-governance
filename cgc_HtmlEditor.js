function cgcEditorCell_(id) {
  id=String(id||'').trim();
  if(!/^\d+$/.test(id)) throw Error('Invalid Post ID.');
  var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('CGC_SPREADSHEET_ID')), sh=ss.getSheetByName('posts');
  if(!sh||sh.getLastRow()<2) throw Error('Posts sheet empty or missing.');
  var matches=sh.getRange(2,4,sh.getLastRow()-1,1).getDisplayValues().reduce(function(a,r,i){if(r[0].trim()===id)a.push(i+2);return a;},[]);
  if(matches.length!==1)throw Error('Expected exactly one posts row for '+id);
  return {cell:sh.getRange(matches[0],98),title:sh.getRange(matches[0],2).getDisplayValue()};
}
function cgcEditorHash_(s){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8));}
function cgcLoadHtml(id){
  var x=cgcEditorCell_(id);
  if(x.cell.getFormula())throw Error('CT contains a formula; editor will not overwrite it.');
  var html=String(x.cell.getValue()||'');
  return {html:html,revision:cgcEditorHash_(html),title:x.title,id:String(id),version:CGC_VERSION};
}
function cgcSaveHtml(id,html,revision){
  if(typeof html!=='string'||!html.trim()||html.length>50000||/^\s*=/.test(html))throw Error('CT must contain non-empty HTML within the 50,000 character cell limit.');
  var lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    var x=cgcEditorCell_(id);
    if(x.cell.getFormula()||cgcEditorHash_(String(x.cell.getValue()||''))!==revision)throw Error('CT changed since opening. Copy your edits before reloading; nothing was saved.');
    x.cell.setValue(html);SpreadsheetApp.flush();
    return {revision:cgcEditorHash_(html)};
  }finally{lock.releaseLock();}
}
function cgcEditorOutput_(id,dialog){
  var t=HtmlService.createTemplateFromFile('cgc_HtmlEditor_UI');t.postId=String(id);t.sheetDialog=!!dialog;
  return t.evaluate().setTitle('Abbey HTML Editor');
}
function cgcOpenSheetHtmlEditor(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getActiveSheet(),row=sh.getActiveCell().getRow();
  if(sh.getName()!=='posts'||row<2){SpreadsheetApp.getUi().alert('Select an article row in posts first.');return;}
  var id=sh.getRange(row,4).getDisplayValue();
  if(!/^\d+$/.test(id))throw Error('Invalid Post ID.');
  SpreadsheetApp.getUi().showModalDialog(cgcEditorOutput_(id,true).setWidth(1500).setHeight(850),'Abbey HTML and WYSIWYG Editor');
}
