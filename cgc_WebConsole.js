/** Governance Console v1.0. Existing sheet UI is unchanged. */
var CGC_VERSION = '1.0.7';
function cgcOpenConsole() {
  return HtmlService.createHtmlOutputFromFile('cgc_WebConsole_UI').setTitle('Abbey Content Governance Console');
}
// Run once from the bound Apps Script editor before web deployment.
function cgcConfigureSpreadsheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || !ss.getSheetByName('posts') || !ss.getSheetByName('Google Love Batch Queue')) throw new Error('Run from the bound Content Governance project.');
  PropertiesService.getScriptProperties().setProperty('CGC_SPREADSHEET_ID', ss.getId());
}
function cgcGetQueue() {
  var id = PropertiesService.getScriptProperties().getProperty('CGC_SPREADSHEET_ID');
  if (!id) throw new Error('Run cgcConfigureSpreadsheet in the bound Apps Script editor first.');
  var ss = SpreadsheetApp.openById(id), p = ss.getSheetByName('posts'), q = ss.getSheetByName('Google Love Batch Queue');
  if (!p || !q) throw new Error('Required sheet missing.');
  var h = q.getRange(1,1,1,15).getDisplayValues()[0];
  if (h[0] !== 'Post ID' || h[4] !== 'Status' || h[11] !== 'Stone Type') throw new Error('Unexpected queue schema.');
  var n = p.getLastRow()-1, map = Object.create(null);
  if (n>0) {
    var colors = p.getRange(2,4,n,1).getBackgrounds();
    var rows = p.getRange(2,2,n,7).getDisplayValues(), loc = p.getRange(2,115,n,2).getDisplayValues();
    rows.forEach(function(r,i){ var k=r[2].trim(); if(!k)return; if(map[k]) {map[k].duplicate=true;return;} map[k]={title:r[0],url:r[1],idBackground:colors[i][0],publication:r[3],material:r[5],type:r[6],locality:loc[i][0],parent:loc[i][1]}; });
  }
  var queue = q.getLastRow()>1?q.getRange(2,1,q.getLastRow()-1,15).getDisplayValues():[];
  return {version:CGC_VERSION, rows:queue.filter(function(r){return r[0].trim();}).map(function(r){var k=r[0].trim(), a=map[k];return {id:k,idBackground:a?a.idBackground:'',title:a?a.title:r[2],material:a?a.material:r[11],type:a?a.type:r[3],publication:a?a.publication:'',locality:a?a.locality:'',parent:a?a.parent:'',issue:!a?'Missing posts row':a.duplicate?'Duplicate posts ID':'',status:r[4],ci:r[5],gl:r[6],message:r[9],published:r[12],updated:r[13],url:(a&&a.url)||r[14]};})};
}

function cgcEditorReturnUrl(){return ScriptApp.getService().getUrl();}
