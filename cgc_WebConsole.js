/** Governance Console v1.0. Existing sheet UI is unchanged. */
var CGC_VERSION = '1.5.6';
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

/** Explicit owner action. Reads published WordPress content; writes only the Social Article Library. */
function cgcSendArticleToSocial(id){
 id=String(id||'').trim();
 if(!/^\d+$/.test(id))throw Error('Invalid Post ID.');
 var lock=LockService.getScriptLock();if(!lock.tryLock(1500))throw Error('Another Content Engine operation is active. Try again after it finishes.');
 try{
  var job=glb_backgroundRead_();
  if(job&&(job.state==='RUNNING'||job.inflight||job.state==='REVIEW REQUIRED'))throw Error('Finish or resolve background processing before sending.');
  var props=PropertiesService.getScriptProperties();
  if(props.getProperty('CGC_W6_PENDING_'+id))throw Error('Resolve the outstanding W6 publication check first.');
  var sheetId=props.getProperty('CGC_SPREADSHEET_ID');
  if(!sheetId)throw Error('Governance spreadsheet is not configured.');
  var ss=SpreadsheetApp.openById(sheetId),source=ss.getSheetByName('posts');
  if(!source||source.getLastRow()<2)throw Error('Posts sheet missing or empty.');
  var matches=[];source.getRange(2,4,source.getLastRow()-1,1).getDisplayValues().forEach(function(row,i){if(row[0].trim()===id)matches.push(i+2);});
  if(matches.length!==1)throw Error('Expected exactly one posts row for '+id+'. Nothing sent.');
  var live=ce_w6WpRequest_('get','/wp-json/wp/v2/posts/'+id+'?context=edit&_fields=id,status,link,modified,title,content');
  if(String(live.id)!==id||live.status!=='publish'||typeof (live.content&&live.content.raw)!=='string'||!live.content.raw.trim()||typeof (live.title&&live.title.raw)!=='string'||!live.title.raw.trim())throw Error('WordPress did not confirm a currently published article with readable content. Nothing sent.');
  if(/class\s*=\s*["'][^"']*\bw2c-media-placeholder\b/i.test(live.content.raw))throw Error('Published content contains unresolved media placeholders. Nothing sent.');
  var result=ce_sendArticleRowToSocialManager_(source,matches[0],live);
  SpreadsheetApp.flush();
  result.message='Post '+id+(result.action==='UNCHANGED'?' is already up to date in':result.action==='CREATED'?' added to':' updated in')+' Social Content Manager Article Library.\nLive published WordPress content and image references verified.\nOpen Social Content Manager and run Prepare Outstanding Articles. No social posts published.';
  return result;
 }finally{lock.releaseLock();}
}
