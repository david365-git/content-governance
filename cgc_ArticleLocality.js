function cgcSaveLocality(id,locality,parent,expectedLocality,expectedParent){
 id=String(id||'').trim();
 if(!/^\d+$/.test(id))throw Error('Invalid Post ID.');
 function clean(v){if(typeof v!=='string'||v.length>200||/^\s*[=+@-]/.test(v)||/[\r\n]/.test(v))throw Error('Invalid location text.');return v.trim();}
 locality=clean(locality);parent=clean(parent);
 var lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  var job=glb_backgroundRead_();
  if(job&&(job.state==='RUNNING'||job.inflight))throw Error('Background processing is active. Wait until it finishes before editing locality.');
  var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('CGC_SPREADSHEET_ID')),p=ss.getSheetByName('posts');
  if(!p||p.getLastRow()<2)throw Error('Posts sheet missing or empty.');
  var h=p.getRange(1,115,1,2).getDisplayValues()[0];
  if(h[0]!=='Locality'||h[1]!=='Parent Area')throw Error('Unexpected locality column headings: '+h.join(' / '));
  var matches=[];p.getRange(2,4,p.getLastRow()-1,1).getDisplayValues().forEach(function(r,i){if(r[0].trim()===id)matches.push(i+2);});
  if(matches.length!==1)throw Error('Expected exactly one posts row for '+id);
  var row=matches[0],type=p.getRange(row,8).getDisplayValue(),range=p.getRange(row,115,1,2),old=range.getDisplayValues()[0];
  if(range.getFormulas()[0].some(Boolean))throw Error('Location cells contain a formula; no changes made.');
  if(old[0]!==expectedLocality||old[1]!==expectedParent)throw Error('Location changed since opening. Refresh the queue before editing.');
  if((type==='Case Study'||type==='Geo Service Page')&&!locality)throw Error('Locality is required for '+type+'.');
  range.setValues([[locality,parent]]);SpreadsheetApp.flush();
  return {locality:locality,parent:parent,message:'Location saved for Post '+id+'. Existing location context and search term were not regenerated.'};
 }finally{lock.releaseLock();}
}
function cgcProcessingStatus(){return glb_backgroundStatus();}

function cgcStartProcessing(id,mode){
 id=String(id||'').trim();
 if(!/^\d+$/.test(id)||['full','solOnly','ciOnly'].indexOf(mode)<0)throw Error('Invalid processing request.');
 var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('CGC_SPREADSHEET_ID'));
 SpreadsheetApp.setActiveSpreadsheet(ss);
 var a=glb_lookup_(id),sh=glb_posts_();
 if(!a.material.trim())throw Error('Stone type is missing.');
 if((a.type==='Case Study'||a.type==='Geo Service Page')&&!sh.getRange(a.row,115).getDisplayValue().trim())throw Error('Locality is required before processing.');
 return glb_backgroundStart(id,mode);
}
function cgcStopProcessing(){return glb_backgroundStop();}
