function cgcCorrectPublication(id,action){
 id=String(id||'').trim();
 if(!/^\d+$/.test(id)||['Republished','Updated'].indexOf(action)<0)throw Error('Invalid Post ID or publication action.');
 var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('CGC_SPREADSHEET_ID'));
 var p=ss.getSheetByName('posts'),q=ss.getSheetByName('Google Love Batch Queue');
 if(!p||!q)throw Error('Required sheet missing.');
 // Fetch only this post; this is a read-only WordPress request.
 var live=glb_wpPublishedMetadata_([id])[id];
 if(!live||!live.published||!live.modified)throw Error('Live WordPress dates unavailable; no sheet changes made.');
 var lock=LockService.getScriptLock();lock.waitLock(15000);
 try{
  function find(sh,col){var matches=[];if(sh.getLastRow()>1)sh.getRange(2,col,sh.getLastRow()-1,1).getDisplayValues().forEach(function(r,i){if(r[0].trim()===id)matches.push(i+2);});if(matches.length!==1)throw Error('Expected one matching Post ID in '+sh.getName());return matches[0];}
  var pr=find(p,4),qr=find(q,1),h=q.getRange(1,1,1,15).getDisplayValues()[0];
  if(h[0]!=='Post ID'||h[4]!=='Status'||h[12]!=='Published Date (WordPress)'||h[13]!=='Last Updated Date (WordPress)')throw Error('Unexpected queue schema; no changes made.');
  var pc=p.getRange(pr,5),qs=q.getRange(qr,5),dates=q.getRange(qr,13,1,2);
  if(pc.getFormula()||qs.getFormula()||dates.getFormulas()[0].some(Boolean))throw Error('A target field contains a formula; no changes made.');
  var previous=String(pc.getDisplayValue()),oldStatus=String(qs.getDisplayValue());
  if(/RUNNING|QUEUED|IN.PROGRESS/i.test(oldStatus))throw Error('Article is queued or processing; finish that operation first.');
  // Column E has historically contained dates. Preserve the previous value in a note.
  var note=pc.getNote();pc.setNote((note?note+'\n':'')+new Date().toISOString()+' Manual publication correction. Previous value: '+previous);
  var colour=action==='Republished'?'#ffff00':'#7030a0',font=action==='Republished'?'#000000':'#ffffff';
  pc.setValue(action);p.getRange(pr,4).setBackground(colour).setFontColor(font);
  qs.setValue(action);q.getRange(qr,1).setBackground(colour).setFontColor(font);
  dates.setValues([[live.published,live.modified]]).setNumberFormat('dd/MM/yyyy HH:mm');
  SpreadsheetApp.flush();
  return {message:'Post '+id+' recorded as '+action+'. Live WordPress dates refreshed. WordPress itself was not changed.'};
 }finally{lock.releaseLock();}
}
