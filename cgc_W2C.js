function cgcW2CContext_(id){
 var c=cgcFiContext_(id,true);
 if(c.sh.getRange(c.a.row,98).getFormula()||c.sh.getRange(c.a.row,167,1,2).getFormulas()[0].some(Boolean))throw Error('W2C output cells contain formulas.');
 return c;
}
function cgcW2CRevision_(c){return cgcEditorHash_(JSON.stringify([98,168].map(function(n){return String(c.sh.getRange(c.a.row,n).getValue()||'');})));}
function cgcW2CPlan(id,revision){
 var lock=LockService.getScriptLock();if(!lock.tryLock(1000))throw Error('Another operation is active.');
 try{
  var c=cgcW2CContext_(id);
  if(!revision||cgcW2CRevision_(c)!==revision)throw Error('Article HTML changed. Reload before planning.');
  var result=bc_runW2CPlanningAutomated();
  SpreadsheetApp.flush();return result;
 }finally{lock.releaseLock();}
}
function cgcW2CLoad(id){
 var c=cgcFiContext_(id,false),html=String(c.sh.getRange(c.a.row,168).getValue()||'');
 return {success:true,html:html,revision:cgcW2CRevision_(c),title:c.a.title};
}
function cgcW2CSave(id,html,revision){
 if(typeof html!=='string'||!html.trim()||html.length>50000||/^\s*=/.test(html)||/class\s*=\s*["'][^"']*\bw2c-media-placeholder\b/i.test(html))throw Error('Build final HTML without media placeholders first.');
 var lock=LockService.getScriptLock();if(!lock.tryLock(1000))throw Error('Another operation is active.');
 try{var c=cgcW2CContext_(id);if(!revision||cgcW2CRevision_(c)!==revision)throw Error('CT or FL changed since loading. Copy your edits and reload before saving.');
 var r=saveW2CFinalHtmlToSheet(html);SpreadsheetApp.flush();if(r.success)r.revision=cgcW2CRevision_(c);return r;}finally{lock.releaseLock();}
}
function cgcW2COutput_(id){
 var t=HtmlService.createTemplateFromFile('cgc_W2C_UI');t.postId=id;
 // Reuse the existing W2C UI and DOM formatter; only the row-bound calls change.
 var s=HtmlService.createHtmlOutputFromFile('ce_Sidebar_W2C').getContent().replace(/\r\n/g,'\n');
 s=s.replace('style="display:none">','style="display:block">')
 .replace(/\.bc_runW2CPlanningAutomated\(\)/g,'.cgcW2CPlan(cgcPostId,cgcRevision)')
 .replace(/\.getW2CFinalHtmlFromSheet\(\)/g,'.cgcW2CLoad(cgcPostId)')
 .replace(/\.saveW2CFinalHtmlToSheet\(\s*html\s*\)/g,'.cgcW2CSave(cgcPostId,html,cgcRevision)')
 .replace("String(res.html || '');","String(res.html || '');\n      cgcRevision=res.revision; document.getElementById('articleTitle').textContent=res.title||'';")
 .replace("resultDiv.innerText =\n            '✔ Updated HTML saved to columns FL and CT.';","cgcRevision=res.revision; resultDiv.innerText = res.message;")
 .replace(/#2e7d32|#558b2f/gi,'#245da8').replace(/#c62828|#b71c1c/gi,'#805400');
 t.sidebar=s;return t.evaluate().setTitle('Abbey W2C Media Review');
}
