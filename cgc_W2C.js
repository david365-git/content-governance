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
 .replace('✔ Save Updated HTML to FL + CT','✔ Save Final Approved HTML to FL + CT')
 .replace('Accepted media URLs are inserted as final figure HTML.','Accepted media URLs are inserted as final figure HTML. You can edit or paste the entire article here or open the review editor before saving.')
 .replace(/(<button\s+class="btn-copy"\s+onclick="w2cCopyUpdatedHtml\(\)")/,'<button type="button" class="btn-generate" onclick="cgcOpenReview()">Review / edit updated HTML</button>\n        $1')
 .replace(/#2e7d32|#558b2f/gi,'#245da8').replace(/#c62828|#b71c1c/gi,'#805400');
 // Override copy handlers only in the web workspace; leave the sheet sidebar unchanged.
 s=s.replace('</script>',[
 "w2cCopyCurrentHtml=function(){return cgcCopyText(document.getElementById('w2cCurrentHtml').value,document.querySelector('[onclick=\"w2cCopyCurrentHtml()\"]'));};",
 "w2cCopyUpdatedHtml=function(){return cgcCopyText(document.getElementById('w2cUpdatedHtml').value,document.querySelector('[onclick=\"w2cCopyUpdatedHtml()\"]'));};",
 "w2cCopyGeneratorPrompt=function(n){var field=document.getElementById('w2cPrompt_'+n);if(field)return cgcCopyText(field.value,document.querySelector('[onclick=\"w2cCopyGeneratorPrompt('+n+')\"]'));};",
 "w2cCopySuggestedSlug=function(n,slug){return cgcCopyText(slug,document.getElementById('w2cCopySlug_'+n));};",
 "</script>"
 ].join('\n'));
 t.sidebar=s;t.editorHtml=cgcW2CReviewEditor_();return t.evaluate().setTitle('Abbey W2C Media Review');
}

function cgcW2CReviewEditor_(){
 var e=HtmlService.createHtmlOutputFromFile('cgc_HtmlEditor_UI').getContent().replace(/\r\n/g,'\n');
 e=e.replace("const postId='<?= postId ?>', sheetDialog=<?= sheetDialog ? 'true' : 'false' ?>;","const postId='', sheetDialog=false;")
 .replace('<button id="back">Return to queue / close</button>','<button id="back">Return reviewed HTML</button>')
 .replace('Save HTML to CT','Use reviewed HTML')
 .replace('Loading CT…','Unsaved W2C article')
 .replace("src.value===original?'Saved / unchanged':'Unsaved changes'","src.value===original?'Review draft — not saved to sheet':'Unsaved review changes'")
 .replace('!loaded||busy||src.value===original','!loaded||busy||!src.value.trim()');
 var start=e.indexOf("el('save').onclick=");
 if(start<0)throw Error('Review editor save handler missing');
 var end=e.indexOf('</script>',start);
 if(end<0)throw Error('Review editor script missing');
 e=e.slice(0,start)+
 "function exportReview(){if(!loaded||busy)return;if(visual){var d=frame.contentDocument;if(d&&d.activeElement)d.activeElement.blur();render();}if(!src.value.trim()){msg('HTML cannot be empty.');return;}parent.postMessage({type:'cgc-review-result',html:src.value},'*');}\n"+
 "el('save').onclick=exportReview;el('back').onclick=exportReview;\n"+
 "window.addEventListener('message',function(ev){if(ev.source!==parent||!ev.data)return;if(ev.data.type==='cgc-review-load'&&!loaded&&typeof ev.data.html==='string'){original=ev.data.html;src.value=original;src.disabled=false;loaded=true;el('title').textContent='Unsaved W2C article — review and edit';remember();render();state();parent.postMessage({type:'cgc-review-loaded'},'*');}else if(ev.data.type==='cgc-review-export')exportReview();});\n"+
 "parent.postMessage({type:'cgc-review-ready'},'*');\n"+e.slice(end);
 if(e.indexOf('<?')>=0||e.indexOf('google.script.run')>=0)throw Error('Review editor must not load or save sheet content.');
 return e;
}
