function cgcFiContext_(id,writing){
 id=String(id||'').trim();if(!/^\d+$/.test(id))throw Error('Invalid Post ID');
 var job=glb_backgroundRead_();if(writing&&job&&(job.state==='RUNNING'||job.inflight))throw Error('Stop processing before changing featured image.');
 var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('CGC_SPREADSHEET_ID'));SpreadsheetApp.setActiveSpreadsheet(ss);
 var a=glb_lookup_(id),sh=glb_posts_();ss.setActiveSheet(sh);sh.setActiveRange(sh.getRange(a.row,1));
 if(sh.getActiveRange().getRow()!==a.row||String(sh.getRange(a.row,4).getDisplayValue()).trim()!==id)throw Error('Post context verification failed');
 return {a:a,sh:sh};
}
function cgcFiRead(id){var c=cgcFiContext_(id,false),h=c.sh.getRange(1,1,1,c.sh.getLastColumn()).getDisplayValues()[0],v=c.sh.getRange(c.a.row,1,1,h.length).getDisplayValues()[0];function get(k){return v[h.indexOf(k)]||'';}return {id:c.a.id,title:c.a.title,meta:get('New Meta Title'),url:get('Featured Image URL'),filename:get('Featured Image Filename'),altText:get('Featured Image Alt Text')};}
function cgcFiPrompt(id,kind){cgcFiContext_(id,false);var r=kind==='before'?buildBeforeAfterFeaturedImagePrompt():kind==='title'?fiSuggestTitlePrompt():buildFeaturedImagePrompt();if(!r||r.error||r.success===false)throw Error(r&&(r.error||r.message)||'Prompt generation failed');if(kind!=='title'&&String(r.postId)!==String(id))throw Error('Prompt Post ID mismatch');return r;}
function cgcFiRefreshSchema_(id){
 var c=cgcFiContext_(id,true),r=generateSchemaForActiveRow();
 if(!r||!r.success)return {success:false,message:r&&r.message||'No W5C result'};
 SpreadsheetApp.flush();
 var image=ce_w6CanonicalAbbeyUrls_(String(c.sh.getRange(c.a.row,143).getValue()||'').trim()),raw=ce_w6CanonicalAbbeyUrls_(String(c.sh.getRange(c.a.row,92).getValue()||''));
 var m=raw.match(/<script\b[^>]*>([\s\S]*?)<\/script>/i),schema=JSON.parse(m?m[1]:raw),nodes=schema['@graph']||[schema];
 if(image&&!nodes.some(function(n){if(!n)return false;var t=Array.isArray(n['@type'])?n['@type']:[n['@type']];return t.some(function(x){return x==='Article'||x==='Service';})&&(Array.isArray(n.image)?n.image:[n.image]).some(function(x){return x===image||(x&&(x.url===image||x.contentUrl===image));});}))return {success:false,message:'Saved W5C schema does not match featured image.'};
 return {success:true,message:'W5C schema regenerated and verified for Post '+id+'.'};
}
function cgcFiRefreshSchema(id){var lock=LockService.getScriptLock();lock.waitLock(10000);try{return cgcFiRefreshSchema_(id);}finally{lock.releaseLock();}}
function cgcFiSchemaResult_(id,r){
 if(!r.success&&!r.imageSaved)return r;
 r.imageSaved=true;
 try{var s=cgcFiRefreshSchema_(id);r.schemaUpdated=!!s.success;r.message+=' '+s.message;if(!s.success){r.success=false;r.message+=' Image saved; refresh W5C before publishing. Do not upload again.';}}
 catch(e){r.success=false;r.schemaUpdated=false;r.message+=' Image saved; W5C refresh failed: '+e.message+'. Do not upload again.';}
 return r;
}
function cgcFiSave(id,url,filename,alt){
 var lock=LockService.getScriptLock();lock.waitLock(10000);try{
 cgcFiContext_(id,true);if(!/^https:\/\/www\.abbeyfloorcare\.co\.uk\/wp-content\/uploads\//i.test(url)||!(/^[a-z0-9][a-z0-9-]*\.webp$/i.test(filename))||!alt.trim()||/^\s*[=+@-]/.test(alt))throw Error('Enter a valid Abbey WordPress upload URL, WebP filename and descriptive alt text.');
 return cgcFiSchemaResult_(id,saveFeaturedImageToSheet(url,filename,alt,id));
 }finally{lock.releaseLock();}
}
function cgcFiUpload(id,request){
 var lock=LockService.getScriptLock();lock.waitLock(10000);try{
 cgcFiContext_(id,true);request.postId=String(id);if(!request.altText||!request.altText.trim()||/^\s*[=+@-]/.test(request.altText))throw Error('Enter descriptive alt text.');
 return cgcFiSchemaResult_(id,ceFiUploadImageToWordPress(request));
 }finally{lock.releaseLock();}
}
function cgcFiOutput_(id){var t=HtmlService.createTemplateFromFile('cgc_FeaturedImage_UI');t.postId=id;return t.evaluate().setTitle('Abbey Featured Image');}
