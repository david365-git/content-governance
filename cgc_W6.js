/** Web-console W6. All writes require a reviewed revision and live WP verification. */
function cgcW6Data_(id,writing){
 var c=cgcFiContext_(id,writing),d=ce_getW6Data();
 if(!d.success||String(d.postId)!==String(id))throw Error(d.message||'W6 Post ID mismatch.');
 return {c:c,d:d,revision:cgcEditorHash_(JSON.stringify([d.postId,d.url,d.newH1,d.newHtml,d.newMetaTitle,d.newMetaDesc,d.yoastKeyphrase,d.newSchema,d.featuredImageUrl]))};
}
function cgcW6Key_(id){return 'CGC_W6_PENDING_'+String(id);}
function cgcW6Load(id){
 var x=cgcW6Data_(id,false),d=x.d;
 return {data:d,revision:x.revision,blocked:!!PropertiesService.getScriptProperties().getProperty(cgcW6Key_(id))};
}
function cgcW6Verify(id,revision){
 var x=cgcW6Data_(id,false);
 if(x.revision!==revision)throw Error('Article changed since loading. Reload W6.');
 var r=ce_w6WordPressPreflight({postId:id});
 r.blocked=!!PropertiesService.getScriptProperties().getProperty(cgcW6Key_(id));return r;
}
function cgcW6Targets_(x){
 var sh=x.c.sh,ss=sh.getParent(),q=ss.getSheetByName('Google Love Batch Queue');
 var id=String(x.d.postId),row=x.c.a.row;
 if(sh.getRange(row,5).getFormula())throw Error('Posts publication status contains a formula.');
 if(!q)throw Error('Google Love Batch Queue missing.');
 var h=q.getRange(1,1,1,15).getDisplayValues()[0];
 if(h[0]!=='Post ID'||h[4]!=='Status'||h[12]!=='Published Date (WordPress)'||h[13]!=='Last Updated Date (WordPress)')throw Error('Unexpected queue headings.');
 var qr=glb_findQueueRow_(q,id);
 if(qr<2)throw Error('Selected post not found in queue.');
 if(q.getRange(qr,5).getFormula()||q.getRange(qr,13,1,2).getFormulas()[0].some(Boolean))throw Error('Queue publication fields contain formulas.');
 return {p:sh.getRange(row,5),q:q,qr:qr};
}
function cgcW6Publish(id,mode,revision,verified){
 if(['update','republish'].indexOf(mode)<0||!verified||!verified.publishedDate||!verified.modifiedDate||!verified.status)throw Error('Verify WordPress before publishing.');
 var lock=LockService.getScriptLock();if(!lock.tryLock(1000))throw Error('Another operation is active.');
 var props=PropertiesService.getScriptProperties(),key=cgcW6Key_(id),attempted=false;
 try{
  var x=cgcW6Data_(id,true);
  if(props.getProperty(key))throw Error('Previous W6 write requires reconciliation. Do not publish again.');
  if(x.revision!==revision)throw Error('Article content or metadata changed. Reload W6.');
  var d=x.d;
  if(!d.newH1||!d.newHtml||!d.newSchema||!d.newMetaTitle||!d.newMetaDesc)throw Error('H1, CT, schema and metadata are required.');
  if(/class\s*=\s*["'][^"']*\bw2c-media-placeholder\b/i.test(d.newHtml))throw Error('Unresolved W2C placeholders found in CT.');
  var t=cgcW6Targets_(x),live=ce_w6WordPressPreflight({postId:id});
  if(!live.success||live.status!==verified.status||live.publishedDate!==verified.publishedDate||live.modifiedDate!==verified.modifiedDate)throw Error('Live WordPress post changed. Verify again.');
  props.setProperty(key,JSON.stringify({mode:mode,at:new Date().toISOString(),revision:revision}));attempted=true;
  var result=ce_w6DirectPublishAndRecord({postId:id,mode:mode,verifiedStatus:live.status,verifiedPublishedDate:live.publishedDate,verifiedModifiedDate:live.modifiedDate});
  if(!result||!result.success){
   if(result&&!result.published&&!result.partial&&!result.retryBlocked){props.deleteProperty(key);attempted=false;}
   return Object.assign({success:false},result||{message:'No W6 response. Do not retry.'},{blocked:attempted});
  }
  // Only after the original W6 receipt and log/site-export writes are successful.
  var action=mode==='republish'?'Republished':'Updated';
  var previous=t.p.getDisplayValue(),note=t.p.getNote();
  t.p.setNote((note?note+'\n':'')+new Date().toISOString()+' W6 '+action+'. Previous value: '+previous);
  t.p.setValue(action);t.q.getRange(t.qr,5).setValue(action);
  t.q.getRange(t.qr,13,1,2).setNumberFormat('@').setValues([[result.publishedDate,result.modifiedDate]]);
  SpreadsheetApp.flush();
  props.deleteProperty(key);attempted=false;
  result.blocked=false;result.message+=' Posts publication status and queue dates refreshed.';return result;
 }catch(e){
  if(attempted)return {success:false,blocked:true,message:'W6 write or recording could not be verified. DO NOT RETRY. '+e.message};
  throw e;
 }finally{lock.releaseLock();}
}
function cgcW6Output_(id){var t=HtmlService.createTemplateFromFile('cgc_W6_UI');t.postId=id;return t.evaluate().setTitle('Abbey W6 WordPress Publication');}
