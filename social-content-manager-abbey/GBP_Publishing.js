/** Owner-clicked GBP publication only. No scheduler, no automatic retry. */
function scm_gbpParent_(){
 const p=PropertiesService.getScriptProperties(),a=p.getProperty('SCM_GBP_ACCOUNT_ID'),l=p.getProperty('SCM_GBP_LOCATION_ID');
 if(a!=='115323436644455847197'||l!=='10748137978072210447')throw Error('Configured listing does not match verified Abbey Floor Care profile.');
 return 'accounts/'+a+'/locations/'+l+'/localPosts';
}
function scm_gbpAttemptKey_(id){return 'SCM_GBP_ATTEMPT_'+id;}
function scm_gbpLog_(p,result,detail,name,url){
 scm_append_(SCM.log,{'Event ID':scm_id_('EVT'),'Social Post ID':p['Social Post ID'],'Article Post ID':p['Article Post ID'],'Image Opportunity ID':p['Opportunity ID'],'Platform':'GBP','Action':'GBP API PUBLICATION','Attempt UTC':scm_now_(),'Result':result,'Platform Post ID':name||'','Published URL':url||'','Details':'GBP: '+String(detail).slice(0,1000),'Request Fingerprint':p['Social Post ID']+'|GBP API'});
}
function scm_gbpRequest_(method,path,body){
 const options={method,headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},muteHttpExceptions:true,followRedirects:false};
 if(body){options.contentType='application/json';options.payload=JSON.stringify(body);}
 const response=UrlFetchApp.fetch('https://mybusiness.googleapis.com/v4/'+path,options);
 let data={};try{data=JSON.parse(response.getContentText());}catch(e){}
 return {code:response.getResponseCode(),data};
}
function scm_gbpRow_(id){
 const queue=scm_rows_(SCM.queue),rows=queue.rows.filter(r=>String(r.item['Social Post ID'])===String(id));
 if(rows.length!==1||rows[0].item.Platform!=='GBP')throw Error('Unique GBP post required.');
 return {queue,row:rows[0],p:rows[0].item};
}
function scm_gbpApplyResult_(q,remote){
 const {queue,row,p}=q,props=PropertiesService.getScriptProperties(),key=scm_gbpAttemptKey_(p['Social Post ID']);
 const name=String(remote.name||''),parent=scm_gbpParent_();
 if(!name.startsWith(parent+'/')||!/^\d+$/.test(name.slice(parent.length+1)))throw Error('Google response lacks an expected publication reference. Do not resend.');
 // Persist remote identity before modifying queue. This survives a partial sheet failure.
 props.setProperty(key,JSON.stringify({name,state:String(remote.state||''),at:scm_now_()}));
 const url=/^https:\/\/(?:www\.)?google\.(?:com|co\.uk)\/[^\s]+$/i.test(String(remote.searchUrl||''))?String(remote.searchUrl):'';
 const live=remote.state==='LIVE',rejected=remote.state==='REJECTED';
 const status=live?'PUBLISHED':rejected?'REVIEW REQUIRED':'PUBLISHING';
 scm_setField_(queue,row,'Platform Post ID',name);
 scm_setField_(queue,row,'Last Error',rejected?'Google rejected the post. Inspect it in Business Profile; do not resend.':'');
 if(live)scm_setField_(queue,row,'Published UTC',scm_now_());
 scm_setField_(queue,row,'Publication Status',status);
 SpreadsheetApp.flush();
 scm_gbpLog_(p,status,'Google state: '+String(remote.state||'UNKNOWN'),name,url);
 scm_manualRefreshViews_();
 return {status,googleState:String(remote.state||''),name,url,message:live?'Google confirms the post is live.':rejected?'Google rejected the post. No retry was sent.':'Google accepted the post; check its status before attempting anything further.'};
}
function scm_webPublishGBP(id,expectedText,expectedImage,expectedArticle){
 scm_webGuard_();scm_bgAssertIdle_();
 const lock=LockService.getScriptLock();if(!lock.tryLock(1500))throw Error('Queue busy. Try later.');
 try{
  const q=scm_gbpRow_(id),{queue,row,p}=q,props=PropertiesService.getScriptProperties(),key=scm_gbpAttemptKey_(id);
  if(props.getProperty(key)||p['Platform Post ID']||!scm_manualCanRecord_(p))throw Error('Post already recorded, attempted or not eligible. Do not resend; check its status.');
  const text=String(p['Draft Text']||''),image=String(p['Prepared JPG URL']||''),article=String(p['Article URL']||'');
  if(text!==expectedText||image!==expectedImage||article!==expectedArticle)throw Error('Post changed. Reload and inspect it before publishing.');
  const reviews=scm_reviewRows_().rows.filter(r=>String(r.item['Social Post ID'])===String(id));
  if(reviews.length!==1||reviews[0].item.Status!=='APPLIED'||String(reviews[0].item['Suggested Draft']||'').trim()!==text.trim()||!scm_aiSafeText_(text,article))throw Error('Current wording must pass and match the applied quality review.');
  const parent=scm_gbpParent_(),body={languageCode:'en-GB',summary:text.trim(),topicType:'STANDARD',callToAction:{actionType:'LEARN_MORE',url:article},media:[{mediaFormat:'PHOTO',sourceUrl:image}]};
  // Verify the exact prepared image is accessible and really a JPEG before sending.
  const jpg=UrlFetchApp.fetch(image,{muteHttpExceptions:true,followRedirects:false});
  const bytes=jpg.getBlob().getBytes();
  if(jpg.getResponseCode()!==200||bytes.length<4||bytes.length>6000000||(bytes[0]&255)!==255||(bytes[1]&255)!==216||(bytes[2]&255)!==255)throw Error('Prepared image unavailable or invalid. No publication sent.');
  // Permanent attempt marker BEFORE network call: no blind retry even after timeout or interruption.
  props.setProperty(key,JSON.stringify({state:'SENDING',at:scm_now_()}));
  scm_setField_(queue,row,'Publication Status','PUBLISHING');scm_setField_(queue,row,'Last Error','');SpreadsheetApp.flush();
  scm_gbpLog_(p,'ATTEMPT','Owner clicked Publish; request about to be sent.');
  try{
   const result=scm_gbpRequest_('post',parent,body);
   if(result.code<200||result.code>=300)throw Error('Google HTTP '+result.code+': '+String(result.data?.error?.message||'No confirmed publication').slice(0,300));
   return scm_gbpApplyResult_(q,result.data);
  }catch(e){
   const message='Publication not confirmed: '+String(e.message||e).slice(0,350)+' Do not resend. Check Google Business Profile.';
   if(String(row.item['Publication Status'])!=='PUBLISHED'){
    scm_setField_(queue,row,'Publication Status','REVIEW REQUIRED');scm_setField_(queue,row,'Last Error',message);
   }
   SpreadsheetApp.flush();try{scm_gbpLog_(p,'REVIEW REQUIRED',message);scm_manualRefreshViews_();}catch(ignore){}
   return {status:'REVIEW REQUIRED',message};
  }
 }finally{lock.releaseLock();}
}
function scm_webCheckGBPPost(id){
 scm_webGuard_();scm_bgAssertIdle_();
 const lock=LockService.getScriptLock();if(!lock.tryLock(1500))throw Error('Queue busy.');
 try{
  const q=scm_gbpRow_(id),raw=PropertiesService.getScriptProperties().getProperty(scm_gbpAttemptKey_(id));
  if(!raw)throw Error('No API attempt recorded.');
  const attempt=JSON.parse(raw),name=String(attempt.name||''),parent=scm_gbpParent_();
  if(!name.startsWith(parent+'/')||!/^\d+$/.test(name.slice(parent.length+1)))throw Error('No confirmed Google reference. Inspect Business Profile manually. Do not resend.');
  if(q.p['Publication Status']==='PUBLISHED')return {status:'PUBLISHED',message:'Already recorded as live.'};
  const result=scm_gbpRequest_('get',name);
  if(result.code!==200)throw Error('Google status check HTTP '+result.code+'. No publication sent.');
  if(result.data.name!==name)throw Error('Unexpected Google post reference.');
  return scm_gbpApplyResult_(q,result.data);
 }finally{lock.releaseLock();}
}
function scm_webGBPConnection(){scm_webGuard_();scm_gbpParent_();return scm_checkGBPConnection();}
