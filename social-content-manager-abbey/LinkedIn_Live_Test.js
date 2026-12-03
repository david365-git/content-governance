/** Explicit one-post live test. Re-running only verifies the existing attempt. */
function scm_linkedinAttemptKey_(id){return 'SCM_LINKEDIN_ATTEMPT_'+id;}
function scm_linkedinPostRequest_(method,urn,body){
 const p=PropertiesService.getScriptProperties(),token=p.getProperty('SCM_LINKEDIN_ACCESS_TOKEN'),version=p.getProperty('SCM_LINKEDIN_API_VERSION')||'202608';
 if(p.getProperty('SCM_LINKEDIN_ORGANIZATION_ID')!=='5167969'||!token||!/^\d{6}$/.test(version))throw Error('LinkedIn configuration invalid.');
 if(method==='get'&&!/^urn:li:(share|ugcPost):\d+$/.test(urn))throw Error('Invalid LinkedIn post reference.');
 if(method!=='get'&&method!=='post')throw Error('Unsupported operation.');
 const opts={method,headers:{Authorization:'Bearer '+token,'LinkedIn-Version':version,'X-Restli-Protocol-Version':'2.0.0'},muteHttpExceptions:true,followRedirects:false};
 if(method==='post'){opts.contentType='application/json';opts.payload=JSON.stringify(body);}
 let res;try{res=UrlFetchApp.fetch('https://api.linkedin.com/rest/posts'+(method==='get'?'/'+encodeURIComponent(urn):''),opts);}catch(e){throw Error('LinkedIn network request failed. Do not resend a publication attempt.');}
 const headers=res.getAllHeaders();let ref='';
 for(const k of Object.keys(headers))if(k.toLowerCase()==='x-restli-id')ref=String(headers[k]);
 let data={};try{data=JSON.parse(res.getContentText());}catch(e){}
 return {http:res.getResponseCode(),ref,data};
}
function scm_linkedinTestLog_(p,status,detail,ref,url){
 scm_append_(SCM.log,{'Event ID':scm_id_('EVT'),'Social Post ID':p['Social Post ID'],'Article Post ID':p['Article Post ID'],'Image Opportunity ID':p['Opportunity ID'],'Platform':'LINKEDIN','Action':'LINKEDIN API PUBLICATION','Attempt UTC':scm_now_(),'Result':status,'Platform Post ID':ref||'','Published URL':url||'','Details':detail,'Request Fingerprint':p['Social Post ID']+'|LINKEDIN API'});
}
function scm_testLinkedInLivePublication(){return scm_linkedinPublish_('LI-22838-01',null,true,true);}
function scm_linkedinPublish_(id,expected,allowSend,test){
 scm_checkSetup();scm_bgAssertIdle_();
 const lock=LockService.getScriptLock();if(!lock.tryLock(1500))throw Error('Queue busy.');
 try{
  scm_bgAssertIdle_();
  if(!/^LI-\d+-\d+$/.test(String(id)))throw Error('Invalid LinkedIn post ID.');
  const props=PropertiesService.getScriptProperties(),key=scm_linkedinAttemptKey_(id);
  if(props.getProperty('SCM_LINKEDIN_ORGANIZATION_ID')!=='5167969')throw Error('Unexpected organisation.');
  const queue=scm_rows_(SCM.queue),rows=queue.rows.filter(r=>String(r.item['Social Post ID'])===id);
  if(rows.length!==1||rows[0].item.Platform!=='LINKEDIN')throw Error('Unique test post required.');
  const row=rows[0],p=row.item,put=(k,v)=>scm_setField_(queue,row,k,v);
  const output=x=>{if(test)console.log(JSON.stringify(x,null,2));return x;};
  let attempt=JSON.parse(props.getProperty(key)||'null');
  if(p['Publication Status']==='PUBLISHED')return output({status:'ALREADY PUBLISHED',postId:id,url:String(p['Platform Post ID']||'')});
  if(attempt&&!attempt.ref)return output({status:'REVIEW REQUIRED',postId:id,message:'Previous attempt lacks a confirmed reference. Inspect LinkedIn manually. No second POST sent.'});
  const renewal=scm_linkedinRenewToken_(false);
  if(!['CURRENT TOKEN VALID','TOKEN RENEWED'].includes(renewal.status))throw Error('Authentication renewal failed.');
  if(!attempt){
   if(!allowSend)throw Error('No publication attempt exists. Nothing sent.');
   if(expected&&(String(p['Draft Text']||'')!==expected.text||String(p['Prepared JPG URL']||'')!==expected.image||String(p['Article URL']||'')!==expected.article))throw Error('Post changed. Reload before publishing.');
   if(!scm_manualCanRecord_(p)||p['Platform Post ID']||p['Published UTC'])throw Error('Test post not eligible.');
   const text=String(p['Draft Text']||'').trim(),url=String(p['Article URL']||''),image=String(p['Prepared JPG URL']||'');
   const reviews=scm_reviewRows_().rows.filter(r=>String(r.item['Social Post ID'])===id);
   const suffix='\n\n'+url;
   if(reviews.length!==1||reviews[0].item.Status!=='APPLIED'||String(reviews[0].item['Suggested Draft']||'').trim()!==text||!text.endsWith(suffix)||!scm_socialValid_('LINKEDIN',text.slice(0,-suffix.length),'',url))throw Error('Current wording must match the quality review and LinkedIn validation.');
   const asset=test?JSON.parse(props.getProperty('SCM_LINKEDIN_IMAGE_TEST')||'null'):scm_linkedinPrepareAsset_(id,image);
   if(!asset||asset.postId!==id||asset.url!==image)throw Error('Image identity mismatch. Nothing published.');
   const imageStatus=scm_linkedinImageStatus_(asset).status;
   if(imageStatus!=='AVAILABLE')return output({postId:id,status:'IMAGE NOT READY',message:'LinkedIn image status: '+imageStatus+'. No post created. If processing, click Publish again later to check the existing image.'});
   const body={author:'urn:li:organization:5167969',commentary:text,visibility:'PUBLIC',distribution:{feedDistribution:'MAIN_FEED',targetEntities:[],thirdPartyDistributionChannels:[]},content:{media:{id:asset.image}},lifecycleState:'PUBLISHED',isReshareDisabledByAuthor:false};
   attempt={state:'SENDING',at:scm_now_(),image:asset.image,textFingerprint:scm_socialFingerprint_(text)};
   props.setProperty(key,JSON.stringify(attempt));
   put('Publication Status','PUBLISHING');put('Last Error','');SpreadsheetApp.flush();
   scm_linkedinTestLog_(p,'ATTEMPT','Explicit operator-requested publication.');
   try{
    const response=scm_linkedinPostRequest_('post','',body);
    if(response.http!==201||!/^urn:li:(share|ugcPost):\d+$/.test(response.ref))throw Error('LinkedIn creation not confirmed: HTTP '+response.http);
    attempt.ref=response.ref;attempt.state='ACCEPTED';attempt.createHttp=response.http;
    props.setProperty(key,JSON.stringify(attempt));
   }catch(e){
    const message=String(e.message||e)+' Do not resend; inspect LinkedIn.';
    put('Publication Status','REVIEW REQUIRED');put('Last Error',message);SpreadsheetApp.flush();
    scm_linkedinTestLog_(p,'REVIEW REQUIRED',message);scm_manualRefreshViews_();
    return output({postId:id,status:'REVIEW REQUIRED',message});
   }
  }
  const remote=scm_linkedinPostRequest_('get',attempt.ref);
  const d=remote.data;
  const identityOK=remote.http===200&&d.id===attempt.ref&&d.author==='urn:li:organization:5167969'&&d.content?.media?.id===attempt.image&&d.lifecycleState==='PUBLISHED';
  const commentary=identityOK?scm_linkedinVerifyCommentary_(attempt,p,d.commentary):{ok:false,mode:'IDENTITY OR LIFECYCLE NOT VERIFIED'};
  if(!identityOK||!commentary.ok){
   put('Publication Status','PUBLISHING');put('Last Error','LinkedIn verification pending: '+commentary.mode+'. Do not resend.');SpreadsheetApp.flush();
   return output({postId:id,status:'PUBLISHING',ref:attempt.ref,verificationHttp:remote.http,lifecycleState:String(d.lifecycleState||'UNKNOWN'),message:'LinkedIn verification pending: '+commentary.mode+'. Use Check LinkedIn publication status. Do not resend.'});
  }
  const url='https://www.linkedin.com/feed/update/'+attempt.ref+'/';
  if(queue.rows.some(r=>r!==row&&String(r.item['Platform Post ID'])===url))throw Error('Publication already recorded on another row.');
  attempt.state='VERIFIED';attempt.commentaryVerification=commentary.mode;props.setProperty(key,JSON.stringify(attempt));
  put('Platform Post ID',url);put('Published UTC',Number(d.publishedAt)>0?new Date(Number(d.publishedAt)).toISOString():scm_now_());put('Last Error','');put('Publication Status','PUBLISHED');SpreadsheetApp.flush();
  scm_linkedinTestLog_(p,'PUBLISHED','LinkedIn GET verified author, image and published lifecycle. Commentary: '+commentary.mode,attempt.ref,url);
  scm_manualRefreshViews_();scm_syncPublishingSchedule();
  return output({postId:id,status:'PUBLISHED',createHttp:attempt.createHttp,verificationHttp:remote.http,ref:attempt.ref,url,commentaryVerification:commentary.mode,message:'LinkedIn confirms the company-page post is published.'+(commentary.destinationVerified===false?' LinkedIn shortened the article link; its destination could not be independently verified. Check the article link on LinkedIn.':'')});
 }finally{lock.releaseLock();}
}

/** Accept only exact copy or LinkedIn's terminal short-link substitution.
 * Independently resolve the short link without credentials, following only lnkd.in redirects.
 * Never fetch the destination article; compare its URL to the original submitted URL.
 */
function scm_linkedinShortDestinationMatches_(shortUrl,expected){
 const validShort=u=>/^https:\/\/lnkd\.in\/[A-Za-z0-9_-]+$/.test(u);
 const canonical=u=>String(u).replace(/\/$/,'');
 let next=shortUrl;
 for(let hop=0;hop<4;hop++){
  if(!validShort(next))return false;
  let response;try{response=UrlFetchApp.fetch(next,{method:'get',followRedirects:false,muteHttpExceptions:true});}catch(e){return false;}
  if(![301,302,303,307,308].includes(response.getResponseCode()))return false;
  const headers=response.getAllHeaders(),key=Object.keys(headers).find(k=>k.toLowerCase()==='location');
  if(!key||Array.isArray(headers[key]))return false;
  next=String(headers[key]);
  if(canonical(next)===canonical(expected))return true;
 }
 return false;
}
function scm_linkedinVerifyCommentary_(attempt,p,returned){
 if(typeof returned!=='string')return {ok:false,mode:'MISSING COMMENTARY'};
 const remote=returned.trim();
 if(scm_socialFingerprint_(remote)===attempt.textFingerprint)return {ok:true,mode:'EXACT'};
 const local=String(p['Draft Text']||'').trim(),url=String(p['Article URL']||'');
 if(scm_socialFingerprint_(local)!==attempt.textFingerprint||!/^https:\/\/www\.abbeyfloorcare\.co\.uk\/[^\s?#]+$/.test(url)||!local.endsWith('\n\n'+url))return {ok:false,mode:'LOCAL COPY CHANGED'};
 const prefix=local.slice(0,-url.length);
 if(!remote.startsWith(prefix))return {ok:false,mode:'BODY DIFFERS'};
 const shortUrl=remote.slice(prefix.length);
 if(!/^https:\/\/lnkd\.in\/[A-Za-z0-9_-]+$/.test(shortUrl))return {ok:false,mode:'UNEXPECTED LINK'};
 // This is an authenticated GET of the exact post returned by the create request.
 // If LinkedIn serves an interstitial rather than a redirect, record publication
 // identity as verified but explicitly distinguish the unverified destination.
 const resolved=scm_linkedinShortDestinationMatches_(shortUrl,url);
 return {ok:true,mode:resolved?'SHORT LINK DESTINATION VERIFIED':'LINKEDIN SHORT LINK — DESTINATION NOT INDEPENDENTLY VERIFIED',shortUrl,destinationVerified:resolved};
}

function scm_reconcileMatlockLinkedIn(){return scm_linkedinPublish_('LI-22055-01',null,false,true);}
