/** Explicit image-only LinkedIn diagnostic. No Posts API writes. */
function scm_linkedinImageRequest_(path,method,body){
 const p=PropertiesService.getScriptProperties(),token=p.getProperty('SCM_LINKEDIN_ACCESS_TOKEN'),version=p.getProperty('SCM_LINKEDIN_API_VERSION')||'202608';
 if(!token||!/^\d{6}$/.test(version))throw Error('LinkedIn authentication or version missing.');
 if(!/^\/rest\/images(?:\?action=initializeUpload|\/urn%3Ali%3Aimage%3A[A-Za-z0-9_-]+)$/.test(path))throw Error('Unexpected image endpoint.');
 const opts={method,headers:{Authorization:'Bearer '+token,'LinkedIn-Version':version,'X-Restli-Protocol-Version':'2.0.0'},muteHttpExceptions:true,followRedirects:false};
 if(body){opts.contentType='application/json';opts.payload=JSON.stringify(body);}
 let res;try{res=UrlFetchApp.fetch('https://api.linkedin.com'+path,opts);}catch(e){throw Error('LinkedIn image request failed; no automatic retry.');}
 const http=res.getResponseCode();if(http!==200)throw Error('LinkedIn image API HTTP '+http+'; no automatic retry.');
 try{return JSON.parse(res.getContentText());}catch(e){throw Error('Unexpected LinkedIn image response.');}
}
function scm_linkedinImageStatus_(record){
 const d=scm_linkedinImageRequest_('/rest/images/'+encodeURIComponent(record.image),'get');
 if(d.id!==record.image||d.owner!=='urn:li:organization:5167969')throw Error('Image identity or owner mismatch.');
 return {postId:record.postId,image:record.image,status:String(d.status||'UNKNOWN'),publicPostCreated:false};
}
function scm_testLinkedInImageUpload(){
 scm_checkSetup();scm_bgAssertIdle_();
 const lock=LockService.getScriptLock();if(!lock.tryLock(1500))throw Error('Queue busy.');
 try{
  scm_bgAssertIdle_();
  const p=PropertiesService.getScriptProperties(),key='SCM_LINKEDIN_IMAGE_TEST';
  if(p.getProperty('SCM_LINKEDIN_ORGANIZATION_ID')!=='5167969')throw Error('Expected Abbey Floor Care organisation ID 5167969.');
  const renewal=scm_linkedinRenewToken_(false);
  if(!['CURRENT TOKEN VALID','TOKEN RENEWED'].includes(renewal.status))throw Error('LinkedIn authentication renewal failed.');
  const prior=p.getProperty(key);
  if(prior){
   const old=JSON.parse(prior);
   if(!old.image){console.log(JSON.stringify({status:'INITIALIZATION UNCERTAIN',postId:old.postId,publicPostCreated:false},null,2));return;}
   const status=scm_linkedinImageStatus_(old);console.log(JSON.stringify(status,null,2));return status;
  }
  const queue=scm_rows_(SCM.queue).rows.map(r=>r.item);
  const reviews=scm_reviewRows_().rows.map(r=>r.item);
  const candidates=queue.filter(x=>x.Platform==='LINKEDIN'&&!x['Platform Post ID']&&!x['Published UTC']&&['NOT SCHEDULED','SCHEDULED'].includes(String(x['Publication Status']))&&['DRAFT','APPROVED'].includes(String(x.Approval))&&/^https:\/\/www\.abbeyfloorcare\.co\.uk\/wp-content\/uploads\/abbey-social-temp\/social-[a-f0-9]{64}\.jpg$/.test(String(x['Prepared JPG URL']))&&reviews.filter(v=>String(v['Social Post ID'])===String(x['Social Post ID'])&&v.Status==='APPLIED'&&String(v['Suggested Draft']).trim()===String(x['Draft Text']).trim()).length===1);
  candidates.sort((a,b)=>(scm_validDate_(a['Scheduled Date'])||'9999').localeCompare(scm_validDate_(b['Scheduled Date'])||'9999')||String(a['Social Post ID']).localeCompare(String(b['Social Post ID'])));
  const x=candidates[0];if(!x)throw Error('No quality-checked outstanding LinkedIn post with a prepared JPG. Run Prepare Outstanding Articles first.');
  const url=String(x['Prepared JPG URL']),id=String(x['Social Post ID']);
  let photo;try{photo=UrlFetchApp.fetch(url,{muteHttpExceptions:true,followRedirects:false});}catch(e){throw Error('Prepared JPG could not be downloaded.');}
  const bytes=photo.getContent();
  if(photo.getResponseCode()!==200||bytes.length<4||bytes.length>10*1024*1024||(bytes[0]&255)!==255||(bytes[1]&255)!==216||(bytes[2]&255)!==255)throw Error('Prepared image is not an acceptable JPEG.');
  const record={postId:id,url,at:new Date().toISOString(),phase:'INITIALIZING'};
  p.setProperty(key,JSON.stringify(record));
  const init=scm_linkedinImageRequest_('/rest/images?action=initializeUpload','post',{initializeUploadRequest:{owner:'urn:li:organization:5167969'}}).value||{};
  if(!/^urn:li:image:[A-Za-z0-9_-]+$/.test(String(init.image||'')))throw Error('Missing valid image reference.');
  record.image=init.image;record.phase='INITIALIZED';p.setProperty(key,JSON.stringify(record));
  if(!/^https:\/\/www\.linkedin\.com\/dms-uploads\//.test(String(init.uploadUrl||'')))throw Error('Unexpected LinkedIn upload host/path; no upload attempted.');
  if(Number(init.uploadUrlExpiresAt)<=Date.now())throw Error('Upload URL expired.');
  let upload;try{upload=UrlFetchApp.fetch(init.uploadUrl,{method:'put',contentType:'application/octet-stream',payload:bytes,headers:{Authorization:'Bearer '+p.getProperty('SCM_LINKEDIN_ACCESS_TOKEN')},muteHttpExceptions:true,followRedirects:false});}catch(e){throw Error('Upload outcome uncertain; rerun diagnostic to check existing image status.');}
  const http=upload.getResponseCode();
  if(http<200||http>=300)throw Error('Image upload HTTP '+http+'; existing reference retained, no retry.');
  record.phase='UPLOADED';p.setProperty(key,JSON.stringify(record));
  const result=scm_linkedinImageStatus_(record);result.uploadHttp=http;result.bytes=bytes.length;console.log(JSON.stringify(result,null,2));return result;
 }finally{lock.releaseLock();}
}
