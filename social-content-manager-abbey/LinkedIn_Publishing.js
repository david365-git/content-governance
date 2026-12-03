/** Owner-clicked LinkedIn publication and image preparation. No triggers. */
function scm_linkedinPrepareAsset_(id,url){
 const p=PropertiesService.getScriptProperties(),key='SCM_LINKEDIN_ASSET_'+id;
 if(p.getProperty('SCM_LINKEDIN_ORGANIZATION_ID')!=='5167969'||!/^https:\/\/www\.abbeyfloorcare\.co\.uk\/wp-content\/uploads\/abbey-social-temp\/social-[a-f0-9]{64}\.jpg$/.test(url))throw Error('Invalid image or organisation.');
 const prior=JSON.parse(p.getProperty(key)||'null');
 if(prior&&prior.url===url){
  if(!prior.image)throw Error('Earlier image initialization uncertain. No post sent; review image asset.');
  return prior;
 }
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

 return record;
}
function scm_webPublishLinkedIn(id,text,image,article){
 scm_webGuard_();scm_bgAssertIdle_();
 return scm_linkedinPublish_(String(id),{text,image,article},true,false);
}
function scm_webCheckLinkedInPost(id){
 scm_webGuard_();scm_bgAssertIdle_();
 return scm_linkedinPublish_(String(id),null,false,false);
}
function scm_webLinkedInConnection(){
 scm_webGuard_();
 const p=PropertiesService.getScriptProperties(),now=Date.now();
 const expiry=k=>{const n=Number(p.getProperty(k)||0);return n>0?new Date(n).toISOString():null;};
 const access=expiry('SCM_LINKEDIN_ACCESS_EXPIRES_MS'),refresh=expiry('SCM_LINKEDIN_REFRESH_EXPIRES_MS');
 const remaining=refresh?Math.ceil((Date.parse(refresh)-now)/86400000):null;
 return {connection:scm_linkedinConnectionCheck(),accessExpiresUTC:access,refreshExpiresUTC:refresh,refreshDaysRemaining:remaining,warning:remaining===null?'Refresh expiry unknown':remaining<=30?'Reauthorise LinkedIn before refresh token expiry.':'',automaticPublishing:false};
}
function scm_webRenewLinkedIn(){
 scm_webGuard_();scm_bgAssertIdle_();
 return scm_testLinkedInTokenRenewal();
}
