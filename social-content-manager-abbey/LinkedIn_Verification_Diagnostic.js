/** Read-only diagnosis for the accepted Matlock LinkedIn publication. */
function scm_diagnoseLinkedInPublication(){
 scm_checkSetup();scm_bgAssertIdle_();
 const lock=LockService.getScriptLock();if(!lock.tryLock(1500))throw Error('Queue busy.');
 try{
  const id='LI-22055-01',props=PropertiesService.getScriptProperties();
  const attempt=JSON.parse(props.getProperty(scm_linkedinAttemptKey_(id))||'null');
  if(!attempt||!/^urn:li:(share|ugcPost):\d+$/.test(String(attempt.ref||'')))throw Error('No confirmed LinkedIn reference; inspect the company page manually.');
  const rows=scm_rows_(SCM.queue).rows.filter(r=>String(r.item['Social Post ID'])===id);
  if(rows.length!==1||rows[0].item.Platform!=='LINKEDIN')throw Error('Unique LinkedIn queue row required.');
  const p=rows[0].item,local=String(p['Draft Text']||'').trim();
  const remote=scm_linkedinPostRequest_('get',attempt.ref),d=remote.data;
  const text=typeof d.commentary==='string'?d.commentary.trim():null;
  const norm=x=>String(x).replace(/\r\n?/g,'\n').normalize('NFC').replace(/\s+/gu,' ').trim();
  const result={postId:id,queueStatus:String(p['Publication Status']),createHttp:attempt.createHttp,verificationHttp:remote.http,reference:attempt.ref,url:'https://www.linkedin.com/feed/update/'+attempt.ref+'/',checks:{
   referenceMatches:d.id===attempt.ref,authorMatches:d.author==='urn:li:organization:5167969',imageMatches:d.content?.media?.id===attempt.image,lifecycleState:String(d.lifecycleState||'UNKNOWN'),commentaryReturned:text!==null,localMatchesAttempt:scm_socialFingerprint_(local)===attempt.textFingerprint,remoteMatchesAttempt:text!==null&&scm_socialFingerprint_(text)===attempt.textFingerprint,normalizedTextMatches:text!==null&&norm(local)===norm(text)},expectedImage:attempt.image,returnedImage:String(d.content?.media?.id||''),returnedAuthor:String(d.author||''),returnedReference:String(d.id||''),localLength:local.length,remoteLength:text===null?null:text.length,localCommentary:local,remoteCommentary:text,publicationRequestsSent:0};
  console.log(JSON.stringify(result,null,2));return result;
 }finally{lock.releaseLock();}
}
