/** Explicit LinkedIn token renewal. Never publishes or prints credentials. */
function scm_linkedinRenewToken_(force){
 const props=PropertiesService.getScriptProperties();
 const keys=['SCM_LINKEDIN_REFRESH_TOKEN','SCM_LINKEDIN_CLIENT_ID','SCM_LINKEDIN_CLIENT_SECRET'];
 const values=keys.map(k=>String(props.getProperty(k)||'').trim());
 if(values.some(v=>!v))throw Error('Missing LinkedIn renewal credentials: '+keys.filter((k,i)=>!values[i]).join(', '));
 const now=Date.now(),expiry=Number(props.getProperty('SCM_LINKEDIN_ACCESS_EXPIRES_MS')||0);
 if(!force&&props.getProperty('SCM_LINKEDIN_ACCESS_TOKEN')&&expiry>now+7*86400000)return {status:'CURRENT TOKEN VALID',accessExpiresUTC:new Date(expiry).toISOString()};
 let response;
 try{response=UrlFetchApp.fetch('https://www.linkedin.com/oauth/v2/accessToken',{
  method:'post',contentType:'application/x-www-form-urlencoded',payload:{
   grant_type:'refresh_token',refresh_token:values[0],client_id:values[1],client_secret:values[2]
  },muteHttpExceptions:true,followRedirects:false
 });}catch(e){throw Error('LinkedIn token renewal request failed; stored credentials were not changed.');}
 const http=response.getResponseCode();
 if(http!==200)return {status:'RENEWAL FAILED',http,reason:'LinkedIn rejected token renewal. Existing stored credentials unchanged. Review app authorization before retrying.'};
 let d;try{d=JSON.parse(response.getContentText());}catch(e){throw Error('Invalid token response. No credentials saved.');}
 const ttl=Number(d.expires_in);
 if(typeof d.access_token!=='string'||!d.access_token.trim()||!Number.isFinite(ttl)||ttl<=0||ttl>366*86400)throw Error('Incomplete renewal response. No credentials saved.');
 const updates={SCM_LINKEDIN_ACCESS_TOKEN:d.access_token,SCM_LINKEDIN_ACCESS_EXPIRES_MS:String(now+ttl*1000),SCM_LINKEDIN_LAST_REFRESH_UTC:new Date(now).toISOString()};
 if(typeof d.refresh_token==='string'&&d.refresh_token.trim())updates.SCM_LINKEDIN_REFRESH_TOKEN=d.refresh_token;
 const rt=Number(d.refresh_token_expires_in);
 if(Number.isFinite(rt)&&rt>0&&rt<=366*86400)updates.SCM_LINKEDIN_REFRESH_EXPIRES_MS=String(now+rt*1000);
 props.setProperties(updates,false);
 const re=Number(props.getProperty('SCM_LINKEDIN_REFRESH_EXPIRES_MS')||0);
 return {status:'TOKEN RENEWED',http,accessExpiresUTC:new Date(now+ttl*1000).toISOString(),refreshExpiresUTC:re>0?new Date(re).toISOString():'NOT PROVIDED',refreshTokenReturned:!!updates.SCM_LINKEDIN_REFRESH_TOKEN};
}
function scm_testLinkedInTokenRenewal(){
 scm_checkSetup();scm_bgAssertIdle_();
 const lock=LockService.getScriptLock();if(!lock.tryLock(1500))throw Error('Queue busy. Try later.');
 try{
  scm_bgAssertIdle_();
  const result=scm_linkedinRenewToken_(true);
  if(result.status==='TOKEN RENEWED'){
   const check=scm_linkedinConnectionCheck(),id=PropertiesService.getScriptProperties().getProperty('SCM_LINKEDIN_ORGANIZATION_ID');
   result.connectionVerified=check.organizations.some(o=>o.id===id&&o.roles.includes('ADMINISTRATOR')&&o.postsRead?.ok);
   result.connectionStatus=check.status;
  }
  console.log(JSON.stringify(result,null,2));return result;
 }finally{lock.releaseLock();}
}
