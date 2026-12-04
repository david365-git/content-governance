/** Pinterest OAuth, isolated from test credentials. No publication; optional explicit authentication trigger. */
const SCM_PIN_OAUTH_SCOPES=['user_accounts:read','boards:read','pins:read','pins:write'];
function scm_pinterestRedirect_(){return 'https://script.google.com/macros/d/'+ScriptApp.getScriptId()+'/usercallback';}
function scm_pinterestStartUrl_(){
 scm_webGuard_();
 const p=PropertiesService.getScriptProperties();
 if(p.getProperty('SCM_PINTEREST_APP_ID')!=='1646041'||!p.getProperty('SCM_PINTEREST_APP_SECRET'))throw Error('Pinterest app credentials missing.');
 const nonce=Utilities.getUuid(),owner=Session.getActiveUser().getEmail().toLowerCase();
 const state=ScriptApp.newStateToken().withMethod('scm_pinterestOAuthCallback').withArgument('scmNonce',nonce).withTimeout(1800).createToken();
 p.setProperty('SCM_PINTEREST_OAUTH_PENDING',JSON.stringify({nonce,owner,expires:Date.now()+1800000}));
 const params={response_type:'code',client_id:'1646041',redirect_uri:scm_pinterestRedirect_(),scope:SCM_PIN_OAUTH_SCOPES.join(','),state};
 const url='https://www.pinterest.com/oauth/?'+Object.keys(params).map(k=>encodeURIComponent(k)+'='+encodeURIComponent(params[k])).join('&');
 return url;
}
function scm_startPinterestOAuth(){
 const url=scm_pinterestStartUrl_();
 console.log('Open this private authorisation link in your Abbey Pinterest browser session. Do not share it:\n'+url);
 return {status:'AUTHORISATION REQUIRED'};
}
function scm_webPinterestAuthorize(){return {url:scm_pinterestStartUrl_()};
}
function scm_pinterestOAuthExchange_(payload){
 const p=PropertiesService.getScriptProperties(),id=p.getProperty('SCM_PINTEREST_APP_ID'),secret=p.getProperty('SCM_PINTEREST_APP_SECRET');
 if(id!=='1646041'||!secret)throw Error('Pinterest app credentials missing.');
 let r;try{r=UrlFetchApp.fetch('https://api.pinterest.com/v5/oauth/token',{method:'post',headers:{Authorization:'Basic '+Utilities.base64Encode(id+':'+secret)},contentType:'application/x-www-form-urlencoded',payload:Object.keys(payload).map(k=>encodeURIComponent(k)+'='+encodeURIComponent(payload[k])).join('&'),muteHttpExceptions:true,followRedirects:false});}catch(e){throw Error('Pinterest token exchange network failure.');}
 if(r.getResponseCode()!==200)throw Error('Pinterest token exchange HTTP '+r.getResponseCode()+'.');
 let d;try{d=JSON.parse(r.getContentText());}catch(e){throw Error('Invalid token response.');}
 if(!d.access_token||!d.refresh_token||!(Number(d.expires_in)>0))throw Error('Incomplete OAuth token response.');
 return d;
}
function scm_pinterestOAuthAccount_(token){
 let r;try{r=UrlFetchApp.fetch('https://api.pinterest.com/v5/user_account',{method:'get',headers:{Authorization:'Bearer '+token},muteHttpExceptions:true,followRedirects:false});}catch(e){throw Error('Pinterest account verification network failure.');}
 if(r.getResponseCode()!==200)throw Error('Pinterest account verification HTTP '+r.getResponseCode()+'.');
 let a;try{a=JSON.parse(r.getContentText());}catch(e){throw Error('Invalid account response.');}
 if(a.username!=='abbeyfloorcare1'||a.account_type!=='BUSINESS')throw Error('Unexpected Pinterest account. No credentials installed.');
 return a.username;
}
function scm_pinterestOAuthSave_(d){
 const scope=String(d.scope||''),scopes=scope.split(/[\s,]+/);
 if(scope&&!SCM_PIN_OAUTH_SCOPES.every(x=>scopes.includes(x)))throw Error('Required Pinterest permissions missing.');
 const p=PropertiesService.getScriptProperties();
 p.setProperty('SCM_PINTEREST_OAUTH_CREDENTIALS',JSON.stringify({accessToken:d.access_token,refreshToken:d.refresh_token,expires:Date.now()+Number(d.expires_in)*1000,refreshExpires:Number(d.refresh_token_expires_in)>0?Date.now()+Number(d.refresh_token_expires_in)*1000:null,scope,username:'abbeyfloorcare1'}));
}
function scm_pinterestOAuthCallback(e){
 const out=s=>HtmlService.createHtmlOutput(s);
 const lock=LockService.getScriptLock();if(!lock.tryLock(5000))return out('Connection busy. Start authorisation again.');
 try{
  scm_webGuard_();
  const p=PropertiesService.getScriptProperties(),pending=JSON.parse(p.getProperty('SCM_PINTEREST_OAUTH_PENDING')||'null'),q=e?.parameter||{};
  if(!pending||pending.expires<Date.now()||q.scmNonce!==pending.nonce||pending.owner!==Session.getActiveUser().getEmail().toLowerCase())return out('Invalid or expired authorisation session. Start again.');
  p.deleteProperty('SCM_PINTEREST_OAUTH_PENDING');
  if(q.error||!q.code)return out('Pinterest authorisation cancelled or denied. No credentials installed.');
  const d=scm_pinterestOAuthExchange_({grant_type:'authorization_code',code:q.code,redirect_uri:scm_pinterestRedirect_(),continuous_refresh:'true'});
  scm_pinterestOAuthAccount_(d.access_token);
  scm_pinterestOAuthSave_(d);
  return out('Pinterest OAuth connected to Abbey Floor Care. Close this tab and run the connection check. No Pins published.');
 }catch(err){console.log('Pinterest OAuth callback failed: '+String(err.message||'Unknown error').replace(/[^a-zA-Z0-9 ._-]/g,''));return out('Pinterest connection failed. Check Apps Script execution log. No Pins published.');}
 finally{lock.releaseLock();}
}
function scm_checkPinterestOAuth(){
 scm_webGuard_();
 const c=JSON.parse(PropertiesService.getScriptProperties().getProperty('SCM_PINTEREST_OAUTH_CREDENTIALS')||'null');
 if(!c)throw Error('OAuth not connected.');
 const username=scm_pinterestOAuthAccount_(c.accessToken);
 const result={status:'OAUTH CONNECTED',username,accessExpires:new Date(c.expires).toISOString(),refreshExpires:c.refreshExpires?new Date(c.refreshExpires).toISOString():null,scope:c.scope,publicationRequestsSent:0};
 console.log(JSON.stringify(result,null,2));return result;
}
function scm_renewPinterestOAuth(){
 scm_webGuard_();return scm_pinterestAuthMaintenance_(true);
}

/** Daily authentication maintenance only. Installed explicitly by the operator. */
const SCM_PINTEREST_MAINT_HANDLER='scm_dailyPinterestAuthentication';
const SCM_PINTEREST_MAINT_STATUS='SCM_PINTEREST_AUTH_MAINTENANCE';
const SCM_PINTEREST_MAINT_MARGIN=7*24*60*60*1000;
function scm_pinterestAuthMaintenance_(force){
 const lock=LockService.getScriptLock();
 if(!lock.tryLock(5000)){console.log('Pinterest authentication check deferred: script busy.');return {status:'DEFERRED — BUSY',publicationRequestsSent:0};}
 const p=PropertiesService.getScriptProperties();
 let renewed=false;
 try{
  let c=JSON.parse(p.getProperty('SCM_PINTEREST_OAUTH_CREDENTIALS')||'null');
  if(!c||c.username!=='abbeyfloorcare1'||!c.accessToken||!c.refreshToken||!Number.isFinite(Number(c.expires)))throw Error('Pinterest OAuth not connected.');
  const now=Date.now();
  if(c.refreshExpires&&Number(c.refreshExpires)<=now)throw Error('Pinterest refresh token expired. Authorise again.');
  if(force||Number(c.expires)-now<=SCM_PINTEREST_MAINT_MARGIN||(c.refreshExpires&&Number(c.refreshExpires)-now<=SCM_PINTEREST_MAINT_MARGIN)){
   const d=scm_pinterestOAuthExchange_({grant_type:'refresh_token',refresh_token:c.refreshToken,continuous_refresh:'true'});
   // A successful refresh may rotate the refresh token. Preserve it before any
   // further network requests so a transient verification failure cannot lose it.
   if(!d.scope)d.scope=c.scope;
   scm_pinterestOAuthSave_(d);
   c=JSON.parse(p.getProperty('SCM_PINTEREST_OAUTH_CREDENTIALS'));
   renewed=true;
  }
  const username=scm_pinterestOAuthAccount_(c.accessToken);
  const result={status:renewed?'TOKEN RENEWED':'CURRENT TOKEN VALID',username,checkedAt:new Date().toISOString(),accessExpires:new Date(c.expires).toISOString(),refreshExpires:c.refreshExpires?new Date(c.refreshExpires).toISOString():null,scope:c.scope,publicationRequestsSent:0};
  p.setProperty(SCM_PINTEREST_MAINT_STATUS,JSON.stringify(result));
  console.log(JSON.stringify(result,null,2));return result;
 }catch(e){
  // Keep credentials out of persisted errors and execution logs.
  const detail=String(e.message||'');
  const known=/^(Pinterest OAuth not connected\.|Pinterest refresh token expired\. Authorise again\.|Pinterest app credentials missing\.|Pinterest token exchange network failure\.|Pinterest token exchange HTTP \d+\.|Invalid token response\.|Incomplete OAuth token response\.|Pinterest account verification network failure\.|Pinterest account verification HTTP \d+\.|Invalid account response\.|Unexpected Pinterest account\. No credentials installed\.|Required Pinterest permissions missing\.)$/;
  const message=known.test(detail)?detail:'Pinterest authentication maintenance failed.';
  p.setProperty(SCM_PINTEREST_MAINT_STATUS,JSON.stringify({status:'AUTHENTICATION NEEDS ATTENTION',checkedAt:new Date().toISOString(),message,renewed,publicationRequestsSent:0}));
  throw Error(message);
 }finally{lock.releaseLock();}
}
function scm_dailyPinterestAuthentication(){
 // Installable time trigger executes as its creator; no active browser session
 // is required. It only accesses the previously verified account.
 return scm_pinterestAuthMaintenance_(false);
}
function scm_enablePinterestAutoRenewal(){
 scm_webGuard_();
 const result=scm_pinterestAuthMaintenance_(false);
 if(!['CURRENT TOKEN VALID','TOKEN RENEWED'].includes(result.status))throw Error('Authentication check not completed. Run again when idle.');
 const lock=LockService.getScriptLock();if(!lock.tryLock(5000))throw Error('Script busy.');
 try{
  const existing=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===SCM_PINTEREST_MAINT_HANDLER);
  if(!existing.length)ScriptApp.newTrigger(SCM_PINTEREST_MAINT_HANDLER).timeBased().everyDays(1).atHour(7).inTimezone('Europe/London').create();
  else existing.slice(1).forEach(t=>ScriptApp.deleteTrigger(t));
  const output={status:'AUTOMATIC RENEWAL ENABLED',dailyTriggers:ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===SCM_PINTEREST_MAINT_HANDLER).length,checkWindowUK:'07:00–08:00 approximately',renewalThresholdDays:7,lastCheck:result,publicationRequestsSent:0};
  console.log(JSON.stringify(output,null,2));return output;
 }finally{lock.releaseLock();}
}
function scm_disablePinterestAutoRenewal(){
 scm_webGuard_();
 const lock=LockService.getScriptLock();if(!lock.tryLock(5000))throw Error('Script busy.');
 try{
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===SCM_PINTEREST_MAINT_HANDLER).forEach(t=>ScriptApp.deleteTrigger(t));
  const result={status:'AUTOMATIC RENEWAL DISABLED',publicationRequestsSent:0};console.log(JSON.stringify(result));return result;
 }finally{lock.releaseLock();}
}
function scm_pinterestRenewalStatus(){
 scm_webGuard_();
 const p=PropertiesService.getScriptProperties();
 const result={automaticRenewalEnabled:ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()===SCM_PINTEREST_MAINT_HANDLER),lastCheck:JSON.parse(p.getProperty(SCM_PINTEREST_MAINT_STATUS)||'null'),publicationRequestsSent:0};
 console.log(JSON.stringify(result,null,2));return result;
}
