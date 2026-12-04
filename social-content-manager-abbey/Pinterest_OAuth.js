/** Pinterest OAuth, isolated from test credentials. No publication or triggers. */
const SCM_PIN_OAUTH_SCOPES=['user_accounts:read','boards:read','pins:read','pins:write'];
function scm_pinterestRedirect_(){return 'https://script.google.com/macros/d/'+ScriptApp.getScriptId()+'/usercallback';}
function scm_startPinterestOAuth(){
 scm_webGuard_();
 const p=PropertiesService.getScriptProperties();
 if(p.getProperty('SCM_PINTEREST_APP_ID')!=='1646041'||!p.getProperty('SCM_PINTEREST_APP_SECRET'))throw Error('Pinterest app credentials missing.');
 const nonce=Utilities.getUuid(),owner=Session.getActiveUser().getEmail().toLowerCase();
 const state=ScriptApp.newStateToken().withMethod('scm_pinterestOAuthCallback').withArgument('scmNonce',nonce).withTimeout(1800).createToken();
 p.setProperty('SCM_PINTEREST_OAUTH_PENDING',JSON.stringify({nonce,owner,expires:Date.now()+1800000}));
 const params={response_type:'code',client_id:'1646041',redirect_uri:scm_pinterestRedirect_(),scope:SCM_PIN_OAUTH_SCOPES.join(','),state};
 const url='https://www.pinterest.com/oauth/?'+Object.keys(params).map(k=>encodeURIComponent(k)+'='+encodeURIComponent(params[k])).join('&');
 console.log('Open this private authorisation link in your Abbey Pinterest browser session. Do not share it:\n'+url);
 return {status:'AUTHORISATION REQUIRED'};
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
 scm_webGuard_();
 const lock=LockService.getScriptLock();if(!lock.tryLock(5000))throw Error('Connection busy.');
 try{
  const c=JSON.parse(PropertiesService.getScriptProperties().getProperty('SCM_PINTEREST_OAUTH_CREDENTIALS')||'null');
  if(!c)throw Error('OAuth not connected.');
  const d=scm_pinterestOAuthExchange_({grant_type:'refresh_token',refresh_token:c.refreshToken,continuous_refresh:'true'});
  scm_pinterestOAuthSave_(d);
  return scm_checkPinterestOAuth();
 }finally{lock.releaseLock();}
}
