/** LinkedIn read-only diagnostic. No publishing, token renewal, or credential logging. */
function scm_linkedinRead_(path){
 const props=PropertiesService.getScriptProperties();
 const token=String(props.getProperty('SCM_LINKEDIN_ACCESS_TOKEN')||'').trim();
 if(!token)throw Error('Missing SCM_LINKEDIN_ACCESS_TOKEN in Script Properties.');
 if(!/^\/rest\/(?:organizationAcls\?|organizations\/\d+\?|posts\?)/.test(path))throw Error('Unsupported LinkedIn diagnostic endpoint.');
 const version=props.getProperty('SCM_LINKEDIN_API_VERSION')||'202608';
 if(!/^\d{6}$/.test(version))throw Error('Invalid LinkedIn API version.');
 let response;
 try{response=UrlFetchApp.fetch('https://api.linkedin.com'+path,{method:'get',headers:{Authorization:'Bearer '+token,'LinkedIn-Version':version,'X-Restli-Protocol-Version':'2.0.0'},muteHttpExceptions:true,followRedirects:false});}
 catch(e){throw Error('LinkedIn connection request failed; check network and Apps Script permissions.');}
 const status=response.getResponseCode();
 if(status!==200)return {ok:false,http:status,reason:status===401?'Access token rejected or expired':status===403?'Permission or API product access denied':status===429?'Rate limited; do not repeatedly retry':'Request not accepted; check API endpoint/version'};
 try{return {ok:true,http:status,data:JSON.parse(response.getContentText())};}catch(e){return {ok:false,http:status,reason:'Unexpected response format'};}
}
function scm_linkedinConnectionCheck(){
 const props=PropertiesService.getScriptProperties();
 const result={mode:'READ ONLY',apiVersion:props.getProperty('SCM_LINKEDIN_API_VERSION')||'202608',credentials:{accessToken:!!props.getProperty('SCM_LINKEDIN_ACCESS_TOKEN'),refreshToken:!!props.getProperty('SCM_LINKEDIN_REFRESH_TOKEN'),clientId:!!props.getProperty('SCM_LINKEDIN_CLIENT_ID'),clientSecret:!!props.getProperty('SCM_LINKEDIN_CLIENT_SECRET')},organizations:[],publishing:'NOT TESTED'};
 if(!result.credentials.accessToken){result.status='MISSING ACCESS TOKEN';return result;}
 const roles=scm_linkedinRead_('/rest/organizationAcls?q=roleAssignee&state=APPROVED&count=100&start=0');
 if(!roles.ok){result.status='ORGANIZATION CHECK FAILED';result.http=roles.http;result.reason=roles.reason;return result;}
 const groups=new Map();
 for(const row of roles.data.elements||[]){
  const urn=String(row.organization||row.organizationalTarget||'');
  if(!/^urn:li:organization:\d+$/.test(urn)||row.state!=='APPROVED')continue;
  if(!groups.has(urn))groups.set(urn,new Set());
  groups.get(urn).add(String(row.role||'UNKNOWN'));
 }
 result.moreOrganizations=!!(roles.data.paging?.links||[]).find(x=>x.rel==='next');
 for(const [urn,roles] of groups){
  const id=urn.split(':').pop();
  const org=scm_linkedinRead_('/rest/organizations/'+id+'?fields=id,localizedName,vanityName');
  const name=org.ok?String(org.data.localizedName||''):'';
  const item={id,name,roles:[...roles],lookupHttp:org.http};
  if(!org.ok)item.lookupReason=org.reason;
  if(name.trim().toLowerCase()==='abbey floor care'){
   const posts=scm_linkedinRead_('/rest/posts?q=author&author='+encodeURIComponent(urn)+'&count=1&sortBy=LAST_MODIFIED');
   item.postsRead={http:posts.http,ok:posts.ok};
   if(posts.ok)item.postsRead.returned=(posts.data.elements||[]).length;else item.postsRead.reason=posts.reason;
  }
  result.organizations.push(item);
 }
 result.status=result.organizations.some(x=>x.postsRead?.ok)?'ABBEY FLOOR CARE READ ACCESS VERIFIED':'REVIEW ORGANIZATION RESULTS';
 return result;
}
function scm_testLinkedInConnection(){
 const result=scm_linkedinConnectionCheck();
 console.log(JSON.stringify(result,null,2));
 return result;
}
