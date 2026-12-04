/** Production Limited token: read-only account and board inventory. */
function scm_pinterestRead_(path,bookmark){
 const p=PropertiesService.getScriptProperties(),token=String(p.getProperty('SCM_PINTEREST_ACCESS_TOKEN')||'').trim();
 if(p.getProperty('SCM_PINTEREST_APP_ID')!=='1646041'||!token)throw Error('Pinterest app ID or access token missing or incorrect.');
 if(!['/user_account','/boards'].includes(path))throw Error('Unsupported Pinterest read endpoint.');
 const url='https://api.pinterest.com/v5'+path+(path==='/boards'?'?page_size=100'+(bookmark?'&bookmark='+encodeURIComponent(bookmark):''):'');
 let res;try{res=UrlFetchApp.fetch(url,{method:'get',headers:{Authorization:'Bearer '+token,Accept:'application/json'},followRedirects:false,muteHttpExceptions:true});}catch(e){throw Error('Pinterest network request failed.');}
 const http=res.getResponseCode();
 if(http!==200)throw Error('Pinterest '+path+' HTTP '+http+'. '+({401:'Check token validity.',403:'Check token permissions.',429:'Rate limit reached.'}[http]||'Read request unsuccessful.'));
 let data;try{data=JSON.parse(res.getContentText());}catch(e){throw Error('Invalid Pinterest response.');}
 return data;
}
function scm_testPinterestConnection(){
 const account=scm_pinterestRead_('/user_account');
 const boards=[],ids=new Set(),seen=new Set();let bookmark='',pages=0;
 do{
  const page=scm_pinterestRead_('/boards',bookmark);pages++;
  if(!Array.isArray(page.items))throw Error('Pinterest board list missing.');
  for(const board of page.items){
   if(!/^\d+$/.test(String(board.id||'')))throw Error('Invalid board identifier.');
   const id=String(board.id);if(ids.has(id))continue;ids.add(id);
   boards.push({id,name:String(board.name||''),privacy:String(board.privacy||'UNKNOWN'),owner:String(board.owner?.username||''),pinCount:board.pin_count??null});
  }
  bookmark=String(page.bookmark||'');
  if(bookmark&&seen.has(bookmark))throw Error('Pinterest pagination repeated.');
  if(bookmark)seen.add(bookmark);
 }while(bookmark&&pages<20);
 boards.sort((a,b)=>a.name.localeCompare(b.name));
 const result={status:bookmark?'PARTIAL INVENTORY':'CONNECTED',environment:'PRODUCTION READ ONLY',username:String(account.username||''),accountType:String(account.account_type||''),accountBoardCount:account.board_count??null,boardsRetrieved:boards.length,pages,boards,publicationRequestsSent:0};
 console.log(JSON.stringify(result,null,2));return result;
}
