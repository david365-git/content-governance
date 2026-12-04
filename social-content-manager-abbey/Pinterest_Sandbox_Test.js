/** Explicit isolated sandbox test; never changes live queue or publication log. */
function scm_pinterestSandboxRequest_(method,path,body){
 const props=PropertiesService.getScriptProperties(),token=props.getProperty('SCM_PINTEREST_SANDBOX_TOKEN');
 if(!token||props.getProperty('SCM_PINTEREST_APP_ID')!=='1646041')throw Error('Sandbox credentials missing.');
 if(!((method==='post'&&['/boards','/pins'].includes(path))||(method==='get'&&/^\/(boards|pins)\/\d+$/.test(path))))throw Error('Unsupported sandbox request.');
 const opts={method,headers:{Authorization:'Bearer '+token,Accept:'application/json'},followRedirects:false,muteHttpExceptions:true};
 if(method==='post'){opts.contentType='application/json';opts.payload=JSON.stringify(body);}
 let res;try{res=UrlFetchApp.fetch('https://api-sandbox.pinterest.com/v5'+path,opts);}catch(e){throw Error('Sandbox network error; do not repeat an uncertain creation.');}
 const http=res.getResponseCode();let data={};try{data=JSON.parse(res.getContentText());}catch(e){}
 if(method==='get'?http!==200:![200,201].includes(http))throw Error('Sandbox '+method+' '+path+' HTTP '+http+'; inspect saved attempt before any retry.');
 return {http,data};
}
function scm_testPinterestSandbox(){
 scm_bgAssertIdle_();const lock=LockService.getScriptLock();if(!lock.tryLock(1500))throw Error('Queue busy.');
 try{
  scm_bgAssertIdle_();
  const props=PropertiesService.getScriptProperties(),key='SCM_PINTEREST_SANDBOX_TEST_V1';
  let state=JSON.parse(props.getProperty(key)||'null');
  const save=()=>props.setProperty(key,JSON.stringify(state));
  if(!state){
   const reviews=scm_reviewRows_().rows;
   const candidates=scm_rows_(SCM.queue).rows.map(r=>r.item).filter(p=>p.Platform==='PINTEREST'&&String(p['Article Post ID'])==='22055'&&scm_manualCanRecord_(p));
   let selected=null;
   for(const p of candidates){
    const id=String(p['Social Post ID']),text=String(p['Draft Text']||'').trim(),title=String(p['Pinterest Pin Title']||'').trim(),url=String(p['Article URL']||'').trim(),image=String(p['Prepared JPG URL']||'').trim();
    const rr=reviews.filter(r=>String(r.item['Social Post ID'])===id);
    if(rr.length!==1||rr[0].item.Status!=='APPLIED'||String(rr[0].item['Suggested Draft']||'').trim()!==text||String(rr[0].item['Suggested Pin Title']||'').trim()!==title)continue;
    const suffix='\n\n'+url,description=text.endsWith(suffix)?text.slice(0,-suffix.length).trim():text;
    if(!title||title.length>100||!description||description.length>500||!/^https:\/\/www\.abbeyfloorcare\.co\.uk\/[^\s]+$/.test(url)||!/^https:\/\/www\.abbeyfloorcare\.co\.uk\/wp-content\/uploads\/abbey-social-temp\/social-[a-f0-9]{64}\.jpg$/.test(image))continue;
    selected={postId:id,title,description,link:url,image};break;
   }
   if(!selected)throw Error('No eligible quality-reviewed Matlock Pinterest post found. No sandbox writes made.');
   state={phase:'BOARD_SENDING',source:selected,at:new Date().toISOString()};save();
   const board=scm_pinterestSandboxRequest_('post','/boards',{name:'SCM Sandbox Test Limestone',description:'Private integration test only',privacy:'SECRET'});
   if(!/^\d+$/.test(String(board.data.id||'')))throw Error('Sandbox board reference missing. Do not retry.');
   state.boardId=String(board.data.id);state.boardHttp=board.http;state.phase='BOARD_CREATED';save();
  }
  if(!state.boardId)throw Error('Uncertain sandbox board attempt; no duplicate will be created.');
  const board=scm_pinterestSandboxRequest_('get','/boards/'+state.boardId).data;
  if(String(board.id)!==state.boardId||board.privacy!=='SECRET'||board.owner?.username!=='abbeyfloorcare1')throw Error('Sandbox board identity, owner or privacy not verified.');
  if(state.phase==='BOARD_CREATED'){
   const p=state.source;state.phase='PIN_SENDING';save();
   const pin=scm_pinterestSandboxRequest_('post','/pins',{board_id:state.boardId,title:p.title,description:p.description,link:p.link,media_source:{source_type:'image_url',url:p.image}});
   if(!/^\d+$/.test(String(pin.data.id||'')))throw Error('Sandbox Pin reference missing. Do not retry.');
   state.pinId=String(pin.data.id);state.pinHttp=pin.http;state.phase='PIN_CREATED';save();
  }
  if(!state.pinId)throw Error('Uncertain sandbox Pin attempt; no duplicate will be created.');
  const response=scm_pinterestSandboxRequest_('get','/pins/'+state.pinId),pin=response.data,p=state.source;
  const checks={id:String(pin.id)===state.pinId,board:String(pin.board_id)===state.boardId,title:pin.title===p.title,description:pin.description===p.description,link:pin.link===p.link,imageReturned:!!pin.media};
  const ok=Object.values(checks).every(Boolean);
  if(ok){state.phase='VERIFIED';save();}
  const result={status:ok?'SANDBOX VERIFIED':'SANDBOX VERIFICATION PENDING',sourcePostId:p.postId,boardId:state.boardId,pinId:state.pinId,boardHttp:state.boardHttp,pinHttp:state.pinHttp,verificationHttp:response.http,checks,title:pin.title,link:pin.link,productionRequestsSent:0,liveQueueChanged:false};
  console.log(JSON.stringify(result,null,2));return result;
 }finally{lock.releaseLock();}
}
