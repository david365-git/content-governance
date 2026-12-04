/** Web demonstration only. There is deliberately no production Pin creation endpoint. */
function scm_pinDemoKey_(id){return 'SCM_PINTEREST_WEB_SANDBOX_'+id;}
function scm_pinDemoBoards_(){
 const sheet=scm_book_().getSheetByName('Pinterest Boards');
 if(!sheet)throw Error('Pinterest Boards worksheet missing.');
 const rows=sheet.getDataRange().getDisplayValues().slice(1);
 return SCM_PINTEREST_BOARDS.map(x=>{
  const matches=rows.filter(row=>row[2]===x[2]);
  if(matches.length!==1)throw Error('Synchronise Pinterest board IDs first.');
  return {id:x[2],name:matches[0][0]};
 });
}
function scm_pinDemoState_(id){
 const props=PropertiesService.getScriptProperties();
 const prior=JSON.parse(props.getProperty('SCM_PINTEREST_SANDBOX_TEST_V1')||'null');
 const saved=JSON.parse(props.getProperty(scm_pinDemoKey_(id))||'null');
 return saved||(prior?.source?.postId===id?prior:null);
}
function scm_pinDemoDetails_(id){
 const rows=scm_rows_(SCM.queue).rows.filter(r=>String(r.item['Social Post ID'])===String(id));
 if(rows.length!==1||rows[0].item.Platform!=='PINTEREST')throw Error('Unique Pinterest post required.');
 const p=rows[0].item,boards=scm_pinDemoBoards_(),state=scm_pinDemoState_(id);
 let suggested=null;try{suggested=scm_pinterestBoardIdFor_(scm_pinterestArticle_(p),scm_pinterestImage_(p));}catch(e){}
 return {boards,suggestedBoardId:suggested?.id||'',attempt:state?{phase:state.phase,pinId:state.pinId||'',intendedBoardId:state.intendedBoardId||''}:null};
}
function scm_webPinterestDemoDetails(id){scm_webGuard_();return scm_pinDemoDetails_(String(id));}
function scm_webPinterestAuthentication(){
 scm_webGuard_();
 const status=scm_pinterestRenewalStatus(),c=JSON.parse(PropertiesService.getScriptProperties().getProperty('SCM_PINTEREST_OAUTH_CREDENTIALS')||'null');
 return {mode:'SANDBOX ONLY — public publishing remains manual',connected:!!c&&c.expires>Date.now(),account:c?.username||'',accessExpires:c?.expires?new Date(c.expires).toISOString():null,refreshExpires:c?.refreshExpires?new Date(c.refreshExpires).toISOString():null,automaticRenewalEnabled:status.automaticRenewalEnabled,lastCheck:status.lastCheck,publicationRequestsSent:0};
}
function scm_webPinterestRenew(){scm_webGuard_();return scm_renewPinterestOAuth();}
function scm_webPinterestSandbox(id,expected,boardId,allowSend){
 scm_webGuard_();scm_bgAssertIdle_();
 id=String(id);
 if(!/^PIN-\d+-\d+$/.test(id))throw Error('Invalid Pinterest post ID.');
 const lock=LockService.getScriptLock();if(!lock.tryLock(5000))throw Error('Queue busy.');
 try{
  scm_bgAssertIdle_();
  const props=PropertiesService.getScriptProperties(),key=scm_pinDemoKey_(id),seed=JSON.parse(props.getProperty('SCM_PINTEREST_SANDBOX_TEST_V1')||'null');
  if(!seed||seed.phase!=='VERIFIED'||!/^\d+$/.test(String(seed.boardId||'')))throw Error('Verified sandbox test board required.');
  let state=scm_pinDemoState_(id);
  if(state&&!state.pinId)throw Error('Uncertain sandbox attempt. Do not resend.');
  const board=scm_pinterestSandboxRequest_('get','/boards/'+seed.boardId).data;
  if(String(board.id)!==seed.boardId||board.privacy!=='SECRET'||board.owner?.username!=='abbeyfloorcare1')throw Error('Sandbox board ownership or privacy not verified.');
  if(!state){
   if(allowSend!==true)throw Error('No sandbox attempt exists.');
   const rows=scm_rows_(SCM.queue).rows.filter(r=>String(r.item['Social Post ID'])===id);
   if(rows.length!==1||rows[0].item.Platform!=='PINTEREST')throw Error('Unique Pinterest post required.');
   const p=rows[0].item, text=String(p['Draft Text']||'').trim(),title=String(p['Pinterest Pin Title']||'').trim(),link=String(p['Article URL']||'').trim(),image=String(p['Prepared JPG URL']||'').trim();
   if(!scm_manualCanRecord_(p)||!expected||expected.text!==String(p['Draft Text']||'')||expected.title!==title||expected.image!==image||expected.link!==link)throw Error('Post changed or not eligible. Reload.');
   const reviews=scm_reviewRows_().rows.filter(r=>String(r.item['Social Post ID'])===id);
   if(reviews.length!==1||reviews[0].item.Status!=='APPLIED'||String(reviews[0].item['Suggested Draft']||'').trim()!==text||String(reviews[0].item['Suggested Pin Title']||'').trim()!==title)throw Error('Quality review must match current wording and title.');
   const suffix='\n\n'+link,description=text.endsWith(suffix)?text.slice(0,-suffix.length).trim():text;
   if(!title||title.length>100||!description||description.length>500||!/^https:\/\/www\.abbeyfloorcare\.co\.uk\/[^\s]+$/.test(link)||!/^https:\/\/www\.abbeyfloorcare\.co\.uk\/wp-content\/uploads\/abbey-social-temp\/social-[a-f0-9]{64}\.jpg$/.test(image))throw Error('Invalid Pin payload.');
   const dest=scm_pinDemoBoards_().find(b=>b.id===String(boardId));
   if(!dest)throw Error('Select a verified destination board.');
   state={phase:'PIN_SENDING',boardId:seed.boardId,intendedBoardId:dest.id,source:{postId:id,title,description,link,image},at:new Date().toISOString()};
   props.setProperty(key,JSON.stringify(state));
   const pin=scm_pinterestSandboxRequest_('post','/pins',{board_id:seed.boardId,title,description,link,media_source:{source_type:'image_url',url:image}});
   if(!/^\d+$/.test(String(pin.data.id||'')))throw Error('Sandbox reference missing. Do not retry.');
   state.pinId=String(pin.data.id);state.pinHttp=pin.http;state.phase='PIN_CREATED';props.setProperty(key,JSON.stringify(state));
  }
  if(state.boardId!==seed.boardId)throw Error('Unexpected sandbox board.');
  const pin=scm_pinterestSandboxRequest_('get','/pins/'+state.pinId).data,p=state.source;
  const checks={id:String(pin.id)===state.pinId,board:String(pin.board_id)===seed.boardId,title:pin.title===p.title,description:pin.description===p.description,link:pin.link===p.link,imageReturned:!!pin.media};
  const ok=Object.values(checks).every(Boolean);
  if(ok){state.phase='VERIFIED';props.setProperty(key,JSON.stringify(state));}
  return {status:ok?'SANDBOX VERIFIED':'SANDBOX VERIFICATION PENDING',pinId:state.pinId,url:'https://www.pinterest.com/pin/'+state.pinId+'/',checks,productionRequestsSent:0,liveQueueChanged:false};
 }finally{lock.releaseLock();}
}
