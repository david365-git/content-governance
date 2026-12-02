/** Add to Content Engine project (NOT the Social Manager Apps Script project).
 * Explicitly sends the selected posts-sheet row to Social Content Manager.
 * Uses direct spreadsheet access; no public webhook or API key required.
 */
function ce_sendActiveArticleToSocialManager() {
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const source=book.getActiveSheet();
  if(!source || source.getName()!=='posts')throw new Error('Select an article row in the posts worksheet first.');
  const cell=book.getSelection().getCurrentCell();
  if(!cell)throw new Error('Select a cell in the article row first.');
  const selected=cell.getRow();
  if(selected<2)throw new Error('Select an article row first.');
  return ce_sendArticleRowToSocialManager_(source,selected);
}

/** Shared transfer, with optional verified live WordPress content. */
function ce_sendArticleRowToSocialManager_(source,selected,live) {
  const headings=source.getRange(1,1,1,source.getLastColumn()).getValues()[0]
    .map(h=>String(h).trim().toLowerCase());
  const row=source.getRange(selected,1,1,source.getLastColumn()).getValues()[0];
  const byName=(...candidates)=>{
    for(const name of candidates){const index=headings.indexOf(name.toLowerCase());if(index>=0&&row[index]!==''&&row[index]!=null)return row[index];}
    return '';
  };
  const postId=String(byName('Post ID')||row[3]||'').trim();
  const html=live?String(live.content.raw):String(byName('New HTML','Finished HTML')||row[97]||'');
  if(live&&String(live.id)!==postId)throw Error('WordPress Post ID mismatch; nothing sent.');
  if(!/^\d+$/.test(postId)||!html.trim())throw new Error('Post ID or New HTML missing; nothing sent.');
  const target=SpreadsheetApp.openById('1XQbRXDfesWPEKY_EmD8YXj0M5CVtgP-C5OH2bAx3ucE');
  const s=target.getSheetByName('Article Library');
  if(!s)throw new Error('Social Manager Article Library sheet missing.');
  const headers=s.getRange(1,1,1,s.getLastColumn()).getValues()[0].map(String);
  const vals=s.getRange(1,1,s.getLastRow(),1).getValues();
  let found=0;
  for(let i=1;i<vals.length;i++)if(String(vals[i][0]).trim()===postId){if(found)throw new Error('Duplicate Article Post ID in Article Library: '+postId);found=i+1;}
  const payload={
    'Article Post ID':postId,'Title':live?String(live.title.raw):String(byName('Title','Post Title')||row[1]||''),
    'Article Type':String(byName('Article Type')||row[7]||''),
    'Stone Type':String(byName('Stone Type')||row[6]||''),
    'Locality':String(byName('Locality')||row[114]||''),
    'Parent Area':String(byName('Parent Area')||row[115]||''),
    'Article URL':live?String(live.link):String(byName('Article URL','Post URL','Permalink','URL')||''),
    'Finished HTML':html,
    'Source Version':live?'WordPress published '+String(live.modified||''):'posts row '+selected,
    'Received UTC':new Date().toISOString(),
    'Status':'RECEIVED'
  };
  if(!/^https:\/\/www\.abbeyfloorcare\.co\.uk\//i.test(payload['Article URL']))throw new Error('Article URL missing or invalid; nothing sent.');
  if(!payload.Title.trim())throw new Error('Article title missing; nothing sent.');
  if(html.length>50000)throw new Error('Finished HTML exceeds the Google Sheets cell limit; nothing sent.');
  const required=Object.keys(payload);
  if(required.some(h=>headers.filter(x=>x===h).length!==1)||headers[0]!=='Article Post ID')throw Error('Unexpected Social Manager Article Library headings; nothing sent.');
  if(found){
    const existing=s.getRange(found,1,1,headers.length).getValues()[0];
    if(live&&['Title','Article Type','Stone Type','Locality','Parent Area','Article URL','Finished HTML','Source Version'].every(h=>String(existing[headers.indexOf(h)])===String(payload[h])))return {postId:postId,action:'UNCHANGED'};
    if(s.getRange(found,1,1,headers.length).getFormulas()[0].some((formula,i)=>formula&&Object.prototype.hasOwnProperty.call(payload,headers[i])))throw Error('Target article fields contain formulas; nothing sent.');
    headers.forEach((h,i)=>{if(Object.prototype.hasOwnProperty.call(payload,h))s.getRange(found,i+1).setValue(payload[h]);});
  }else{s.appendRow(headers.map(h=>payload[h]===undefined?'':payload[h]));}
  return {postId:postId,action:found?'UPDATED':'CREATED'};
}

function ce_sendActiveArticleToSocialManagerMenu() {
  const lock=LockService.getScriptLock();
  let message,title='Social Content Manager';
  if(!lock.tryLock(1500)){message='Another Content Engine operation is running. Please retry.';}
  else {
    try {
      const result=ce_sendActiveArticleToSocialManager();
      message='Post '+result.postId+' '+(result.action==='CREATED'?'added to':'updated in')+' Social Content Manager Article Library.\nArticle HTML and image references transferred.\nNo social posts published.';
    } catch(e) {title+=' — Error';message=String(e.message||e);}
    finally {lock.releaseLock();}
  }
  const escaped=message.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
  const html=HtmlService.createHtmlOutput('<textarea readonly style="width:100%;height:130px;box-sizing:border-box" id="msg">'+escaped+'</textarea><div style="margin-top:12px"><button onclick="document.getElementById(\'msg\').select();try{document.execCommand(\'copy\')}catch(e){}">Copy message</button> <button onclick="google.script.host.close()">OK</button></div>').setWidth(500).setHeight(200);
  SpreadsheetApp.getUi().showModalDialog(html,title);
}
