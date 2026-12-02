/** Manual social publishing: GBP, Facebook, X, Pinterest. Never sends a post to a platform. */
const SCM_MANUAL = Object.freeze({
  ready:'Ready to Publish', published:'Published Posts',
  destinations:{GBP:'https://business.google.com/',FACEBOOK:'https://www.facebook.com/',X:'https://x.com/home',PINTEREST:'https://www.pinterest.com/pin-creation-tool/',INSTAGRAM:'https://www.instagram.com/',LINKEDIN:'https://www.linkedin.com/feed/'},
  days:{GBP:[1,4],FACEBOOK:[2,5],X:[1,3,6],PINTEREST:[3,6],INSTAGRAM:[2,6],LINKEDIN:[2,4]},
  headers:['Scheduled Date','Platform','Article','Image','Social Post ID','Post Wording','Prepared JPG URL','Article URL','Login URL','Status','Article Post ID','Opportunity ID','Published UTC','Published Post URL','Pinterest Board','Pinterest Pin Title']
});
function scm_manualTab_(name) {
  const book=scm_book_();
  let sheet=book.getSheetByName(name);
  if(!sheet) {
    sheet=book.insertSheet(name,0);
    sheet.appendRow(SCM_MANUAL.headers);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,SCM_MANUAL.headers.length).setFontWeight('bold').setBackground('#e8f0e9');
    sheet.setColumnWidth(3,260);
    sheet.setColumnWidth(6,440);
    sheet.setColumnWidth(7,320);
  }
  const header=sheet.getRange(1,1,1,SCM_MANUAL.headers.length).getValues()[0].map(String);
  while(header.length && !header[header.length-1])header.pop();
  if(header.length>=14 && header.length<SCM_MANUAL.headers.length &&
     header.every((v,i)=>v===SCM_MANUAL.headers[i])) {
    sheet.getRange(1,1,1,SCM_MANUAL.headers.length).setValues([SCM_MANUAL.headers]);
    return sheet;
  }
  if(header.join('|')!==SCM_MANUAL.headers.join('|'))
    throw new Error('Unexpected headers in '+name+'. Existing data preserved.');
  return sheet;
}
function scm_manualText_(p,article,image) {
  const source=String(p['Article URL']||'').trim();
  const title=String(article?.Title||'stone restoration').trim();
  const caption=String(image?.['Distinct Post Angle']||image?.['Original Alt / Caption']||'').trim();
  const raw=String(p['Draft Text']||'').trim();
  const paragraphs=raw.split(/\n\s*\n/).filter(Boolean);
  const fact=paragraphs.find(x=>x.length>65&&!x.includes('https://')&&x.trim().toLowerCase()!==caption.toLowerCase())||'';
  if(String(p.Platform)==='X') {
    const base=[caption||title,fact].find(t=>t&&t.length<=240)||title;
    return (base.length<=240?base:'Read the full floor care project')+'\n'+source;
  }
  if(String(p.Platform)==='LINKEDIN')return [caption||title,'Read the documented project and its practical floor care considerations:',source].filter(Boolean).join('\n\n');
  if(String(p.Platform)==='INSTAGRAM')return [caption||title,fact,'Discover more stone floor care projects through the website link in our profile.'].filter(Boolean).join('\n\n');
  if(String(p.Platform)==='PINTEREST')return scm_pinterestCaption_(p,article,image);
  if(String(p.Platform)==='FACEBOOK')return [caption||title,fact,'See the full Abbey Floor Care project:',source].filter(Boolean).join('\n\n');
  return raw;
}
/** Create one Facebook, X and Pinterest draft for each GBP photo, without duplicating reruns. */
function scm_createFacebookAndXDrafts() {
  scm_checkSetup();
  scm_v8PlatformValidation_();
  const queue=scm_rows_(SCM.queue),existing=new Set(queue.rows.map(r=>String(r.item.Platform)+'|'+String(r.item['Opportunity ID'])));
  const articles=new Map(scm_rows_(SCM.articles).rows.map(r=>[String(r.item['Article Post ID']),r.item]));
  const images=new Map(scm_rows_(SCM.images).rows.map(r=>[String(r.item['Opportunity ID']),r.item]));
  scm_socialColumns_(queue.sheet,queue.keys,['Machine Draft Fingerprint']);
  const usedIds=new Set(queue.rows.map(r=>String(r.item['Social Post ID'])));
  let created=0;
  for(const row of queue.rows) {
    const p=row.item;
    if(String(p.Platform)!=='GBP')continue;
    for(const platform of ['FACEBOOK','X','PINTEREST','INSTAGRAM','LINKEDIN']) {
      const key=platform+'|'+String(p['Opportunity ID']);
      if(existing.has(key))continue;
      const socialId=scm_socialPostId_(platform,p['Article Post ID'],images.get(String(p['Opportunity ID'])));
      if(usedIds.has(socialId))throw new Error('Social Post ID already exists: '+socialId);
      usedIds.add(socialId);
      const newPost=Object.assign({},p,{
        'Social Post ID':socialId,
        'Platform':platform,'Draft Text':'','Prepared JPG URL':'',
        'Approval':'DRAFT','Scheduled Date':'','Scheduled Time (UK)':'10:00',
        'Publication Status':'NOT SCHEDULED','Platform Post ID':'',
        'Published UTC':'','Last Error':'','Revision':1,
        'Notes':'Automatically derived from the source article for manual publishing; not posted.'
      });
      newPost['Draft Text']=scm_manualText_(newPost,articles.get(String(p['Article Post ID'])),images.get(String(p['Opportunity ID'])));
      newPost['Machine Draft Fingerprint']=scm_socialFingerprint_(newPost['Draft Text']);
      newPost['Pinterest Pin Title']='';
      scm_append_(SCM.queue,newPost);
      existing.add(key);created++;
    }
  }
  return {created};
}
function scm_manualNextSlots_(platform,total) {
  const days=SCM_MANUAL.days[platform],results=[],now=new Date();
  const start=new Date(Date.UTC(now.getUTCFullYear(),now.getUTCMonth(),now.getUTCDate()+1,12));
  for(let i=0;i<500&&results.length<total;i++) {
    const date=new Date(start.getTime()+i*86400000);
    if(!days.includes(date.getUTCDay()))continue;
    results.push(Utilities.formatDate(date,'UTC','yyyy-MM-dd'));
  }
  if(results.length<total)throw new Error('Scheduling horizon exceeded for '+platform);
  return results;
}
function scm_manualReschedule_() {
  const queue=scm_rows_(SCM.queue);
  const imgs=new Map(scm_rows_(SCM.images).rows.map(r=>[String(r.item['Opportunity ID']),r.item]));
  let scheduled=0;
  for(const platform of ['GBP','FACEBOOK','X','PINTEREST','INSTAGRAM','LINKEDIN']) {
    const available=queue.rows.filter(r=>String(r.item.Platform)===platform &&
      !['PUBLISHED','PUBLISHING','GBP PENDING','REVIEW REQUIRED','PAUSED','REJECTED'].includes(String(r.item['Publication Status'])) &&
      !['PAUSED','REJECTED'].includes(String(r.item.Approval)));
    const occupied=new Set(queue.rows.filter(r=>String(r.item.Platform)===platform).map(r=>scm_validDate_(r.item['Scheduled Date'])).filter(Boolean));
    const groups=new Map();
    available.filter(r=>!scm_validDate_(r.item['Scheduled Date'])).forEach(r=>{
      const article=String(r.item['Article Post ID']);
      if(!groups.has(article))groups.set(article,[]);
      groups.get(article).push(r);
    });
    for(const group of groups.values())group.sort((a,b)=>{
      const ai=Number(imgs.get(String(a.item['Opportunity ID']))?.['Image Number']||0);
      const bi=Number(imgs.get(String(b.item['Opportunity ID']))?.['Image Number']||0);
      return ai-bi;
    });
    const order=[...groups.keys()].sort();
    // Rotate articles, preserving the order of photographs inside each article.
    const arranged=[];
    while(order.some(key=>groups.get(key).length)) {
      for(const key of order)if(groups.get(key).length)arranged.push(groups.get(key).shift());
    }
    const dates=scm_manualNextSlots_(platform,arranged.length+occupied.size).filter(d=>!occupied.has(d)).slice(0,arranged.length);
    arranged.forEach((row,i)=>{
      scm_setField_(queue,row,'Scheduled Date',dates[i]);
      scm_setField_(queue,row,'Scheduled Time (UK)','10:00');
      scm_setField_(queue,row,'Publication Status',String(row.item.Approval)==='APPROVED'?'SCHEDULED':'NOT SCHEDULED');
      scheduled++;
    });
  }
  return {scheduled};
}
function scm_manualRefreshViews_() {
  const readySheet=scm_manualTab_(SCM_MANUAL.ready),publishedSheet=scm_manualTab_(SCM_MANUAL.published);
  const articles=new Map(scm_rows_(SCM.articles).rows.map(r=>[String(r.item['Article Post ID']),r.item]));
  const images=new Map(scm_rows_(SCM.images).rows.map(r=>[String(r.item['Opportunity ID']),r.item]));
  const queue=scm_rows_(SCM.queue).rows;
  const make=r=>{
    const p=r.item,article=articles.get(String(p['Article Post ID'])),image=images.get(String(p['Opportunity ID']));
    return [scm_validDate_(p['Scheduled Date']),String(p.Platform||''),String(article?.Title||''),
      String(image?.['Original Alt / Caption']||''),String(p['Social Post ID']||''),
      String(p['Draft Text']||''),String(p['Prepared JPG URL']||''),String(p['Article URL']||''),
      SCM_MANUAL.destinations[String(p.Platform)]||'',(String(p['Prepared JPG URL']||'') ? String(p['Publication Status']||'SCHEDULED') : 'IMAGE PENDING'),
      String(p['Article Post ID']||''),String(p['Opportunity ID']||''),
      String(p['Published UTC']||''),String(p['Platform Post ID']||''),
      String(p.Platform)==='PINTEREST'?scm_pinterestBoardFor_(article,image):'',
      String(p.Platform)==='PINTEREST'?String(p['Pinterest Pin Title']||scm_pinterestTitle_(article,image)):''];
  };
  const ready=queue.filter(r=>!['PUBLISHED','PAUSED','REJECTED'].includes(String(r.item['Publication Status'])) &&
    !['REJECTED','PAUSED'].includes(String(r.item.Approval)) &&
    ['GBP','FACEBOOK','X','PINTEREST','INSTAGRAM','LINKEDIN'].includes(String(r.item.Platform)))
    .sort((a,b)=>scm_validDate_(a.item['Scheduled Date']).localeCompare(scm_validDate_(b.item['Scheduled Date']))).map(make);
  const published=queue.filter(r=>String(r.item['Publication Status'])==='PUBLISHED')
    .sort((a,b)=>String(b.item['Published UTC']||'').localeCompare(String(a.item['Published UTC']||''))).map(make);
  for(const [sheet,values] of [[readySheet,ready],[publishedSheet,published]]) {
    if(sheet.getLastRow()>1)sheet.getRange(2,1,sheet.getLastRow()-1,SCM_MANUAL.headers.length).clearContent();
    if(values.length)sheet.getRange(2,1,values.length,SCM_MANUAL.headers.length).setValues(values);
  }
  return {ready:ready.length,published:published.length};
}
/** Initial setup / repeated sync. Does not publish externally. */
function scm_manualEnablePlatforms_() {
  const sheet=scm_imageSettings_(); // Ensure settings tab exists.
  const table=scm_rows_('Image Settings');
  const col=table.keys.indexOf('Enabled')+1;
  if(col<1)throw new Error('Image Settings: Enabled column missing');
  for(const row of table.rows) {
    if(['FACEBOOK','X','PINTEREST','INSTAGRAM','LINKEDIN'].includes(String(row.item.Platform).toUpperCase()) &&
       String(row.item.Enabled).toUpperCase()!=='YES')
      table.sheet.getRange(row.number,col).setValue('YES');
  }
}
function scm_manualGetPost(postId) {
  const id=String(postId||'').trim();
  const matches=scm_rows_(SCM.queue).rows.filter(r=>String(r.item['Social Post ID']||'').trim()===id);
  if(!id || matches.length!==1)throw new Error('Post ID '+JSON.stringify(id)+' matched '+matches.length+' rows in Social Posts Queue; expected exactly one.');
  const row=matches[0];
  const p=row.item;
  return {id:postId,platform:String(p.Platform),text:String(p['Draft Text']||''),
    filename:scm_manualFilename_(p),canRecord:scm_manualCanRecord_(p),
    image:String(p['Prepared JPG URL']||''),article:String(p['Article URL']||''),
    status:String(p['Publication Status']),login:SCM_MANUAL.destinations[String(p.Platform)]||'',
    board:String(p.Platform)==='PINTEREST'?scm_pinterestBoardFor_(scm_pinterestArticle_(p),scm_pinterestImage_(p)):'',
    title:String(p.Platform)==='PINTEREST'?String(p['Pinterest Pin Title']||scm_pinterestTitle_(scm_pinterestArticle_(p),scm_pinterestImage_(p))):''};
}
function scm_openManualPublisher() {
  const book=SpreadsheetApp.getActiveSpreadsheet();
  if(!book || book.getId()!==SCM.id)throw new Error('Open the Social Content Manager spreadsheet first.');
  const selection=book.getSelection();
  const sheet=selection.getActiveSheet();
  if(!sheet || sheet.getName()!==SCM_MANUAL.ready)throw new Error('Select a post row on Ready to Publish first. Active worksheet: '+(sheet?sheet.getName():'none'));
  const cell=selection.getCurrentCell();
  if(!cell)throw new Error('Select a cell in the post row first.');
  const row=cell.getRow();
  if(row<2)throw new Error('Select a post row, not the heading.');
  const id=String(sheet.getRange(row,5).getValue()||'').trim();
  if(!id)throw new Error('No Social Post ID found in column E of row '+row+'. Select a populated post row.');
  const template=HtmlService.createTemplateFromFile('Manual_Publish_Sidebar');
  template.postId=id;
  SpreadsheetApp.getUi().showSidebar(template.evaluate().setTitle('Publish prepared post'));
}
function scm_buildManualPublishing() {
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))return {status:'BUSY'};
  try {
    scm_pinterestSetupBoards();
    scm_manualEnablePlatforms_();
    const created=scm_createFacebookAndXDrafts();
    const scheduled=scm_manualReschedule_();
    const images=scm_autoPrepareQueuedImages();
    const views=scm_manualRefreshViews_();
    return {status:'PREPARED — MANUAL PUBLICATION ONLY',created,scheduled,images,views};
  } finally {lock.releaseLock();}
}
function scm_manualMarkPublished(postId,postUrl) {
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1500))throw new Error('Publishing sheet is busy; please retry.');
  try {
    const queue=scm_rows_(SCM.queue);
    const matches=queue.rows.filter(r=>String(r.item['Social Post ID'])===String(postId));
    if(matches.length!==1)throw new Error('Post ID not uniquely found.');
    const row=matches[0],p=row.item;
    if(String(p['Publication Status'])==='PUBLISHED'){scm_manualRefreshViews_();return {status:'ALREADY PUBLISHED'};}
    if(!['GBP','FACEBOOK','X','PINTEREST','INSTAGRAM','LINKEDIN'].includes(String(p.Platform)))throw new Error('Invalid platform');
    if(!/^https:\/\/www\.abbeyfloorcare\.co\.uk\//.test(String(p['Article URL']||'')))throw new Error('Invalid article link');
    if(!scm_manualCanRecord_(p))throw new Error('Post is not eligible for manual publication recording. Check approval, status and image.');
    const url=String(postUrl||'').trim();
    if(url&&!scm_manualValidPublishedUrl_(p.Platform,url))throw new Error('Paste a valid published '+p.Platform+' post URL, not the article URL.');
    if(url&&queue.rows.some(r=>r!==row&&String(r.item['Publication Status'])==='PUBLISHED'&&String(r.item['Platform Post ID']||'')===url))throw new Error('This published URL is already recorded for another post.');
    const at=scm_now_();
    scm_setField_(queue,row,'Publication Status','PUBLISHED');
    scm_setField_(queue,row,'Published UTC',at);
    if(postUrl)scm_setField_(queue,row,'Platform Post ID',String(postUrl).slice(0,400));
    scm_append_(SCM.log,{'Event ID':scm_id_('EVT'),'Social Post ID':postId,
      'Article Post ID':p['Article Post ID'],'Image Opportunity ID':p['Opportunity ID'],
      'Platform':p.Platform,'Action':'MANUAL PUBLISH CONFIRMED','Attempt UTC':at,
      'Result':'PUBLISHED','Published URL':String(postUrl||''),
      'Details':'Operator confirmed publication; no API call was made.',
      'Request Fingerprint':postId+'|MANUAL|'+at});
    scm_manualRefreshViews_();
    return {status:'PUBLISHED',postId};
  } finally {lock.releaseLock();}
}

function scm_manualFilename_(p){
  const original=String(p['Original Image URL']||'').split(/[?#]/)[0].split('/').pop()||'floor-care';
  let name=original;try{name=decodeURIComponent(original);}catch(e){}
  name=name.replace(/\.[^.]+$/,'').toLowerCase().replace(/[^a-z0-9-]+/g,'-').replace(/^-+|-+$/g,'').slice(0,110)||'floor-care';
  const id=String(p['Article Post ID']||'').trim();
  return (/^\d+$/.test(id)?id+'-':'')+name+'-'+String(p.Platform||'social').toLowerCase()+'.jpg';
}
function scm_manualCanRecord_(p){
 return !(p.Platform==='GBP'&&PropertiesService.getScriptProperties().getProperty(scm_gbpAttemptKey_(p['Social Post ID'])))&&['DRAFT','APPROVED'].includes(String(p.Approval))&&
 ['NOT SCHEDULED','SCHEDULED'].includes(String(p['Publication Status']))&&
 /^https:\/\/www\.abbeyfloorcare\.co\.uk\/wp-content\/uploads\/abbey-social-temp\/social-[a-f0-9]{64}\.jpg$/i.test(String(p['Prepared JPG URL']||''));
}
function scm_manualValidPublishedUrl_(platform,url){
 const hosts={LINKEDIN:'(?:[a-z]{2,3}\\.)?linkedin\\.com',INSTAGRAM:'(?:www\\.)?instagram\\.com',PINTEREST:'(?:[a-z]{2}\\.)?pinterest\\.(?:com|co\\.uk)|pin\\.it',FACEBOOK:'(?:www\\.|m\\.|web\\.)?facebook\\.com|fb\\.watch',X:'(?:www\\.)?(?:x|twitter)\\.com',GBP:'(?:www\\.)?google\\.(?:com|co\\.uk)|maps\\.app\\.goo\\.gl|g\\.page|share\\.google|posts\\.gle'};
 if(platform==='LINKEDIN'&&!/^https:\/\/(?:[a-z]{2,3}\.)?linkedin\.com\/(?:posts\/[^\s]+|feed\/update\/urn(?::|%3A)li(?::|%3A)(?:activity|ugcPost|share)(?::|%3A)\d+[^\s]*)$/i.test(url))return false;
 return url.length<=400&&!!hosts[platform]&&new RegExp('^https://(?:'+hosts[platform]+')/[^\\s]+$','i').test(url);
}
/** Fetch only the selected prepared JPG on Abbey's own server; return bytes to sidebar for named local download. */
function scm_manualDownloadJpg(postId){
 const p=scm_manualGetPost(postId);
 if(!p.canRecord)throw new Error('Prepared image is unavailable for this post.');
 if(!/^https:\/\/www\.abbeyfloorcare\.co\.uk\/wp-content\/uploads\/abbey-social-temp\/social-[a-f0-9]{64}\.jpg$/i.test(p.image))throw new Error('Unexpected prepared JPG URL.');
 const response=UrlFetchApp.fetch(p.image,{followRedirects:false,muteHttpExceptions:true});
 if(response.getResponseCode()!==200)throw new Error('Prepared JPG download returned HTTP '+response.getResponseCode()+'.');
 const blob=response.getBlob(),bytes=blob.getBytes();
 if(bytes.length<4||bytes.length>6000000||(bytes[0]&255)!==255||(bytes[1]&255)!==216||(bytes[2]&255)!==255)throw new Error('Invalid or oversized JPEG response.');
 return {filename:p.filename,base64:Utilities.base64Encode(bytes)};
}
