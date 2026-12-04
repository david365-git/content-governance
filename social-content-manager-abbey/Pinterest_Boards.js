/** Pinterest board mapping and evidence-based manual Pin captions. Never publishes automatically. */
const SCM_PINTEREST_BOARDS = [
  [
    "Limestone Floor Cleaning & Restoration",
    "limestone",
    "443041750782285212"
  ],
  [
    "Travertine Floor Cleaning & Restoration",
    "travertine",
    "443041750782302808"
  ],
  [
    "Marble Floor Polishing & Restoration",
    "marble",
    "443041750782274114"
  ],
  [
    "Terrazzo Floor Restoration",
    "terrazzo",
    "443041750782270852"
  ],
  [
    "Victorian & Encaustic Tile Restoration",
    "victorian|encaustic|minton|edwardian",
    "443041750782664857"
  ],
  [
    "Quarry Tile & Terracotta Restoration",
    "quarry|terracotta",
    "443041750782664860"
  ],
  [
    "Slate Floor Cleaning & Restoration",
    "slate",
    "443041750782664863"
  ],
  [
    "Porcelain & Ceramic Tile Cleaning",
    "porcelain|ceramic",
    "443041750782664864"
  ],
  [
    "Tile Floor Cleaning & Restoraton",
    "general|tile",
    "443041750782273258"
  ],
  [
    "Stone Floor Care & Maintenance Tips",
    "care",
    "443041750782058278"
  ],
  [
    "Stone Restoration Videos",
    "restoration video",
    "443041750781907235"
  ],
  [
    "Stone Care Videos",
    "care video",
    "443041750782122063"
  ],
  [
    "Stone Care Tips",
    "",
    "443041750781891570"
  ]
];
const SCM_PINTEREST_GENERAL_BOARD='Tile Floor Cleaning & Restoraton';
function scm_pinterestSetupBoards() {
 const book=scm_book_();
 let sheet=book.getSheetByName('Pinterest Boards');
 if(!sheet) {
   sheet=book.insertSheet('Pinterest Boards');
   sheet.appendRow(['Board Name','Stone Type Keywords','Pinterest Board ID (optional)']);
   sheet.setFrozenRows(1);
   sheet.getRange(1,1,1,3).setFontWeight('bold').setBackground('#e8f0e9');
   sheet.setColumnWidth(1,340);
   sheet.setColumnWidth(2,280);
 }
 const actual=sheet.getRange(1,1,1,3).getValues()[0].map(String);
 if(actual.join('|')!=='Board Name|Stone Type Keywords|Pinterest Board ID (optional)')
   throw new Error('Unexpected Pinterest Boards headers. Existing data preserved.');
 const existing=new Set(sheet.getDataRange().getValues().slice(1).map(r=>scm_pinterestBoardNameKey_(r[0])));
 SCM_PINTEREST_BOARDS.forEach(row=>{if(!existing.has(scm_pinterestBoardNameKey_(row[0])))sheet.appendRow([row[0],row[1],row[2]]);});
 return {boards:sheet.getLastRow()-1};
}
function scm_pinterestArticle_(p) {
 const row=scm_rows_(SCM.articles).rows.find(r=>String(r.item['Article Post ID'])===String(p['Article Post ID']));
 return row?row.item:null;
}
function scm_pinterestImage_(p) {
 const row=scm_rows_(SCM.images).rows.find(r=>String(r.item['Opportunity ID'])===String(p['Opportunity ID']));
 return row?row.item:null;
}
function scm_pinterestStone_(article,image) {
 const fields=['Stone Type','Material','Stone','Stone / Tile Type','Primary Stone Type'];
 for(const field of fields) {
   const value=String(article?.[field]||'').trim();
   if(value)return value.toLowerCase();
 }
 const title=String(article?.Title||'');
 const img=String(image?.['Original Alt / Caption']||'');
 return (title+' '+img).toLowerCase();
}
function scm_pinterestBoardFor_(article,image) {
 const source=scm_pinterestStone_(article,image);
 const sheet=scm_book_().getSheetByName('Pinterest Boards');
 const rows=sheet?sheet.getDataRange().getValues().slice(1):SCM_PINTEREST_BOARDS.map(r=>[r[0],r[1]]);
 for(const row of rows) {
   const board=String(row[0]||'').trim();
   if(!board || scm_pinterestBoardNameKey_(board)===scm_pinterestBoardNameKey_(SCM_PINTEREST_GENERAL_BOARD) ||
     /stone (restoration videos|care videos|floor care)/i.test(board))continue;
   const keywords=String(row[1]||'').toLowerCase().split('|').map(x=>x.trim()).filter(Boolean);
   if(keywords.some(word=>new RegExp('\\b'+word.replace(/[.*+?^${}()|[\]\\]/g,'\\$&')+'\\b','i').test(source)))return board;
 }
 return SCM_PINTEREST_GENERAL_BOARD;
}
function scm_pinterestCaption_(p,article,image) {
 const title=String(article?.Title||'Stone and tile floor restoration').trim();
 const angle=String(image?.['Distinct Post Angle']||image?.['Original Alt / Caption']||'').replace(/<[^>]*>/g,' ').replace(/\s+/g,' ').trim();
 const detail=angle&&angle.toLowerCase()!==title.toLowerCase()?angle:title;
 const url=String(p['Article URL']||'').trim();
 return [detail.slice(0,220),'See the full Abbey Floor Care article and project photographs:',url].join('\n\n');
}

function scm_pinterestTitle_(article,image) {
 const angle=String(image?.['Distinct Post Angle']||image?.['Original Alt / Caption']||'').replace(/<[^>]*>/g,' ').replace(/\s+/g,' ').trim();
 const title=angle||String(article?.Title||'Stone floor restoration');
 return title.slice(0,100);
}

function scm_pinterestBoardNameKey_(name){
 return String(name||'').trim().toLowerCase().replace(/\brestoraton\b/g,'restoration');
}
function scm_pinterestOAuthBoards_(){
 const c=JSON.parse(PropertiesService.getScriptProperties().getProperty('SCM_PINTEREST_OAUTH_CREDENTIALS')||'null');
 if(!c||c.username!=='abbeyfloorcare1'||!c.accessToken||Number(c.expires)<=Date.now())throw Error('Pinterest OAuth missing or expired.');
 scm_pinterestOAuthAccount_(c.accessToken);
 const boards=[],seen=new Set();let bookmark='';
 for(let page=0;page<20;page++){
  const url='https://api.pinterest.com/v5/boards?page_size=100'+(bookmark?'&bookmark='+encodeURIComponent(bookmark):'');
  let r;try{r=UrlFetchApp.fetch(url,{method:'get',headers:{Authorization:'Bearer '+c.accessToken},muteHttpExceptions:true,followRedirects:false});}catch(e){throw Error('Pinterest board inventory network error.');}
  if(r.getResponseCode()!==200)throw Error('Pinterest boards HTTP '+r.getResponseCode()+'.');
  const d=JSON.parse(r.getContentText());if(!Array.isArray(d.items))throw Error('Invalid Pinterest board inventory.');
  boards.push(...d.items);
  bookmark=String(d.bookmark||'');if(!bookmark)return boards;
  if(seen.has(bookmark))throw Error('Repeated board pagination.');seen.add(bookmark);
 }
 throw Error('Pinterest board inventory incomplete.');
}
function scm_syncPinterestBoardIds(){
 scm_webGuard_();scm_bgAssertIdle_();
 const lock=LockService.getScriptLock();if(!lock.tryLock(5000))throw Error('Queue busy.');
 try{
  scm_bgAssertIdle_();
  const boards=scm_pinterestOAuthBoards_();
  const book=scm_book_(),sheet=book.getSheetByName('Pinterest Boards');
  if(!sheet)throw Error('Pinterest Boards worksheet missing.');
  const rows=sheet.getDataRange().getDisplayValues();
  if(rows[0].slice(0,3).join('|')!=='Board Name|Stone Type Keywords|Pinterest Board ID (optional)')throw Error('Unexpected Pinterest Boards headers.');
  const expected=new Map(SCM_PINTEREST_BOARDS.map(x=>[scm_pinterestBoardNameKey_(x[0]),x]));
  const found=new Set(),changes=[],unmapped=[];
  for(let i=1;i<rows.length;i++){
   const row=rows[i],key=scm_pinterestBoardNameKey_(row[0]);
   if(!key)continue;
   if(!expected.has(key)){unmapped.push(row[0]);continue;}
   if(found.has(key))throw Error('Duplicate board mapping: '+row[0]+'. No changes made.');
   found.add(key);
   const x=expected.get(key),live=boards.filter(b=>String(b.id)===x[2]);
   if(live.length!==1||live[0].owner?.username!=='abbeyfloorcare1'||live[0].privacy!=='PUBLIC')throw Error('Board identity or public visibility not verified: '+x[0]);
   if(row[2]&&row[2]!==x[2])throw Error('Conflicting existing board ID: '+row[0]+'. No changes made.');
   changes.push({row:i+1,name:String(live[0].name),id:x[2],keywords:row[1]||x[1]});
  }
  for(const [key,x] of expected){
   if(found.has(key))continue;
   const live=boards.filter(b=>String(b.id)===x[2]);
   if(live.length!==1||live[0].owner?.username!=='abbeyfloorcare1'||live[0].privacy!=='PUBLIC')throw Error('Board identity or public visibility not verified: '+x[0]);
   changes.push({row:0,name:String(live[0].name),id:x[2],keywords:x[1]});
  }
  // Write IDs as strings, never numbers (Pinterest IDs exceed safe integer precision).
  for(const x of changes){
   const row=x.row||sheet.getLastRow()+1;
   sheet.getRange(row,3).setNumberFormat('@');
   if(x.row){sheet.getRange(row,1).setValue(x.name);sheet.getRange(row,3).setValue(x.id);}
   else sheet.getRange(row,1,1,3).setValues([[x.name,x.keywords,x.id]]);
  }
  SpreadsheetApp.flush();
  const result={status:'BOARD IDS SYNCHRONISED',account:'abbeyfloorcare1',boardsVerified:changes.length,unmappedRows:unmapped,boards:changes.map(x=>({name:x.name,id:x.id})),publicationRequestsSent:0,queueChanged:false};
  console.log(JSON.stringify(result,null,2));return result;
 }finally{lock.releaseLock();}
}
function scm_pinterestBoardIdFor_(article,image){
 const name=scm_pinterestBoardFor_(article,image),sheet=scm_book_().getSheetByName('Pinterest Boards');
 if(!sheet)throw Error('Pinterest board mapping missing.');
 const rows=sheet.getDataRange().getDisplayValues().slice(1).filter(r=>scm_pinterestBoardNameKey_(r[0])===scm_pinterestBoardNameKey_(name));
 if(rows.length!==1||!/^\d+$/.test(rows[0][2]))throw Error('Verified Pinterest board ID missing: '+name);
 return {name:rows[0][0],id:rows[0][2]};
}
