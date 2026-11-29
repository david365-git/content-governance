
/** One-time migration of exact Social Post ID references; no content reset or publishing. */
function scm_migrateSocialIdsMenu(){
  return scm_runMenuNotice_('Migrate social post IDs',scm_migrateSocialIds);
}
function scm_migrateSocialIds(){
  scm_checkSetup();
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw new Error('Another operation is running. Retry later.');
  try{
    const queue=scm_rows_(SCM.queue).rows;
    const images=new Map();
    for(const r of scm_rows_(SCM.images).rows){
      const k=String(r.item['Opportunity ID']||'').trim();
      if(!k)continue;
      if(images.has(k))throw new Error('Duplicate opportunity: '+k);
      images.set(k,r.item);
    }
    const map=new Map(), targets=new Set();
    for(const r of queue){
      const p=r.item,old=String(p['Social Post ID']||'').trim();
      if(!old){if(p['Article Post ID'])throw new Error('Missing Social Post ID on queue row '+r.number);continue;}
      if(['PUBLISHED','PUBLISHING'].includes(String(p['Publication Status'])) || p['Platform Post ID'] || p['Published UTC'])
        throw new Error('Published or publishing records exist; migration requires a separate audit.');
      const id=scm_socialPostId_(p.Platform,p['Article Post ID'],images.get(String(p['Opportunity ID'])));
      if(map.has(old)||targets.has(id))throw new Error('Duplicate social identity: '+old+' / '+id);
      map.set(old,id);targets.add(id);
    }
    const changes=[];
    for(const s of scm_book_().getSheets()){
      if(s.getLastRow()<2)continue;
      const headers=s.getRange(1,1,1,s.getLastColumn()).getValues()[0].map(String);
      headers.forEach((h,j)=>{
        if(h.trim()!=='Social Post ID')return;
        const range=s.getRange(2,j+1,s.getLastRow()-1,1), before=range.getValues(), formulas=range.getFormulas();
        before.forEach((row,i)=>{
          const old=String(row[0]||'').trim();
          if(!old)return;
          if(!map.has(old)&&!targets.has(old))throw new Error('Unknown Social Post ID '+old+' in '+s.getName()+' row '+(i+2));
          const next=map.get(old)||old;
          if(next!==old){
            if(formulas[i][0])throw new Error('Formula ID requires manual review in '+s.getName());
            changes.push({sheet:s,row:i+2,col:j+1,old:row[0],next});
          }
        });
      });
    }
    const written=[];
    try{
      for(const c of changes){
        const cell=c.sheet.getRange(c.row,c.col);
        if(String(cell.getValue())!==String(c.old))throw new Error('Sheet changed during migration; retry.');
        written.push(c);
        cell.setValue(c.next);
      }
      SpreadsheetApp.flush();
    }catch(e){
      const failures=[];
      for(const c of written.reverse())try{c.sheet.getRange(c.row,c.col).setValue(c.old);}catch(x){failures.push(c.sheet.getName()+':'+c.row);}
      SpreadsheetApp.flush();
      throw new Error(String(e.message||e)+(failures.length?' — rollback needs review: '+failures.join(', '):' — attempted changes restored.'));
    }
    return {posts:map.size,updatedReferences:changes.length,mapping:[...map].filter(([a,b])=>a!==b).map(([a,b])=>a+' → '+b),status:'No articles, drafts, images or schedules deleted; no posts published.'};
  }finally{lock.releaseLock();}
}
