/** Editable weekday calendar; no publishing triggers. */
function scm_publicationDays_(props){
 const raw=props&&props.SCM_PUBLICATION_DAYS_V9;
 if(!raw)return JSON.parse(JSON.stringify(SCM_MANUAL.days));
 const saved=JSON.parse(raw),out={};
 for(const k of Object.keys(SCM_MANUAL.days)){
  const d=saved[k];
  if(!Array.isArray(d)||!d.length||d.length>7||d.some(x=>!Number.isInteger(x)||x<0||x>6)||new Set(d).size!==d.length)throw Error('Invalid publication days for '+k);
  out[k]=d.slice().sort((a,b)=>a-b);
 }
 return out;
}
function scm_webPublicationDays(){
 scm_webGuard_();return scm_publicationDays_(PropertiesService.getScriptProperties().getProperties());
}
function scm_webSavePublicationDays(days){
 scm_webGuard_();scm_bgAssertIdle_();
 const lock=LockService.getScriptLock();if(!lock.tryLock(1500))throw Error('Queue busy.');
 try{
  scm_bgAssertIdle_();
  const clean=scm_publicationDays_({SCM_PUBLICATION_DAYS_V9:JSON.stringify(days)});
  PropertiesService.getScriptProperties().setProperty('SCM_PUBLICATION_DAYS_V9',JSON.stringify(clean));
  return {days:clean,message:'Publication days saved. Click Rebalance Publication Calendar to apply to existing unlocked dates. No posts published.'};
 }finally{lock.releaseLock();}
}
