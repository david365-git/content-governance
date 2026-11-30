/** Durable, owner-started background preparation. No publishing calls. */
const SCM_BG_KEY='SCM_BACKGROUND_JOB_V5';
const SCM_BG_STOP='SCM_BACKGROUND_STOP_V5';
const SCM_BG_HANDLER='scm_backgroundPreparationTick';
const SCM_BG_PHASES={
 full:[['Discover article images','discover'],['Select images and create GBP drafts','plan'],['Apply existing checked GBP drafts','gbpApply'],['Review GBP drafts','gbpReview'],['Apply checked GBP drafts','gbpApply'],['Build all five platforms','build'],['Review and apply other social drafts','socialReview'],['Prepare remaining images','images'],['Refresh publishing views','refresh']],
 recovery:[['Apply existing checked GBP drafts','gbpApply'],['Review GBP drafts','gbpReview'],['Apply checked GBP drafts','gbpApply'],['Review and apply other social drafts','socialReview'],['Prepare remaining images','images'],['Refresh publishing views','refresh']]
};
function scm_bgRead_(){
  const raw=PropertiesService.getScriptProperties().getProperty(SCM_BG_KEY);
  return raw?JSON.parse(raw):null;
}
function scm_bgWrite_(job){job.updated=scm_now_();PropertiesService.getScriptProperties().setProperty(SCM_BG_KEY,JSON.stringify(job));return job;}
function scm_bgActive_(job){return !!job&&['QUEUED','RUNNING'].includes(job.status);}
function scm_bgAssertIdle_(){if(scm_bgActive_(scm_bgRead_()))throw Error('Background preparation is running. Wait or stop it first.');}
function scm_bgDeleteTriggers_(){ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()===SCM_BG_HANDLER).forEach(t=>ScriptApp.deleteTrigger(t));}
function scm_bgFinish_(job,status,message){
  job.status=status;job.message=message;job.finished=scm_now_();scm_bgWrite_(job);
  scm_bgDeleteTriggers_();PropertiesService.getScriptProperties().deleteProperty(SCM_BG_STOP);
  try{scm_webLogStage_('BACKGROUND '+status,job.id+' · '+message);}catch(e){console.log('Could not append background completion log');}
  return job;
}
function scm_webBackgroundStart(mode){
  scm_webGuard_();
  if(!['full','recovery'].includes(mode))throw Error('Invalid mode');
  const lock=LockService.getUserLock();if(!lock.tryLock(1000))throw Error('Background processor is busy.');
  try{
    const existing=scm_bgRead_();if(scm_bgActive_(existing))return existing;
    scm_bgDeleteTriggers_();
    const props=PropertiesService.getScriptProperties();props.deleteProperty(SCM_BG_STOP);
    const job={id:scm_id_('PREP'),mode,status:'QUEUED',phase:0,batch:1,steps:0,total:SCM_BG_PHASES[mode].length,started:scm_now_(),message:'Queued for online processing'};
    // Create trigger before returning success. If scheduling fails, do not report queued.
    try{ScriptApp.newTrigger(SCM_BG_HANDLER).timeBased().everyMinutes(1).create();scm_bgWrite_(job);}
    catch(e){scm_bgDeleteTriggers_();job.status='ERROR';job.message='Unable to schedule background processing: '+String(e.message||e).slice(0,300);scm_bgWrite_(job);throw e;}
    return job;
  }finally{lock.releaseLock();}
}
function scm_webBackgroundStatus(){scm_webGuard_();return scm_bgRead_();}
function scm_webBackgroundStop(){
  scm_webGuard_();const job=scm_bgRead_();if(!scm_bgActive_(job))return job;
  PropertiesService.getScriptProperties().setProperty(SCM_BG_STOP,job.id);
  return Object.assign({},job,{message:'Stop requested; current stage may finish first.'});
}
/** Only invoked by the owner's installed trigger. Trailing underscore is not used because Apps Script needs a named trigger handler. */
function scm_backgroundPreparationTick(e){
  // An actual installed trigger event is required, so browser RPC cannot call the worker directly.
  if(!e||!e.triggerUid||!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()===SCM_BG_HANDLER&&String(t.getUniqueId())===String(e.triggerUid)))return;
  const lock=LockService.getUserLock();if(!lock.tryLock(100))return;
  let job;
  try{
    job=scm_bgRead_();
    if(!scm_bgActive_(job)){scm_bgDeleteTriggers_();return;}
    if(job.status==='RUNNING'){scm_bgFinish_(job,'ERROR','Previous stage was interrupted or timed out. Inspect processing history and start a new pass.');return;}
    if(PropertiesService.getScriptProperties().getProperty(SCM_BG_STOP)===job.id){scm_bgFinish_(job,'STOPPED','Stopped between stages. Completed work retained.');return;}
    if(job.steps>=100||Date.now()-Date.parse(job.started)>86400000){scm_bgFinish_(job,'LIMIT','Safety limit reached. Review outstanding work before starting another pass.');return;}
    scm_checkSetup();
    const phases=SCM_BG_PHASES[job.mode],entry=phases[job.phase];
    if(!entry){scm_bgFinish_(job,'COMPLETE','Preparation finished. Check outstanding exceptions. Nothing published.');return;}
    const [label,stage]=entry;
    job.status='RUNNING';job.message=label+' · batch '+job.batch;scm_bgWrite_(job);
    const r=scm_runPreparationStage_(stage);
    job.steps++;job.lastResult=scm_formatNoticeResult_(r).slice(0,2500);
    // Continue only while useful bounded work is progressing. Failed social reviews acquire a cooldown.
    // GBP batches also acquire a cooldown for failures. No paid retries are forced past those limits.
    const repeat=stage==='gbpReview'?Number(r.accepted||0)+Number(r.held||0)>0:
      stage==='socialReview'?Number(r.preview?.passed||0)+Number(r.preview?.held||0)>0:
      stage==='images'?Number(r.pending||0)>0&&Number(r.prepared||0)>0:false;
    if(repeat)job.batch++;else{job.phase++;job.batch=1;}
    if(PropertiesService.getScriptProperties().getProperty(SCM_BG_STOP)===job.id){scm_bgFinish_(job,'STOPPED','Stopped after current stage. Completed work retained.');return;}
    if(job.phase>=phases.length){scm_bgFinish_(job,'COMPLETE','Preparation finished. Check outstanding exceptions. Nothing published.');return;}
    job.status='QUEUED';job.message='Next: '+phases[job.phase][0]+' · batch '+job.batch;scm_bgWrite_(job);
  }catch(e){if(job&&scm_bgActive_(job))scm_bgFinish_(job,'ERROR',String(e.message||e).slice(0,400));}
  finally{lock.releaseLock();}
}
