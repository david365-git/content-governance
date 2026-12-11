/**
 * Google Love persistent batch scheduler.
 * Runs one CI / Sol / W5 / W5C stage per time-driven trigger invocation.
 * The sidebar is monitoring only; switching tabs cannot pause the queue.
 * An interrupted or uncertain paid request is NEVER replayed automatically.
 */
var GLB_BG_KEY='GLB_BACKGROUND_BATCH_V1';
var GLB_BG_HANDLER='glb_backgroundStep';

function glb_backgroundRead_(){
  var value=PropertiesService.getScriptProperties().getProperty(GLB_BG_KEY);
  if(!value)return null;
  try{return JSON.parse(value);}catch(e){throw Error('Invalid saved Google Love batch state; manual review required');}
}
function glb_backgroundWrite_(state){
  state.updatedUtc=glb_utc_();
  PropertiesService.getScriptProperties().setProperty(GLB_BG_KEY,JSON.stringify(state));
}
function glb_backgroundRemoveTriggers_(){
  ScriptApp.getProjectTriggers().forEach(function(t){
    if(t.getHandlerFunction()===GLB_BG_HANDLER)ScriptApp.deleteTrigger(t);
  });
}
function glb_backgroundFinish_(job,status,message){
  job.state=status;job.message=String(message||'').slice(0,2000);
  job.inflight=null;job.inflightSince=null;
  glb_backgroundWrite_(job);
  glb_backgroundRemoveTriggers_();
}
function glb_backgroundStart(idsText,mode){
  mode=mode==='solOnly'?'solOnly':mode==='ciOnly'?'ciOnly':'full';
  var ss=glb_backgroundSpreadsheet_();
  SpreadsheetApp.setActiveSpreadsheet(ss);
  var ids=String(idsText||'').split(/[\s,;]+/).map(function(x){return x.trim();}).filter(Boolean);
  if(!ids.length||ids.length>50||ids.some(function(x){return !/^\d+$/.test(x);}))
    throw Error('Enter 1–50 valid numeric Post IDs');
  var lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))throw Error('Another Google Love operation is starting');
  try{
    var previous=glb_backgroundRead_();
    if(previous&&(previous.state==='RUNNING'||previous.state==='REVIEW REQUIRED'||previous.inflight))
      throw Error('A batch is running or has an unresolved stage. Inspect it before starting another; no automatic retry is permitted.');
    // Existing preparation retains row mapping and validation.
    var prepared=glb_prepare(ids.join('\n'),true);
    if(!prepared||!prepared.ids||!prepared.ids.length)throw Error('No Post IDs prepared');
    var job={version:1,spreadsheetId:ss.getId(),ids:prepared.ids,index:0,phase:mode==='solOnly'?'SOL':'CI',
      mode:mode,state:'RUNNING',message:'Waiting for Apps Script scheduler',
      stopRequested:false,inflight:null,inflightSince:null,startedUtc:glb_utc_(),updatedUtc:glb_utc_()};
    // Persist before scheduling; fail closed if scheduling is unsuccessful.
    glb_backgroundWrite_(job);
    try {
      glb_backgroundRemoveTriggers_();
      ScriptApp.newTrigger(GLB_BG_HANDLER).timeBased().everyMinutes(1).create();
    }catch(e){
      glb_backgroundFinish_(job,'STOPPED','Trigger creation failed: '+String(e.message||e));
      throw e;
    }
    return glb_backgroundStatus();
  }finally{lock.releaseLock();}
}
function glb_backgroundStop(){
  var lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))throw Error('Google Love scheduler busy; try Stop again');
  try{
    var job=glb_backgroundRead_();
    if(!job)return {state:'IDLE',message:'No scheduled batch'};
    if(job.state!=='RUNNING')return glb_backgroundStatus();
    job.stopRequested=true;
    if(!job.inflight)glb_backgroundFinish_(job,'STOPPED','Stopped before next stage by operator');
    else{job.message='Stopping after current stage finishes';glb_backgroundWrite_(job);}
    return glb_backgroundStatus();
  }finally{lock.releaseLock();}
}
function glb_backgroundStatus(){
  var job=glb_backgroundRead_();
  if(!job)return {state:'IDLE',message:'No scheduled batch',ids:[],index:0,total:0,phase:'',currentId:''};
  var stale=!!(job.inflight&&Date.now()-Number(job.inflightSince||0)>15*60*1000);
  var canRecover=job.state==='REVIEW REQUIRED'&&job.phase==='SOL'&&
    !job.inflight&&/W1\.5D_Sol/.test(job.message||'');
  return {canRecover:canRecover,canAcceptCI:job.state==='REVIEW REQUIRED'&&job.phase==='CI'&&!job.inflight,
    canDismissReview:job.state==='REVIEW REQUIRED'&&!job.inflight,state:job.state,message:job.message,ids:job.ids||[],index:job.index||0,
    total:(job.ids||[]).length,phase:job.phase,mode:job.mode,stopRequested:!!job.stopRequested,
    currentId:job.ids[job.index]||'',inflight:job.inflight||'',stale:stale,updatedUtc:job.updatedUtc};
}
function glb_backgroundStep(){
  var lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))return;
  var job,id,phase;
  try{
    job=glb_backgroundRead_();
    if(!job||job.state!=='RUNNING'){glb_backgroundRemoveTriggers_();return;}
    if(job.inflight){
      // Another invocation may still be running. Never launch the same paid stage twice.
      if(Date.now()-Number(job.inflightSince||0)>15*60*1000){
        job.state='REVIEW REQUIRED';
        job.message='Stage '+job.inflight+' is unresolved or timed out. Inspect Sheets and API usage; do not automatically retry.';
        glb_backgroundWrite_(job);
        glb_backgroundRemoveTriggers_();
      }
      return;
    }
    if(job.stopRequested){glb_backgroundFinish_(job,'STOPPED','Stopped before next stage');return;}
    if(job.index>=job.ids.length){glb_backgroundFinish_(job,'COMPLETE','All Post IDs completed '+(job.mode==='ciOnly'?'Content Intelligence':'through W5C'));return;}
    id=job.ids[job.index];phase=job.phase;
    // Reserve the stage BEFORE executing any paid or sheet-mutating work.
    job.inflight=id+':'+phase;job.inflightSince=Date.now();
    job.message='Running '+id+' — '+phase;
    glb_backgroundWrite_(job);
  }finally{lock.releaseLock();}
  var result=null,error='';
  try{
    var ss=job.spreadsheetId?SpreadsheetApp.openById(job.spreadsheetId):glb_backgroundSpreadsheet_();
    SpreadsheetApp.setActiveSpreadsheet(ss);
    var a=glb_lookup_(id),sh=glb_posts_();
    ss.setActiveSheet(sh);
    sh.setActiveRange(sh.getRange(a.row,1));
    if(!SpreadsheetApp.getActiveSpreadsheet()||SpreadsheetApp.getActiveSpreadsheet().getId()!==ss.getId()||sh.getActiveRange().getRow()!==a.row||String(sh.getRange(a.row,4).getDisplayValue()).trim()!==id)throw Error('Unable to establish verified spreadsheet and Post ID context.');
    if(phase==='SOL'&&job.mode==='solOnly')result=glb_runSolOnly(id);
    else if(phase==='CI'||phase==='SOL')result=glb_runDirectPost(id,phase);
    else if(phase==='W5'||phase==='W5C')result=glb_runSeoStage(id,phase);
    else throw Error('Unexpected stage '+phase);
    if(!result||!result.success)error=String(result&&result.message||'Stage failed');
  }catch(e){error=String(e&&e.message||e);}
  // A script timeout before this point leaves the reservation intact: no replay.
  lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))throw Error('Cannot record Google Love stage outcome; reservation retained for review');
  try{
    var latest=glb_backgroundRead_();
    if(!latest||latest.inflight!==id+':'+phase)throw Error('Google Love stage reservation changed; review required');
    if(error){
      glb_backgroundFinish_(latest,'REVIEW REQUIRED','Post '+id+' '+phase+' failed: '+error+'. No automatic retry.');
      return;
    }
    latest.inflight=null;latest.inflightSince=null;
    if(phase==='CI'&&latest.mode==='ciOnly'){latest.index++;latest.phase='CI';}
    else if(phase==='CI')latest.phase='SOL';
    else if(phase==='SOL')latest.phase='W5';
    else if(phase==='W5')latest.phase='W5C';
    else {latest.index++;latest.phase=latest.mode==='solOnly'?'SOL':'CI';}
    latest.message='Completed '+id+' — '+phase;
    if(latest.stopRequested)glb_backgroundFinish_(latest,'STOPPED','Stopped after '+id+' — '+phase);
    else if(latest.index>=latest.ids.length)
      glb_backgroundFinish_(latest,'COMPLETE','All '+latest.ids.length+' Post IDs completed '+(latest.mode==='ciOnly'?'Content Intelligence':'through W5C'));
    else glb_backgroundWrite_(latest);
  }finally{lock.releaseLock();}
}
function glb_backgroundSpreadsheet_(){
 var ss=SpreadsheetApp.getActiveSpreadsheet();
 var id=PropertiesService.getScriptProperties().getProperty('CGC_SPREADSHEET_ID');
 if(!ss&&id)ss=SpreadsheetApp.openById(id);
 if(!ss||!ss.getSheetByName('posts'))throw Error('Cannot establish Content Governance spreadsheet.');
 if(id&&ss.getId()!==id)throw Error('Active spreadsheet does not match configured Content Governance spreadsheet.');
 return ss;
}

/**
 * Explicit review resolution. Never starts, retries or schedules any paid stage.
 * A failed reservation that is still in flight cannot be dismissed or accepted.
 */
function glb_reviewTimestamp_(value, timezone){
  if(value instanceof Date)return value.getTime();
  var s=String(value||'').trim();
  if(/^\d{2}\/\d{2}\/\d{4} \d{2}:\d{2}:\d{2}$/.test(s))
    return Utilities.parseDate(s,timezone,'dd/MM/yyyy HH:mm:ss').getTime();
  if(/^\d{4}-\d{2}-\d{2}T/.test(s))return Date.parse(s);
  return NaN;
}
function glb_verifyManualCI_(ss,job,id){
  var article=glb_lookup_(id),queue=glb_queueState_(id),v=queue.values;
  if(Number(v[1])!==article.row)throw Error('Posts row changed; review the queue mapping first.');
  var status=String(v[4]||'').trim(), failureTime=Date.parse(job.updatedUtc);
  if(!isFinite(failureTime))throw Error('Saved failure timestamp is invalid.');
  if(!/^(CI REVIEW|CI FAILED|NOT STARTED|CI DONE)$/.test(status)||String(v[6]||'').trim())
    throw Error('Queue status does not permit manual CI acceptance: '+status);
  // CI DONE is allowed only for recovery after a partial resolution write.
  if(status==='CI DONE'){
    if(!(glb_reviewTimestamp_(v[5],ss.getSpreadsheetTimeZone())>failureTime))
      throw Error('Existing CI completion is not newer than the saved failure.');
  }else if(String(v[5]||'').trim()){
    throw Error('Unexpected existing CI completion timestamp; inspect before changing it.');
  }
  var sh=ss.getSheetByName('posts'),headers=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  function field(name){
    var col=headers.indexOf(name);
    if(col<0)throw Error('Missing posts column '+name);
    return String(sh.getRange(article.row,col+1).getDisplayValue()||'').trim();
  }
  if(!article.type||!article.material)throw Error('Article Type and Stone Type must be recorded.');
  var hubs=sh.getRange(2,7,sh.getLastRow()-1,2).getDisplayValues();
  if(!hubs.some(function(r){return String(r[0]).trim()===article.material.trim()&&String(r[1]).trim()==='Hub Page';}))
    throw Error('No recognised Hub Page exists for '+article.material+'.');
  if(String(sh.getRange(article.row,4).getBackground()).toLowerCase()!=='#2196f3')
    throw Error('Successful CI completion marker (blue Post ID cell) was not found.');
  var locality=field('Locality'),parent=field('Parent Area'),context=field('Location Context'),term=field('Primary Search Term');
  if(/^(Case Study|Geo Service Page)$/.test(article.type)&&(!locality||!parent||!context))
    throw Error('Required Locality, Parent Area or Location Context is missing.');
  if(!term||(/^(Case Study|Geo Service Page)$/.test(article.type)&&term.toLowerCase().indexOf(locality.toLowerCase())<0))
    throw Error('Primary Search Term is missing or does not contain the required locality.');
  if(article.type==='Case Study'&&!/^SOURCE-QUOTED \| sha256:[0-9a-f]{64}\b/i.test(field('Evidence Status')))
    throw Error('Completed source-quoted case-study evidence was not found.');
  // A blue marker may pre-date the failure. Require newer stage-log evidence too,
  // and explicit operator attestation of successful completion.
  var log=ss.getSheetByName('Pipeline Resume Log');
  if(!log||log.getLastRow()<2)throw Error('No pipeline history is available for manual CI validation.');
  var lh=log.getRange(1,1,1,5).getDisplayValues()[0];
  if(lh[0]!=='Post ID'||lh[2]!=='Stage'||lh[4]!=='Timestamp')
    throw Error('Unexpected Pipeline Resume Log schema.');
  var tz=ss.getSpreadsheetTimeZone(), recent=Object.create(null);
  log.getRange(2,1,log.getLastRow()-1,5).getValues().forEach(function(r){
    if(String(r[0]).trim()!==id)return;
    var time=glb_reviewTimestamp_(r[4],tz);
    if(time>failureTime&&time<=Date.now()+60000)recent[String(r[2]).trim()]=true;
  });
  if(!recent['W0 — Stage 0 Push']||!recent['SERP — Entity Bridge Push'])
    throw Error('Cannot verify W0 and SERP log entries newer than the failed background job.');
  if(/^(Case Study|Geo Service Page)$/.test(article.type)&&!recent['W0B — Location Context'])
    throw Error('Cannot verify a newer W0B location log entry.');
  return queue;
}
function glb_resolveReview(action,postId,expectedPhase,expectedUpdatedUtc,confirmed){
  var id=String(postId||'').trim();
  if(!/^\d+$/.test(id)||confirmed!==true||! /^(acceptCI|dismiss)$/.test(action))
    throw Error('Explicit confirmation of the current reviewed job is required.');
  var lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))throw Error('Background review is busy; refresh status and try again.');
  try{
    var job=glb_backgroundRead_();
    if(!job||job.state!=='REVIEW REQUIRED'||job.inflight||String(job.ids[job.index])!==id||
       job.phase!==expectedPhase||job.updatedUtc!==expectedUpdatedUtc)
      throw Error('The reviewed job changed or still has an in-flight reservation. Refresh status; nothing was cleared.');
    if(action==='acceptCI'&&job.phase!=='CI')throw Error('Only a failed CI stage can accept manual CI.');
    var ss=glb_backgroundSpreadsheet_();
    if(job.spreadsheetId&&ss.getId()!==job.spreadsheetId)throw Error('Saved job belongs to another spreadsheet.');
    SpreadsheetApp.setActiveSpreadsheet(ss);
    var queue=action==='acceptCI'?glb_verifyManualCI_(ss,job,id):null;
    var stamp=glb_utc_();
    // Retain the original failed job as a bounded last-review snapshot, even
    // after a later job overwrites the active scheduler property.
    var snapshot={postId:id,phase:job.phase,mode:job.mode,ids:job.ids,index:job.index,
      message:job.message,failedUtc:job.updatedUtc,action:action,acknowledgedUtc:stamp};
    PropertiesService.getScriptProperties().setProperty(GLB_BG_KEY+'_LAST_REVIEW',JSON.stringify(snapshot));
    if(queue&&String(queue.values[4])!=='CI DONE'){
      var v=queue.values;
      // Preserve original CI/Sol costs and Sol completion; never charge again.
      queue.sh.getRange(queue.row,5,1,7).setValues([['CI DONE',stamp,v[6],v[7],v[8],
        'Operator-confirmed manual CI; validated newer pipeline history and saved outputs. CI not repeated.',stamp]]);
      SpreadsheetApp.flush();
    }
    job.resolution=snapshot;job.stopRequested=false;
    var terminal='STOPPED',message;
    if(action==='acceptCI'){
      if(job.mode==='ciOnly'){
        job.index++;
        if(job.index>=job.ids.length)terminal='COMPLETE';
      }
      message='Manual Content Intelligence accepted for Post '+id+'. No paid work started. Select Google Love or another article when ready.';
    }else{
      message='Failed '+job.phase+' job dismissed for Post '+id+'. Queue and article outputs unchanged. No work started.';
    }
    glb_backgroundFinish_(job,terminal,message);
    return glb_backgroundStatus();
  }finally{lock.releaseLock();}
}

