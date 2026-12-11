const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const source = fs.readFileSync(path.join(__dirname,'..','glb_background_batch.js'),'utf8');
const stamp='2026-12-11T14:10:00Z', failed='2026-12-11T12:20:03Z';
function fixture(options={}){
 const state={ids:['5665'],index:0,phase:'CI',mode:'ciOnly',state:'REVIEW REQUIRED',inflight:null,updatedUtc:failed,spreadsheetId:'sheet',message:'Post 5665 CI failed: STOPPED — no Hub Page exists for "Quarry Tile". No automatic retry.',...options.state};
 const values=['5665',96,'title','Case Study','NOT STARTED','','',0.05,'','',''];
 if(options.queue)Object.assign(values,options.queue);
 const headers=['Locality','Parent Area','Location Context','Primary Search Term','Evidence Status'];
 const fields=['Bournville','Birmingham','Context','quarry tile restoration Bournville','SOURCE-QUOTED | sha256:'+'a'.repeat(64)];
 const logrows=['W0 — Stage 0 Push','W0B — Location Context','SERP — Entity Bridge Push'].map(stage=>['5665','title',stage,'Unknown',options.oldLog?'2026-12-11T12:00:00Z':'2026-12-11T14:06:54Z']);
 const props=new Map([['GLB_BACKGROUND_BATCH_V1',JSON.stringify(state)]]);
 let writes=0,removed=0,lockReleased=0;
 const posts={getLastRow:()=>104,getLastColumn:()=>5,getRange:(r,c,n,m)=>{
  if(r===1)return {getDisplayValues:()=>[headers]};
  if(r===2&&c===7)return {getDisplayValues:()=>options.noHub?[]:[['Quarry Tile','Hub Page']]};
  if(c===4&&m===undefined&&n===undefined&&r===96&&options.noMarker)return {getBackground:()=> '#ffffff'};
  return {getBackground:()=> '#2196F3',getDisplayValue:()=>fields[c-1]};
 }};
 const log={getLastRow:()=>4,getRange:(r)=>r===1?{getDisplayValues:()=>[['Post ID','Title','Stage','Pipeline','Timestamp']]}:{getValues:()=>logrows}};
 const ss={getId:()=> 'sheet',getSpreadsheetTimeZone:()=> 'Etc/UTC',getSheetByName:n=>n==='posts'?posts:log};
 const queue={row:272,values,sh:{getRange:()=>({setValues:arr=>{writes++;arr[0].forEach((v,i)=>values[i+4]=v);}})}};
 const ctx={Date,PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})},SpreadsheetApp:{getActiveSpreadsheet:()=>ss,setActiveSpreadsheet:()=>{},flush:()=>{}},LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>lockReleased++})},ScriptApp:{getProjectTriggers:()=>[{getHandlerFunction:()=> 'glb_backgroundStep'}],deleteTrigger:()=>removed++,newTrigger:()=>{throw Error('Must not schedule');}},glb_utc_:()=>stamp,glb_lookup_:()=>({row:96,type:'Case Study',material:'Quarry Tile'}),glb_queueState_:()=>queue};
 vm.createContext(ctx);vm.runInContext(source,ctx);
 return {ctx,values,props,resolve:(action='acceptCI',id='5665',phase='CI',updated=failed,confirmed=true)=>ctx.glb_resolveReview(action,id,phase,updated,confirmed),writes:()=>writes,removed:()=>removed,released:()=>lockReleased};
}
{
 const f=fixture();assert.equal(f.ctx.glb_backgroundStatus().canAcceptCI,true);
 assert.equal(f.resolve().state,'COMPLETE');assert.equal(f.values[4],'CI DONE');assert.equal(f.values[5],stamp);assert.equal(f.values[7],0.05);assert.equal(f.writes(),1);assert.equal(f.removed(),1);
 assert.equal(JSON.parse(f.props.get('GLB_BACKGROUND_BATCH_V1_LAST_REVIEW')).failedUtc,failed);
 assert.throws(()=>f.resolve(),/changed/);
}
{
 const f=fixture({state:{mode:'full',ids:['5665','1234']}});assert.equal(f.resolve().state,'STOPPED');assert.equal(f.values[4],'CI DONE');assert.equal(f.ctx.glb_backgroundStatus().index,0);
}
{
 const f=fixture({state:{phase:'SOL'}});assert.equal(f.ctx.glb_backgroundStatus().canAcceptCI,false);assert.throws(()=>f.resolve('acceptCI','5665','SOL'),/Only a failed CI/);
 assert.equal(f.resolve('dismiss','5665','SOL').state,'STOPPED');assert.equal(f.writes(),0);assert.equal(f.values[4],'NOT STARTED');
}
for(const [opts,re] of [[{oldLog:true},/newer/],[{noHub:true},/Hub Page/],[{noMarker:true},/marker/],[{queue:{6:stamp}},/does not permit/],[{state:{inflight:'5665:CI'}},/in-flight/],[{state:{state:'RUNNING'}},/changed/],[{queue:{4:'CI DONE',5:'2026-12-11T12:00:00Z'}},/not newer/]]){
 const f=fixture(opts);assert.throws(()=>f.resolve(),re);assert.equal(f.writes(),0);assert.equal(f.removed(),0);
}
{
 const f=fixture();assert.throws(()=>f.resolve('dismiss','1234'),/changed/);assert.throws(()=>f.resolve('dismiss','5665','CI','old'),/changed/);assert.throws(()=>f.resolve('dismiss','5665','CI',failed,false),/confirmation/);assert.equal(f.writes(),0);
}
{
 const f=fixture({queue:{4:'CI DONE',5:stamp}});assert.equal(f.resolve().state,'COMPLETE');assert.equal(f.writes(),0);
}
console.log('PASS: manual CI acceptance, full-batch stop, dismissal, old log, hub, marker, Sol completion, in-flight, running, stale token, wrong ID, confirmation and partial-write recovery.');
