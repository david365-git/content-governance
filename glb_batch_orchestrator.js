/**
 * Independent Post ID -> full Content Intelligence -> single-pass Sol batch.
 * Leaves original Content Intelligence and final publishing modals unchanged.
 * Queue and two completion timestamps are saved to Sheets.
 */
var GLB_SHEET='Google Love Batch Queue';
var GLB_SOL_HEADER='Google Love Completed — Date';
var GLB_STONE_HEADER='Stone Type';
function glb_typeFormula_(row){return '=IFNA(XLOOKUP(VALUE($A'+row+'),posts!$D$2:$D,posts!$H$2:$H),IFNA(XLOOKUP($A'+row+',posts!$D$2:$D,posts!$H$2:$H),""))';}
function glb_stoneFormula_(row){return '=IFNA(XLOOKUP(VALUE($A'+row+'),posts!$D$2:$D,posts!$G$2:$G),IFNA(XLOOKUP($A'+row+',posts!$D$2:$D,posts!$G$2:$G),""))';}
var GLB_QUEUE_HEADERS=['Post ID','Posts row','Title','Article Type','Status','CI completed UTC','Sol completed UTC','CI cost USD','Sol cost USD','Message','Updated UTC'];
function glb_utc_(){return Utilities.formatDate(new Date(),'Etc/UTC',"yyyy-MM-dd'T'HH:mm:ss'Z'");}
function glb_posts_(){var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('posts');if(!sh)throw Error('posts worksheet missing');return sh;}
function glb_col_(sh,label,create){
 var h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0],i=h.indexOf(label);
 if(i>=0)return i+1;
 if(!create)throw Error('Column missing: '+label);
 var next=sh.getLastColumn()+1;
 sh.getRange(1,next).setValue(label);
 sh.setColumnWidth(next,185);
 return next;
}
function glb_setup_(){
 // Keep sidebar polling read-only; initialise posts tracking headings only in glb_prepare.

 var ss=SpreadsheetApp.getActiveSpreadsheet(),s=ss.getSheetByName(GLB_SHEET);
 if(!s){s=ss.insertSheet(GLB_SHEET);}
 if(s.getLastRow()<1){s.getRange(1,1,1,GLB_QUEUE_HEADERS.length).setValues([GLB_QUEUE_HEADERS]);s.setFrozenRows(1);}
 var h=s.getRange(1,1,1,GLB_QUEUE_HEADERS.length).getDisplayValues()[0];
 GLB_QUEUE_HEADERS.forEach(function(x,i){if(h[i]!==x)throw Error('Unexpected batch queue heading '+(i+1));});
 var stone=String(s.getRange(1,12).getDisplayValue()||'');
 if(stone&&stone!==GLB_STONE_HEADER)throw Error('Unexpected queue heading L: '+stone);
 if(!stone)s.getRange(1,12).setValue(GLB_STONE_HEADER);
 // The overview includes three operator-formatted WordPress metadata columns.
 // Never overwrite unexpected user columns during a full refresh.
 var metaHeaders=['Published Date (WordPress)','Last Updated Date (WordPress)','Post URL'];
 metaHeaders.forEach(function(h,i){
  var col=i+13,actual=String(s.getRange(1,col).getDisplayValue()||'').trim();
  if(actual&&actual!==h)throw Error('Unexpected queue heading '+col+': '+actual);
  if(!actual)s.getRange(1,col).setValue(h);
 });
 return s;
}
function glb_lookup_(postId){
 var sh=glb_posts_(),id=String(postId||'').trim();
 var ids=sh.getRange(2,4,sh.getLastRow()-1,1).getDisplayValues(),match=[];
 ids.forEach(function(v,i){if(String(v[0]).trim()===id)match.push(i+2);});
 if(match.length!==1)throw Error('Expected exactly one posts row for '+id+'; found '+match.length);
 var row=match[0];
 return {id:id,row:row,title:String(sh.getRange(row,2).getDisplayValue()),material:String(sh.getRange(row,7).getDisplayValue()),type:String(sh.getRange(row,8).getDisplayValue())};
}
function glb_findQueueRow_(sh,id){
 var n=sh.getLastRow();if(n<2)return -1;
 var values=sh.getRange(2,1,n-1,1).getDisplayValues();
 var found=-1;values.forEach(function(v,i){if(v[0]===id){if(found>=0)throw Error('Duplicate queue Post ID '+id);found=i+2;}});
 return found;
}
function glb_progress(){
 var s=glb_setup_(),n=s.getLastRow();
 if(n<2)return [];
 var raw=s.getRange(2,1,n-1,11).getDisplayValues();
 return raw.filter(function(r){return r[0];}).map(function(r){return {postId:r[0],postsRow:r[1],title:r[2],type:r[3],status:r[4],ciDate:r[5],solDate:r[6],ciCost:r[7],solCost:r[8],message:r[9],updated:r[10]};});
}
function glb_prepare(postIds,alreadyLocked){
 var text=String(postIds||''),ids=text.split(/[\s,;]+/).map(function(x){return x.trim();}).filter(Boolean);
 if(!ids.length)throw Error('Enter at least one Post ID');
 if(ids.length>50)throw Error('Maximum 50 Post IDs per batch');
 var seen={};ids=ids.filter(function(id){if(!/^\d+$/.test(id))throw Error('Invalid Post ID '+id);if(seen[id])return false;seen[id]=true;return true;});
 var posts=glb_posts_();
 var data=posts.getRange(2,2,Math.max(1,posts.getLastRow()-1),7).getDisplayValues();
 var byId={};data.forEach(function(r,i){var id=String(r[2]||'').trim();if(!id)return;if(byId[id])byId[id].duplicate=true;else byId[id]={id:id,row:i+2,title:r[0],material:r[5],type:r[6]};});
 var objects=ids.map(function(id){var x=byId[id];if(!x||x.duplicate)throw Error('Post ID missing or duplicated in posts: '+id);return x;});
 glb_col_(posts,GLB_SOL_HEADER,true);
 var q=glb_setup_();
 var lock=alreadyLocked?null:LockService.getScriptLock();if(lock&&!lock.tryLock(15000))throw Error('Batch queue busy');
 try{
  var last=q.getLastRow(),existing=last>1?q.getRange(2,1,last-1,5).getDisplayValues():[];
  var present={};existing.forEach(function(v,i){if(v[0])present[String(v[0])]={row:i+2,status:String(v[4]||'')};});
  var newRows=objects.filter(function(x){return !present[x.id];});
  var added=newRows.map(function(x,i){var r=last+i+1;return [x.id,x.row,x.title,glb_typeFormula_(r),'QUEUED','','',0,0,'',glb_utc_(),glb_stoneFormula_(r)];});
  if(added.length)q.getRange(last+1,1,added.length,12).setValues(added);
  objects.forEach(function(x){var rec=present[x.id];if(rec&&rec.status==='NOT STARTED')q.getRange(rec.row,5).setValue('QUEUED');});
 }finally{if(lock)lock.releaseLock();}
 return {ids:ids,rows:glb_progress().filter(function(x){return seen[x.postId];})};
}
/**
 * Refresh the full Google Love Batch Queue from posts and LIVE WordPress.
 *
 * Existing queue statuses, CI/Sol completion stamps, costs and operator
 * messages are retained by Post ID. Date columns M/N are real Sheet dates,
 * not text. Sort is by current WordPress publication date (most recent first),
 * then modification date, without treating an ordinary edit as republication.
 *
 * Published and scheduled WordPress metadata are collected in small REST batches before any
 * Sheet rows are written. Failed REST reads stop with the existing queue intact.
 * Unavailable post IDs retain their prior queue dates and are reported.
 */
function glb_wpDate_(value) {
  if (Object.prototype.toString.call(value)==='[object Date]') {
    return !isNaN(value.getTime()) ? value : null;
  }
  if (typeof value==='number' && isFinite(value)) {
    return new Date(Math.round((value-25569)*86400000));
  }
  var s=String(value||'').trim(),m;
  if (!s) return null;
  m=/^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})(?::(\d{2}))?/.exec(s);
  if (m) return new Date(Date.UTC(+m[1],+m[2]-1,+m[3],+m[4],+m[5],+(m[6]||0)));
  m=/^(\d{2})\/(\d{2})\/(\d{4})(?:\s+(\d{2}):(\d{2}))?/.exec(s);
  if (m) return new Date(Date.UTC(+m[3],+m[2]-1,+m[1],+(m[4]||0),+(m[5]||0)));
  return null;
}
function glb_wpPublishedMetadata_(ids) {
  // Use the already-configured W6 Application Password so scheduled (future)
  // posts are included. Public REST requests silently omit those posts.
  var settings=ce_w6WpSettings_();
  var result={},batchSize=60;
  for(var i=0;i<ids.length;i+=batchSize){
    var batch=ids.slice(i,i+batchSize);
    if(!batch.length)continue;
    var endpoint=settings.site+'/wp-json/wp/v2/posts?include='+
      encodeURIComponent(batch.join(','))+'&per_page=100&orderby=include'+
      '&context=edit&status=publish%2Cfuture&_fields='+
      encodeURIComponent('id,date,modified,link,status');
    var response=UrlFetchApp.fetch(endpoint,{method:'get',
      headers:{Authorization:settings.authorization,Accept:'application/json'},
      followRedirects:true,muteHttpExceptions:true});
    var code=response.getResponseCode();
    if(code!==200) throw Error('WordPress queue refresh failed (HTTP '+code+
      ', batch '+(Math.floor(i/batchSize)+1)+'). Existing queue was not changed.');
    var records;
    try {records=JSON.parse(response.getContentText());}
    catch(e){throw Error('WordPress returned invalid JSON for queue refresh; no queue changes made.');}
    if(!Array.isArray(records))throw Error('WordPress did not return a posts array; queue unchanged.');
    records.forEach(function(w){
      if(!w||!w.id)return;
      var id=String(w.id),published=glb_wpDate_(w.date),modified=glb_wpDate_(w.modified);
      if(published)result[id]={published:published,modified:modified||published,
        url:String(w.link||'').trim()};
    });
  }
  return result;
}
function glb_queueUrlFormula_(row){
  // Preserve the existing Post ID -> posts URL lookup behavior.
  return '=IFERROR(LET(u,IFNA(XLOOKUP(VALUE($A'+row+
    '),posts!$D$2:$D,posts!$C$2:$C),XLOOKUP($A'+row+
    ',posts!$D$2:$D,posts!$C$2:$C)),IF(u="","",HYPERLINK(u,u))),"")';
}
function glb_refreshQueueOverview(){
  var lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))throw Error('Batch queue busy');
  try{
    var p=glb_posts_(),q=glb_setup_();
    var pLast=p.getLastRow();
    if(pLast<2)throw Error('posts sheet has no data rows; queue unchanged.');
    var data=p.getRange(2,2,pLast-1,7).getDisplayValues();
    var source={},duplicates={};
    data.forEach(function(v,i){
      var id=String(v[2]||'').trim();
      if(!id)return;
      if(source[id]){
        if(!duplicates[id])duplicates[id]=[source[id].row];
        duplicates[id].push(i+2);
      }else{
        source[id]={id:id,row:i+2,title:String(v[0]||'').trim()};
      }
    });

    // Mirror the displayed posts!D Post ID colours, including existing progress
    // conditional formatting. Read once; keep colours tied to ID across sorting.
    var postIds=p.getRange(2,4,pLast-1,1).getDisplayValues();
    var postBg=p.getRange(2,4,pLast-1,1).getBackgrounds();
    var postFg=p.getRange(2,4,pLast-1,1).getFontColors();
    var postColours={};
    postIds.forEach(function(r,i){
      var id=String(r[0]||'').trim();
      if(id&&!postColours[id]){
        postColours[id]={background:postBg[i][0],font:postFg[i][0]};
      }
    });
    var existingCount=Math.max(0,q.getLastRow()-1);
    var old=existingCount?q.getRange(2,1,existingCount,15).getValues():[];
    // Capture the Post-ID cell colours before the queue is resorted.
    // Each colour must travel with its Post ID, not remain at a row position.
    var oldBackgrounds=existingCount?q.getRange(2,1,existingCount,1).getBackgrounds():[];
    var oldFontColours=existingCount?q.getRange(2,1,existingCount,1).getFontColors():[];
    var oldColourById={};
    old.forEach(function(v,i){
      var key=String(v[0]||'').trim();
      if(key)oldColourById[key]={background:oldBackgrounds[i][0],font:oldFontColours[i][0]};
    });
    var byId={},previousOrder={},oldIds=[];
    old.forEach(function(v,i){
      var id=String(v[0]||'').trim();
      if(!id)return;
      if(byId[id])throw Error('Duplicate queue Post ID '+id+'; no changes made.');
      byId[id]=v.slice();previousOrder[id]=i;oldIds.push(id);
    });
    var addIds=Object.keys(source).filter(function(id){return !byId[id];});
    var allIds=oldIds.concat(addIds);

    // Fetch WordPress source of truth BEFORE writing any Sheet cells.
    // The authenticated endpoint includes publish and future; other statuses are not refreshed.
    var live=glb_wpPublishedMetadata_(allIds);
    var missing=[];
    var records=allIds.map(function(id,index){
      var oldRow=byId[id]||[];
      var record=oldRow.slice();
      while(record.length<15)record.push('');
      var post=source[id],wp=live[id];
      record[0]=id;
      if(post){
        record[1]=post.row;
        record[2]=post.title || record[2];
      }else{
        missing.push('posts row absent for '+id);
      }
      // Do not overwrite prior CI/Sol workflow state or cost (columns E:K).
      if(!byId[id]){
        record[4]=duplicates[id]?'SOURCE DUPLICATE — REVIEW':'NOT STARTED';
        if(duplicates[id])record[9]='Duplicate Post ID in posts rows '+duplicates[id].join(', ');
      }
      if(wp){
        record[12]=wp.published;
        record[13]=wp.modified;
      }else{
        // Retain old dates for unpublished/unavailable WordPress records.
        record[12]=glb_wpDate_(record[12])||'';
        record[13]=glb_wpDate_(record[13])||'';
        missing.push('WordPress not returned for '+id);
      }
      return {id:id,values:record,index:index,
        publishMs:record[12] instanceof Date?record[12].getTime():-Infinity,
        modifiedMs:record[13] instanceof Date?record[13].getTime():-Infinity};
    });

    records.sort(function(a,b){
      return b.publishMs-a.publishMs || b.modifiedMs-a.modifiedMs || a.index-b.index;
    });
    var nowSorted=records.map(function(r){return r.id;});
    var moved=0;nowSorted.forEach(function(id,i){if(oldIds[i]!==id)moved++;});
    var values=records.map(function(rec,i){
      var row=i+2,v=rec.values;
      v[3]=glb_typeFormula_(row);
      v[11]=glb_stoneFormula_(row);
      v[14]=glb_queueUrlFormula_(row);
      return v;
    });

    // One coherent write keeps every queued post's status, costs and notes
    // attached to its ID while updating the full overview and sorting rows.
    // Rebuild the row-relative lookup formulas at their final positions.
    if(values.length){
      q.getRange(2,1,values.length,15).setValues(values);
      q.getRange(2,13,values.length,2).setNumberFormat('dd/MM/yyyy HH:mm');
      var colourRows=records.map(function(rec){
        // Use posts column D as the single colour source of truth.
        return postColours[rec.id]||oldColourById[rec.id]||
          {background:'#ffffff',font:'#000000'};
      });
      q.getRange(2,1,values.length,1).setBackgrounds(
        colourRows.map(function(x){return [x.background];}));
      q.getRange(2,1,values.length,1).setFontColors(
        colourRows.map(function(x){return [x.font];}));
    }
    if(old.length>values.length){
      q.getRange(values.length+2,1,old.length-values.length,15).clearContent();
    }
    SpreadsheetApp.flush();
    var outcome={tracked:values.length,added:addIds.length,
      orderChanged:moved,wordpressMatched:Object.keys(live).length,
      wordpressUnavailable:missing.filter(function(x){return x.indexOf('WordPress')===0;}).length,
      warningExamples:missing.slice(0,12),
      duplicatePostIds:Object.keys(duplicates)};
    SpreadsheetApp.getActiveSpreadsheet().toast(
      'Queue refreshed: '+outcome.tracked+' posts, '+outcome.added+
      ' added, '+outcome.wordpressMatched+' live WordPress dates, '+outcome.orderChanged+
      ' positions updated.','Google Love',8);
    return outcome;
  }finally{lock.releaseLock();}
}

function glb_queueState_(id){
 var q=glb_setup_(),r=glb_findQueueRow_(q,String(id));
 if(r<2)throw Error('Post ID not queued: '+id);
 return {sh:q,row:r,values:q.getRange(r,1,1,11).getValues()[0]};
}
function glb_stamp_(postsRow,header){
 var sh=glb_posts_(),c=glb_col_(sh,header,false);
 var d=new Date();
 sh.getRange(postsRow,c).setValue(d).setNumberFormat('dd/MM/yyyy HH:mm');
 return glb_utc_();
}
function glb_mark_(id,status,message,cost,phase){
 var x=glb_queueState_(id),r=x.row,s=x.sh;
 s.getRange(r,5).setValue(status);
 if(phase==='CI'&&cost!==undefined)s.getRange(r,8).setValue(cost);
 if(phase==='SOL'&&cost!==undefined)s.getRange(r,9).setValue(cost);
 s.getRange(r,10).setValue(String(message||'').slice(0,3000));
 s.getRange(r,11).setValue(glb_utc_());
}
function glb_runCI(postId){
 var id=String(postId||''),x=glb_queueState_(id),state=String(x.values[4]||'');
 if(state==='CI DONE'||state==='SOL DONE'||state==='SOL REVIEW')return {success:true,skipped:true};
 if(state!=='QUEUED')throw Error('CI cannot be automatically retried from '+state+'; inspect the row first.');
 var a=glb_lookup_(id);
 if(Number(x.values[1])!==a.row)throw Error('Posts row changed for '+id);
 glb_mark_(id,'CI RUNNING','Running the existing Content Intelligence chain.',undefined);
 try{
  var result=runMasterContentIntelligenceBatchRow(a.row,a.material);
  if(!result||!result.success)throw Error((result&&result.message)||'Content Intelligence failed');
  // This existing chain already invokes bc_caseEvidenceExtract_ for case studies,
  // including the latest source-HTML media enrichment on unchanged evidence.
  if(a.type==='Case Study'){
   var post=glb_posts_(),h=post.getRange(1,1,1,post.getLastColumn()).getDisplayValues()[0];
   var idx=h.indexOf('Evidence Status');
   if(idx<0||String(post.getRange(a.row,idx+1).getDisplayValue()).indexOf('SOURCE-QUOTED | sha256:')!==0)
    throw Error('Case-study extraction did not leave valid source-quoted evidence');
  }
  var date=glb_utc_();
  x.sh.getRange(x.row,6).setValue(date);
  glb_mark_(id,'CI DONE','Full Content Intelligence successful, including case-study media extraction where applicable.',Number(result.cost)||0,'CI');
  return {success:true,cost:Number(result.cost)||0};
 }catch(err){
  glb_mark_(id,'CI REVIEW',String(err.message||err),undefined);
  return {success:false,message:String(err.message||err)};
 }
}
/** Explicit operator reset after correcting CI input. Never resets a Sol attempt. */
function glb_retryCI(postId){
 var id=String(postId||''),q=glb_queueState_(id),state=String(q.values[4]||'');
 if(state!=='CI REVIEW')throw Error('Only CI REVIEW can be retried; current state '+state);
 var current=glb_lookup_(id);
 if(current.row!==Number(q.values[1]))throw Error('Post row has moved; cannot reset');
 if(q.values[6])throw Error('Sol completion already recorded; cannot reset CI');
 q.sh.getRange(q.row,5).setValue('QUEUED');
 q.sh.getRange(q.row,10).setValue('Operator requested a new full CI attempt after correcting source data. Earlier CI attempts may have incurred costs.');
 q.sh.getRange(q.row,11).setValue(glb_utc_());
 return {success:true,message:'Post '+id+' queued for another full Content Intelligence run.'};
}
/** Run exactly the requested Post ID: full existing CI then one Sol call.
 * No queue state gate; the sidebar controls sequence. A failed stage returns
 * an error and the sidebar moves to the next explicitly supplied ID.
 */
function glb_runRequestedPost(postId){
 var id=String(postId||'').trim(),a=glb_lookup_(id);
 var q=glb_setup_(),qr=glb_findQueueRow_(q,id);
 if(qr<2){var r=q.getLastRow()+1;q.getRange(r,1,1,12).setValues([[id,a.row,a.title,glb_typeFormula_(r),'QUEUED','','',0,0,'',glb_utc_(),glb_stoneFormula_(r)]]);}
 else{
  // A new user-initiated batch intentionally resets the listed item.
  q.getRange(qr,2,1,10).setValues([[a.row,a.title,glb_typeFormula_(qr),'QUEUED','','',0,0,'Requested again by operator',glb_utc_()]]);
  q.getRange(qr,12).setFormula(glb_stoneFormula_(qr));
 }
 return {success:true,postId:id};
}
function glb_runRequestedCI(postId){
 var id=String(postId||''),a=glb_lookup_(id),q=glb_queueState_(id);
 glb_mark_(id,'CI RUNNING','Content Intelligence started for requested Post ID.');
 try{
  var result=runMasterContentIntelligenceBatchRow(a.row,a.material);
  if(!result||!result.success)throw Error(result&&result.message||'Content Intelligence failed');
  var date=glb_utc_();
  q.sh.getRange(q.row,6).setValue(date);
  glb_mark_(id,'CI DONE','Full Content Intelligence finished.',Number(result.cost)||0,'CI');
  return {success:true,postId:id,cost:Number(result.cost)||0};
 }catch(e){glb_mark_(id,'CI FAILED',String(e.message||e));return {success:false,postId:id,message:String(e.message||e)};}
}
function glb_runRequestedSol(postId){
 // Use existing tested Sol logic, which requires the preceding CI DONE mark.
 return glb_runSol(postId);
}

/** Canonicalise Abbey link/media host only, preserving URLs on other domains. */
function glb_canonicalAbbeyUrls_(value) {
 return String(value==null?'':value).replace(
  /(?:https?:)?\/\/(?:www\.)?abbeyfloorcare\.co\.uk(?=[\/?#"'\s<>:]|$)/gi,
  'https://www.abbeyfloorcare.co.uk'
 );
}

/** Fixed Abbey author and CTA HTML. Sol supplies only article-specific copy. */
function glb_escapeHtml_(v){return String(v||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');}
function glb_appendAuthorCta_(html){
 var text=String(html||'');
 var marker=/<!--\s*ABBEY_AUTHOR_CTA\s*-->\s*<script[^>]*type=["']application\/json["'][^>]*>([\s\S]*?)<\/script>/i;
 var match=marker.exec(text);
 if(!match)throw Error('Author/CTA JSON marker missing. No article saved.');
 var payload;
 try{payload=JSON.parse(match[1]);}catch(e){throw Error('Invalid author/CTA JSON: '+e.message);}
 var bio=String(payload.bio||'').trim(),summary=String(payload.ctaSummary||'').trim(),anchor=String(payload.ctaAnchor||'').trim();
 if(!bio||!summary||!anchor||bio.length>900||summary.length>450||anchor.length>140)throw Error('Author/CTA text missing or excessive');
 if(/<|>|https?:\/\//i.test(bio+' '+summary+' '+anchor))throw Error('Author/CTA values must be plain text');
 var box='<div class="abbey-bio-box" style="border:1px solid #ddd;border-radius:8px;padding:16px;background:#f9f9f9;margin:24px 0;display:flex;gap:16px;align-items:flex-start">'+
  '<div style="flex:0 0 80px"><img src="https://www.abbeyfloorcare.co.uk/wp-content/uploads/David_Allen.jpg" alt="David Allen, stone and tile restoration specialist" style="width:80px;height:auto;border-radius:6px" /></div>'+
  '<div style="flex:1"><p style="margin:0 0 6px 0;font-weight:700">David Allen — <a href="https://maps.app.goo.gl/W8GSsZUiWoxYPQ1Y6" target="_blank" rel="noopener noreferrer">Abbey Floor Care</a></p>'+
  '<p style="margin:0;font-size:0.95em;color:#444">'+glb_escapeHtml_(bio)+'</p></div></div>';
 var footer='<footer class="abbey-article-cta"><p>'+glb_escapeHtml_(summary)+' <a href="/contact">'+glb_escapeHtml_(anchor)+'</a></p></footer>';
 text=text.replace(marker,'').trim();
 // Insert at end of article, not outside document/body.
 var close=/<\/article\s*>/gi,m,last=null;
 while((m=close.exec(text)))last={index:m.index};
 if(!last)throw Error('Article closing tag missing; cannot safely append author and CTA');
 return text.slice(0,last.index)+box+'\n'+footer+'\n'+text.slice(last.index);
}


/** Convert Sol's complete HTML document to the publishing fragment.
 * Keep introductory text and all article sections, images and CTA.
 * The site's page template supplies the H1 and outer document structure.
 */
function glb_publishFragment_(html){
 var t=String(html||'').trim();
 t=t.replace(/<!doctype[^>]*>/gi,'');
 t=t.replace(/<head\b[^>]*>[\s\S]*?<\/head\s*>/gi,'');
 t=t.replace(/<\/?(?:html|body|article)\b[^>]*>/gi,'');
 // Remove H1 even when Sol uses it outside a header.
 t=t.replace(/<h1\b[^>]*>[\s\S]*?<\/h1\s*>/gi,'');
 // The introductory header is a layout wrapper, not the published H1.
 // Retain its introductory paragraphs and any other content inside.
 t=t.replace(/<\/?header\b[^>]*>/gi,'');
 t=t.trim();
 if(/<!doctype|<\/?(?:html|body|article|head|h1)\b/i.test(t))throw Error('Publishing-fragment cleanup left a document wrapper or H1');
 if(!/<p\b/i.test(t)||!/<h2\b/i.test(t))throw Error('Publishing fragment missing article body');
 if(!/class="abbey-bio-box"/.test(t)||!/class="abbey-article-cta"/.test(t))throw Error('Publishing fragment missing author or CTA');
 return t;
}

/** Sol writes its existing structure; W1.5D_Sol links it afterwards. */
/** Recover known hosted videos without mistaking their thumbnails for photographs. */
function glb_sourceMedia_(media){
 var entries=Array.isArray(media&&media.imagesAndVideos)?media.imagesAndVideos:[];
 var images=[],videos=[],seen={};
 entries.forEach(function(m){
  if(!m||!m.url)return;
  var url=String(m.url).trim(),type=String(m.type||'').toLowerCase();
  var thumbnail=/^https?:\/\/(?:i|img)\.ytimg\.com\/vi(?:_webp)?\/([A-Za-z0-9_-]{11})\//i.exec(url);
  var youtube=/^https?:\/\/(?:www\.)?(?:youtube\.com\/watch\?v=|youtube\.com\/(?:embed|shorts)\/|youtu\.be\/)([A-Za-z0-9_-]{11})(?:[?&#\/]|$)/i.exec(url);
  var vimeo=/^https?:\/\/(?:www\.)?vimeo\.com\/(\d+)(?:[?&#\/]|$)/i.exec(url);
  if(type==='video'||thumbnail){
   if(!thumbnail&&!youtube&&!vimeo)return;
   var id=thumbnail?'youtube:'+thumbnail[1]:youtube?'youtube:'+youtube[1]:'vimeo:'+vimeo[1];
   if(seen[id])return;
   seen[id]=true;
   videos.push({url:thumbnail?'https://www.youtube.com/watch?v='+thumbnail[1]:url,id:id,
    sourceThumbnail:thumbnail?url:'',sourceSection:m.sourceSection||'',
    nearbySourceText:m.nearbySourceText||'',alt:m.alt||'',
    originalCaption:m.originalCaption||'',order:m.order||0});
  }else if(type==='image')images.push(m);
 });
 return {images:images,videos:videos};
}
/** Flag when Sol omitted a recognised source video; preserve the recoverable draft. */
function glb_videoRetention_(html,videos){
 var text=String(html||'');
 return videos.filter(function(v){var id=String(v.id||'').split(':')[1];return id&&text.indexOf(id)<0;})
  .map(function(v){return {url:v.url,sourceSection:v.sourceSection,reason:'Source video missing from generated HTML'};});
}
function glb_buildSolPrompt_(a){
 if(typeof glc_getArticle_!=='function')throw Error('Missing Google Love article reader');
 var source=glc_getArticle_(a.id);
 if(!String(source.technical||'').trim()||String(source.technicalSource||'').indexOf('technical!')!==0)
  throw Error('Approved Technical Matrix N:S missing for '+a.id);
 var rule=glc_moistureRule_();
 var authorInstruction=[
  'AUTHOR AND CONTACT FOOTER REQUIRED: The article HTML must end with a separate machine-readable JSON data block directly after the closing </article> and before </body> if present. Do not write the finished author box or footer yourself.',
  'Return this literal marker followed by a script element: <!-- ABBEY_AUTHOR_CTA --><script type="application/json">{"bio":"...","ctaSummary":"...","ctaAnchor":"..."}</script>',
  'Supply plain-text JSON string values with valid JSON escaping; no HTML inside values.',
  'bio: 2-3 natural sentences identifying David Allen of Abbey Floor Care, his more than 30 years of hands-on restoration experience, and experience relevant to THIS article material/topic. For case studies refer to the documented project methods only when his participation is supported; otherwise write about relevant professional experience without claiming he personally performed the job.',
  'ctaSummary: one specific natural sentence explaining the article’s useful outcome or central homeowner benefit. For case studies use documented results, never invented outcomes.',
  'ctaAnchor: concise invitation to contact Abbey Floor Care about the material and relevant service; e.g. Contact us to discuss professional travertine floor restoration. Do not invent free assessments, prices, guarantees or availability.',
  'Keep the main article excellent and complete; author/CTA data is separate, not part of article prose.'
 ];
 var common=[
  'Write one outstanding standalone UK homeowner-facing floor restoration article. Return clean HTML only.',
  'Use British English, direct helpful explanations, evidence-led practical expertise, excellent structure and no empty padding, town history or excessive SEO repetition.',
  'Use the approved Technical Matrix to explain materials, limitations and safe practical methods; never invent observed conditions, completed work, clients, results or testing.',
  'When urethane or polyurethane means a sealer, use film-forming sealer in homeowner language. Retain evidence-backed topical and impregnating distinctions.',
  'Do not use or imply the prohibited UK property-defect moisture diagnosis.',
  'Avoid invented photos, captions, product claims, business guarantees and links. All Abbey Floor Care URLs in href, src and srcset must use https://www.abbeyfloorcare.co.uk; leave third-party URLs unchanged.',
  'POST ID '+a.id,'TITLE '+source.title,'TYPE '+source.type,'STONE '+source.material,
  '=== MATERIAL RULE ===',rule,'=== APPROVED TECHNICAL MATRIX N:S ===',source.technical
 ];
 if(a.type!=='Case Study'){
  if(!String(source.original||'').trim())throw Error('Original source content absent for non-case article '+a.id);
  common.push('This is an article, not a case study. The historical text is working reference material, not proof of on-site work. Improve it as a complete standalone article; retain genuinely useful explanations, existing relevant images and source links without inventing facts.');
  common.push('=== ORIGINAL ARTICLE SOURCE ===',source.original);
 }else{
  var sh=glb_posts_(),v=sh.getRange(a.row,194,1,16).getDisplayValues()[0];
  var fields=typeof GLSE_FIELDS!=='undefined'?GLSE_FIELDS:null;
  if(!fields||fields.length!==16)throw Error('Structured evidence schema missing');
  // The unchanged Content Intelligence extractor writes the first ten
  // source-quoted categories, media GY and Evidence Status HA. Remaining
  // auxiliary evidence fields are optional, not mandatory for new posts.
  var required=fields.slice(0,10).concat([fields[13],fields[15]]);
  var missing=required.filter(function(h){return !String(v[fields.indexOf(h)]||'').trim();});
  if(missing.length)throw Error('Required extracted evidence incomplete: '+missing.join(', '));
  var media=JSON.parse(String(v[13]||'{}'));
  if(!Array.isArray(media.imagesAndVideos))throw Error('Case-study media inventory invalid');
  var sourceMedia=glb_sourceMedia_(media),images=sourceMedia.images,videos=sourceMedia.videos;
  // Reuse the tested single-pass media-aware case-study instructions.
  common=[
   'Create one outstanding UK homeowner-facing restoration case study, in clean article HTML only.',
   'FACTUAL AUTHORITY: The supplied structured evidence is the sole project-specific factual record. Never use general technical guidance to invent work, observations, results or client quotations.',
   'Clearly distinguish completed work, proposed work, recommendations, uncertainty and information not recorded. Never convert a recommended treatment into work performed.',
   'Give the actual project a compelling, chronological narrative. Explain why decisions mattered. Retain concrete facts: abrasive grades, products, equipment, extraction, timings, counts of coatings, client requirements, what failed and genuine outcomes wherever documented.',
   'EDITORIAL VOICE: Write as Abbey Floor Care presenting its own completed restoration project directly to homeowners, not as an external researcher reviewing a case file. Use plain, confident past tense for facts established by the evidence: e.g. Approximately 1 mm of marble was removed during honing. Do not invent who inspected, decided, carried out or witnessed an action, and do not claim David Allen personally worked on the project unless supported.',
   'NO INTERNAL RESEARCH LANGUAGE IN PUBLISHED PROSE: Never refer to the source, original account, case-study evidence, supplied material, documentation, project record, evidence package, inventory or what the record says. These are internal inputs, not part of the article. Present substantiated project facts directly, without an attribution preamble.',
   'UNCERTAINTY WITHOUT DOCUMENTARY COMMENTARY: Qualify genuinely uncertain claims naturally (such as appears, may, or where appropriate), or omit unsupported detail. Do not routinely list unrecorded product names, drying times, missing inspections or other gaps unless their absence matters to the homeowner’s decision or safety. Never resolve missing evidence by guessing.',
   'PHOTO CAPTIONS: Use concise, homeowner-facing descriptions grounded in supplied alt text, original captions and context. Never say the source says, the photograph proves, the inventory shows, or the record describes. When the scene is not independently verified, use neutral labels (e.g. Marble tile lippage illustration) or no caption; do not invent what an image depicts.',
   'Use technical matrix for material behaviour, safe advice and corrections; do not override recorded history or present outdated methods as universal recommendations.',
   'Evidence Package and Evidence Relationships support factual fidelity when present; Evidence Coverage, Gaps and Status restrict certainty. Do not print internal metadata or evidence schema.',
   'MEDIA PLACEMENT: The source inventories contain URLs and description metadata, NOT independent visual verification. Never infer photograph or video contents from a URL alone.',
   'Place every relevant, distinct project image near the paragraph or section supported by its original alt/caption, source section, and nearby text. Use original source order if equally relevant. Preserve exact source image path and filename in HTML img src, but canonicalise the Abbey Floor Care hostname to https://www.abbeyfloorcare.co.uk.',
   'Do not invent captions, image descriptions, image URLs, or work-to-image relationships. If stage or description is uncertain, use a neutral caption, or omit the caption; do not assert that an image proves a specific method or outcome.',
   'Photographs of unrelated branding, authors, repeated views or illustrations may be omitted if they do not serve the homeowner; do not replace them with invented photos. Preserve relevant project videos with valid source video URLs. Embed recognised YouTube/Vimeo URLs using a responsive 16:9 iframe with a descriptive title, loading=lazy and allowfullscreen; use a plain video link if embedding is unsuitable. Never invent video IDs or embed URLs. Place a project overview near the early project evidence, a process video alongside the process and a result video near the outcome. Do not show a video thumbnail again as an unrelated project photograph.',
   'Never silently drop a useful before/during/after photograph for brevity. Place captions conservatively, based on supplied source wording, and do not imply a photo was independently inspected.',
   'Direct answer, British English, practical and readable, no fluff, padding, generic town history, SEO stuffing or lengthy disclaimers.',
   'When urethane/polyurethane means a type of sealer in homeowner text, use film-forming sealer. Preserve distinct topical and impregnating terminology, sealer coat counts, and actual finishes.',
   'Never mention or imply the prohibited UK building defect moisture diagnosis. Describe actual moisture and salt movement only when evidence supports it.',
   'Return only full HTML.',
   'POST ID '+a.id,'TITLE '+source.title,'MATERIAL '+source.material,'TYPE '+source.type,
   '=== GLOBAL TECHNICAL SAFEGUARD ===',rule,
   '=== APPROVED TECHNICAL MATRIX N:S ===',source.technical,
   '=== STRUCTURED PROJECT EVIDENCE ===',fields.filter(function(x,i){return i!==13&&String(v[i]||'').trim();}).map(function(x){return '=== '+x+' ===\n'+v[fields.indexOf(x)];}).join('\n\n'),
   '=== SOURCE IMAGE INVENTORY (URLS + CONTEXT, NOT VISUALLY VERIFIED) ===',
   images.map(function(m,i){return JSON.stringify({imageNumber:i+1,url:m.url,alt:m.alt||'',originalCaption:m.originalCaption||'',sourceSection:m.sourceSection||'',nearbySourceText:m.nearbySourceText||'',nearbyTextBasis:m.nearbyTextBasis||'',suggestedStage:m.suggestedStage||'uncertain',placementConfidence:m.placementConfidence||'unconfirmed',sourceOrder:m.order||i+1});}).join('\n')||'(no indexed project images)',
   '=== SOURCE VIDEO INVENTORY (SOURCE URLS; CONTENT NOT VISUALLY VERIFIED) ===',
    videos.map(function(v){return JSON.stringify(v);}).join('\n')||'(no indexed source videos)',
    '=== SOURCE MEDIA COMPLETENESS ===',JSON.stringify(media.mediaAudit||{}),
   '=== UNPOPULATED FIELDS; DO NOT GUESS ===',fields.filter(function(x,i){return !String(v[i]||'').trim();}).join('; ')||'(none)'
  ];
 }
 // Shared editorial focus: improve practical distinctiveness without new stages or evidence loss.
 var editorialFocus=[
  'EDITORIAL PURPOSE: Identify the single main homeowner question or decision behind this article and answer it directly. Every major section should add a distinct useful explanation, practical check, choice, limitation or maintenance action relevant to that purpose.',
  'TECHNICAL RELEVANCE: Explain material behaviour only as far as needed to understand the problem, choose a treatment, avoid damage or recognise realistic limitations. Do not repeat standard material explanations in multiple sections unless they support a genuinely different decision.',
  'NO EMPTY COMPRESSION: Remove unnecessary repetition and generic filler, but do not shorten merely to meet a word target. Preserve important safety guidance, relevant examples, meaningful distinctions and specific practical detail.',
  'ARTICLE-TYPE FOCUS: Buyer guides help readers compare options and trade-offs; diagnostic guides distinguish likely causes and next checks; method guides give a safe, usable sequence and boundaries; educational guides explain the question clearly; hub pages help readers navigate to the right next topic; geographic service pages address the actual service decision without generic location padding.',
  'CASE-STUDY FOCUS: Connect each documented observed problem to the reason for the treatment selected and the result actually achieved. Preserve the real chronology, methods and evidence. Never invent a rationale, action or outcome to fill a narrative gap.',
  'FINAL EDITORIAL PASS: Before returning HTML, remove sections that merely restate an earlier point, check that each section earns its place and that the homeowner can make the intended decision. Do not sacrifice factual fidelity or practical completeness.'
 ];
 common=common.concat(editorialFocus,authorInstruction);
 var prompt=common.join('\n\n');
 if(prompt.length>170000)throw Error('Prompt too large; stopped without truncating');
 return {prompt:prompt,media:a.type==='Case Study'?JSON.parse(String(glb_posts_().getRange(a.row,207).getDisplayValue()||'{}')):null};
}
/**
 * Convert standalone Abbey article images and legacy WP caption shortcodes into
 * the W2C figure format. Preserve original image/link markup and captions.
 * Only infer a caption from already supplied, descriptive alt text.
 * Do not split inline prose or touch author, affiliate, or complex media blocks.
 */
function glb_prepareArticleFigures_(html, warnings) {
  var source=String(html||''), edits=[], nodes=[], stack=[];
  var root={name:'',children:[],start:0,end:source.length,openEnd:0,closeStart:source.length};
  stack.push(root);
  var voids=/^(area|base|br|col|embed|hr|img|input|link|meta|param|source|track|wbr)$/i;
  var tokens=/<!--[\s\S]*?-->|<(?:script|style|textarea)\b[^>]*>[\s\S]*?<\/(?:script|style|textarea)\s*>|<\/?[a-z][\w:-]*(?:\s+(?:"[^"]*"|'[^']*'|[^'">])*)?\s*\/?>/gi;
  function attr(tag,name) {
    var m=new RegExp('\\s'+name+'\\s*=\\s*(?:"([^"]*)"|\\x27([^\\x27]*)\\x27|([^\\s>]+))','i').exec(tag||'');
    return m?(m[1]!==undefined?m[1]:m[2]!==undefined?m[2]:m[3]):'';
  }
  function classes(tag) {return attr(tag,'class').split(/\s+/);}
  function excluded(n) {
    for(var p=n;p&&p!==root;p=p.parent){
      if(/^(picture|table|ul|ol|li|header|footer|aside|nav|button|form|pre|code|svg|iframe|video|audio|h[1-6])$/.test(p.name))return true;
      if(classes(p.tag).some(function(c){return /^(abbey-bio-box|abbey-affiliate-box|abbey-article-cta|gallery|wp-block-gallery|wp-block-media-text|wp-block-cover|wp-caption)$/.test(c)&&!(p.name==='figure'&&c==='wp-caption');}))return true;
    }
    return false;
  }
  function articleImage(n){
    if(n.name!=='img'||excluded(n))return false;
    var src=attr(n.tag,'src');
    return /^(?:(?:https?:)?\/\/(?:www\.)?abbeyfloorcare\.co\.uk)?\/wp-content\/uploads\//i.test(src)&&
      !/\/David_Allen\.jpg(?:[?#]|$)/i.test(src);
  }
  function imageCaption(n) {
    var alt=attr(n.tag,'alt').trim();
    if(!alt||/^(?:image|photo|photograph|picture|img|untitled)(?:[\s_-]*\d+)?$/i.test(alt)||/\.(?:jpe?g|png|webp|gif|heic)$/i.test(alt))return '';
    // Preserve existing character entities without treating attribute text as HTML.
    return alt.replace(/&(?!(?:#\d+|#x[0-9a-f]+|[a-z][a-z0-9]+);)/gi,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
  }
  function onlyChild(p,n){
    return p&&p.closeStart!==undefined&&p.children.length===1&&p.children[0]===n&&
      !source.slice(p.openEnd,n.start).trim()&&!source.slice(n.end,p.closeStart).trim();
  }
  function captionMarkup(c){return c?'<figcaption class="wp-caption-text">'+c+'</figcaption>':'';}
  function figure(content,c,opening){return (opening||'<figure class="wp-caption aligncenter">')+content+captionMarkup(c)+'</figure>';}
  function insideEdit(n){return edits.some(function(e){return n.start>=e.start&&n.end<=e.end;});}
  var m;
  while((m=tokens.exec(source))){
    var tag=m[0],match=/^<(\/?)([a-z][\w:-]*)/i.exec(tag);
    if(!match||/^(script|style|textarea)$/i.test(match[2]))continue;
    var name=match[2].toLowerCase();
    if(match[1]){
      var last=stack[stack.length-1];
      if(last.name===name){last.closeStart=m.index;last.end=tokens.lastIndex;stack.pop();}
      continue;
    }
    var parent=stack[stack.length-1],n={name:name,tag:tag,start:m.index,openEnd:tokens.lastIndex,children:[],parent:parent};
    parent.children.push(n);nodes.push(n);
    if(voids.test(name)||/\/>$/.test(tag))n.end=tokens.lastIndex;
    else stack.push(n);
  }
  // Convert well-formed legacy [caption] shortcodes, retaining real caption text.
  var shortcodes=[],sc=/\[caption\b[^\]]*\]([\s\S]*?)\[\/caption\]/gi;
  while((m=sc.exec(source))){
    var range={start:m.index,end:sc.lastIndex};shortcodes.push(range);
    var bodyStart=m.index+m[0].indexOf(']')+1,bodyEnd=sc.lastIndex-'[/caption]'.length;
    var imgs=nodes.filter(function(n){return n.name==='img'&&n.start>=bodyStart&&n.end<=bodyEnd;});
    if(imgs.length!==1||!articleImage(imgs[0]))continue;
    var im=imgs[0],unit=im;
    if(im.parent.name==='a'&&onlyChild(im.parent,im))unit=im.parent;
    var withinFigure=false;
    for(var a=im.parent;a&&a!==root;a=a.parent)if(a.name==='figure')withinFigure=true;
    if(withinFigure||unit.end>bodyEnd||source.slice(bodyStart,unit.start).trim())continue;
    var cap=source.slice(unit.end,bodyEnd).trim();
    if(/<(?!\/?(?:em|strong|b|i|span|a|br)\b)/i.test(cap))continue;
    // Shortcodes inside a paragraph need the surrounding paragraph removed
    // when it contains nothing else; otherwise leave the original markup intact.
    var container=unit.parent;
    if(container.name==='p'){
      if(container.closeStart===undefined||source.slice(container.openEnd,range.start).trim()||source.slice(range.end,container.closeStart).trim())continue;
      range={start:container.start,end:container.end};
    }
    edits.push({start:range.start,end:range.end,text:figure(source.slice(unit.start,unit.end),cap||imageCaption(im))});
  }
  nodes.forEach(function(n){
    if(!articleImage(n)||insideEdit(n)||shortcodes.some(function(x){return n.start>=x.start&&n.end<=x.end;}))return;
    // Existing figures are kept and normalized separately, without nesting.
    for(var p=n.parent;p&&p!==root;p=p.parent)if(p.name==='figure'){
      // Add a missing caption only to a simple one-image figure and only from
      // the existing alt description. Preserve any existing caption verbatim.
      var contents=source.slice(p.openEnd,p.closeStart),cap=imageCaption(n);
      if(p.closeStart!==undefined&&cap&&!/<figcaption\b/i.test(contents)&&
        (contents.match(/<img\b/gi)||[]).length===1&&
        (onlyChild(p,n)||(n.parent.name==='a'&&onlyChild(n.parent,n)&&onlyChild(p,n.parent))))
        edits.push({start:p.closeStart,end:p.closeStart,text:captionMarkup(cap)});
      return;
    }
    var unit=n;
    if(unit.parent.name==='a'){
      if(!onlyChild(unit.parent,unit))return;
      unit=unit.parent;
    }
    var container=unit.parent,opening='';
    if(container.name==='p'){
      if(!onlyChild(container,unit)){
        warnings.push('Inline article image left unchanged to preserve paragraph: '+attr(n.tag,'src'));return;
      }
      opening=container.tag.replace(/^<p\b/i,'<figure');
      edits.push({start:container.start,end:container.end,text:figure(source.slice(unit.start,unit.end),imageCaption(n),opening)});
    }else if(container===root||/^(article|section|main|div|body)$/.test(container.name)){
      edits.push({start:unit.start,end:unit.end,text:figure(source.slice(unit.start,unit.end),imageCaption(n))});
    }else{
      warnings.push('Article image in complex markup left unchanged: '+attr(n.tag,'src'));
    }
  });
  edits.sort(function(a,b){return b.start-a.start;});
  var output=source,limit=source.length;
  edits.forEach(function(e){if(e.end<=limit){output=output.slice(0,e.start)+e.text+output.slice(e.end);limit=e.start;}});
  return output;
}

/** Verify dimensions for the exact uploaded or WordPress-generated image variant. */
function glb_normalizeImages_(html) {
  var settings=ce_w6WpSettings_();
  var base=String(settings.site||'').replace(/\/$/,'');
  var warnings=[], cache={}, imageIndex=0;
  function attribute(tag,name) {
    var match=new RegExp('\\s'+name+'\\s*=\\s*(?:"([^"]*)"|\\x27([^\\x27]*)\\x27|([^\\s>]+))','i').exec(tag);
    return match?(match[1]!==undefined?match[1]:match[2]!==undefined?match[2]:match[3]):'';
  }
  function setAttribute(tag,name,value) {
    var pattern=new RegExp('\\s+'+name+'\\s*=\\s*(?:"[^"]*"|\\x27[^\\x27]*\\x27|[^\\s>]+)','i');
    var addition=' '+name+'="'+String(value).replace(/"/g,'&quot;')+'"';
    return pattern.test(tag)?tag.replace(pattern,addition):tag.replace(/\/?>$/,function(end){return addition+end;});
  }
  function pathOf(url) {
    try {
      var p=String(url||'').replace(/&amp;/g,'&').split(/[?#]/)[0].replace(/^https?:\/\/[^/]+/i,'');
      return decodeURIComponent(p);
    }catch(e){return '';}
  }
  function dimensions(url) {
    var path=pathOf(url);
    if(Object.prototype.hasOwnProperty.call(cache,path))return cache[path];
    cache[path]=null;
    if(!/^\/wp-content\/uploads\//i.test(path))return null;
    var name=path.split('/').pop();
    var search=name.replace(/\.[^.]+$/,'').replace(/-\d+x\d+$/,'');
    var endpoint=base+'/wp-json/wp/v2/media?search='+encodeURIComponent(search)+
      '&per_page=50&_fields='+encodeURIComponent('id,source_url,media_details');
    try {
      var response=UrlFetchApp.fetch(endpoint,{method:'get',
        headers:{Authorization:settings.authorization,Accept:'application/json'},
        muteHttpExceptions:true});
      if(response.getResponseCode()!==200)throw Error('HTTP '+response.getResponseCode());
      var records=JSON.parse(response.getContentText());
      if(!Array.isArray(records))throw Error('Unexpected media response');
      for(var i=0;i<records.length;i++){
        var r=records[i],d=r.media_details||{},sizes=d.sizes||{};
        var variants=[{source_url:r.source_url,width:d.width,height:d.height}];
        Object.keys(sizes).forEach(function(k){variants.push(sizes[k]);});
        for(var j=0;j<variants.length;j++){
          var v=variants[j];
          if(v&&pathOf(v.source_url)===path&&Number(v.width)>0&&Number(v.height)>0)
            return cache[path]={width:Number(v.width),height:Number(v.height)};
        }
      }
    }catch(err){warnings.push('WordPress media lookup '+name+': '+String(err.message||err));}
    return null;
  }
  var output=glb_prepareArticleFigures_(html,warnings).replace(/<img\b[^>]*>/gi,function(tag){
    var url=attribute(tag,'src');
    if(!url)return tag;
    var isBio=/David_Allen\.jpg/i.test(url);
    if(!isBio)imageIndex++;
    var actual=isBio?null:dimensions(url);
    if(actual){
      tag=setAttribute(tag,'width',actual.width);
      tag=setAttribute(tag,'height',actual.height);
    }else if(!isBio){
      warnings.push('Unverified dimensions: '+url);
    }
    // Conservative: first article image is eager; other content images are deferred.
    // The WordPress template controls whether a featured image is the real LCP.
    tag=setAttribute(tag,'loading',!isBio&&imageIndex===1?'eager':'lazy');
    tag=setAttribute(tag,'decoding','async');
    if(/^https?:\/\/(?:www\.)?abbeyfloorcare\.co\.uk\//i.test(url))
      tag=setAttribute(tag,'src',url.replace(/^https?:\/\/(?:www\.)?abbeyfloorcare\.co\.uk/i,'https://www.abbeyfloorcare.co.uk'));
    return tag;
  });
  // Keep each caption background exactly as wide as its displayed image.
  // Never stretch a small source file merely to fill the default 700px figure.
  output=output.replace(/<figure\b[^>]*>[\s\S]*?<\/figure\s*>/gi,function(figure){
    var opening=/^<figure\b[^>]*>/i.exec(figure);
    var imageTags=figure.match(/<img\b[^>]*>/gi)||[];
    if(!opening||imageTags.length!==1)return figure;
    var img=imageTags[0],verifiedWidth=Number(attribute(img,'width'));
    var figureSrc=attribute(img,'src');
    if(!/^(?:(?:https?:)?\/\/(?:www\.)?abbeyfloorcare\.co\.uk)?\/wp-content\/uploads\//i.test(figureSrc)||/\/David_Allen\.jpg(?:[?#]|$)/i.test(figureSrc))return figure;
    var hasVerified=!!(verifiedWidth>0&&verifiedWidth<=30000&&dimensions(attribute(img,'src')));
    // Preserve an explicit, bounded pixel width; never upscale beyond verified source dimensions.
    var existingStyle=attribute(opening[0],'style');
    var widthMatch=/(?:^|;)\s*width\s*:\s*(\d+(?:\.\d+)?)px\s*(?:;|$)/i.exec(existingStyle);
    var preferred=widthMatch?Number(widthMatch[1]):700;
    if(!Number.isFinite(preferred)||preferred<=0||preferred>1600)preferred=700;
    var frameWidth=hasVerified?Math.min(preferred,verifiedWidth)+'px':(widthMatch?preferred+'px':'fit-content');
    function mergeStyle(tag,rules) {
      var old=attribute(tag,'style'), parts=old?old.split(';'):[];
      var keep=parts.filter(function(part){
        var k=String(part).split(':')[0].trim().toLowerCase();
        return k&&!Object.prototype.hasOwnProperty.call(rules,k);
      });
      Object.keys(rules).forEach(function(k){keep.push(k+':'+rules[k]);});
      return setAttribute(tag,'style',keep.join(';')+';');
    }
    function addClasses(tag,required) {
      var current=attribute(tag,'class').split(/\s+/).filter(Boolean);
      required.forEach(function(c){if(current.indexOf(c)===-1)current.push(c);});
      return setAttribute(tag,'class',current.join(' '));
    }
    var required=['wp-caption'];
    if(!/\balign(?:left|right|center|none|wide|full)\b/i.test(attribute(opening[0],'class')))required.push('aligncenter');
    var open=mergeStyle(addClasses(opening[0],required),{'width':frameWidth,'max-width':'100%','box-sizing':'border-box'});
    figure=open+figure.slice(opening[0].length);
    // The figure and its image share one rendered width, including on mobile.
    var changedImg=mergeStyle(img,hasVerified?
      {'display':'block','width':'100%','max-width':'100%','height':'auto'}:
      {'display':'block','width':'auto','max-width':'100%','height':'auto'});
    figure=figure.replace(img,changedImg);
    figure=figure.replace(/<figcaption\b[^>]*>/i,function(caption){
      return mergeStyle(addClasses(caption,['wp-caption-text']),{'display':'block','width':'100%','max-width':'100%','box-sizing':'border-box'});
    });
    return figure;
  });
  return {html:output,warnings:warnings};
}


function glb_runSol(postId, operatorSolOnly){
 var id=String(postId||''),q=glb_queueState_(id),state=String(q.values[4]||'');
 if(operatorSolOnly){
  // Explicit Sol-only button can regenerate an existing Sol article, but it
  // cannot run CI, bypass missing CI evidence, or resume an uncertain in-flight call.
  if(!String(q.values[5]||'').trim())
   return {success:false,message:'Sol Only requires a recorded completed Content Intelligence run. CI has not been recorded for this Post ID.'};
  if(/RUNNING/.test(state))
   return {success:false,message:'A stage is marked RUNNING; inspect it before any paid Sol-only call.'};
  if(/^(CI REVIEW|CI FAILED)$/.test(state))
   return {success:false,message:'Content Intelligence is marked for review; resolve it before Sol Only.'};
 }else{
  if(state==='SOL DONE'||state==='SOL REVIEW')return {success:true,skipped:true,status:state};
  if(state!=='CI DONE')throw Error('Sol requires successful CI; current status '+state);
 }
 var a=glb_lookup_(id);
 if(Number(q.values[1])!==a.row)throw Error('Posts row changed for '+id);
 var built=glb_buildSolPrompt_(a); // preflight before creating an uncertain paid request
 glb_mark_(id,'SOL RUNNING','Single GPT-6.1 Sol request reserved; do not automatically retry if interrupted.',undefined);
 var res;
 try{
  res=bc_sendPromptViaOpenAI(built.prompt,16000,'gpt-6.1-sol');
  if(!res||!res.success||res.truncated||!String(res.text||'').trim())throw Error('Sol returned no complete article');
  var html=glb_publishFragment_(glb_appendAuthorCta_(String(res.text).replace(/^\s*```(?:html)?\s*/i,'').replace(/\s*```\s*$/,'').trim()));
  html=glb_canonicalAbbeyUrls_(html);
  var imageResult=glb_normalizeImages_(html);
  html=imageResult.html;

  if(html.length>48000||!/<h[12]\b/i.test(html)||!/<p\b/i.test(html))throw Error('Sol returned invalid or oversized HTML');
  if(/\brising[\s-]+damp\b/i.test(html.replace(/<[^>]*>/g,' ')))throw Error('Prohibited moisture wording detected');
  var sourceMedia=a.type==='Case Study'?glb_sourceMedia_(built.media):null;
  var audit=a.type==='Case Study'?glse_mediaCheck_(html.replace(/<div class="abbey-bio-box"[\s\S]*?(?=<footer class="abbey-article-cta")/i,''),{images:sourceMedia.images}):null;
  if(audit)audit.missingSourceVideos=glb_videoRetention_(html,sourceMedia.videos);
  var issues=!!((audit&&(audit.missingProjectEvidence.length||audit.unexpected.length||audit.missingSourceVideos.length))||imageResult.warnings.length);
  // Save a recoverable draft before replacing the production New HTML cell.
  var ss=SpreadsheetApp.getActiveSpreadsheet(),out=ss.getSheetByName('Google Love Production Drafts');
  if(!out){out=ss.insertSheet('Google Love Production Drafts');out.appendRow(['Post ID','Posts row','UTC','HTML','Model','Cost USD','Media audit JSON','Prior New HTML']);out.setFrozenRows(1);}
  var target=glb_posts_(),col=glb_col_(target,'New HTML',false);
  var prior=String(target.getRange(a.row,col).getValue()||'');
  out.appendRow([id,a.row,glb_utc_(),html,'gpt-6.1-sol',Number(res.cost)||0,JSON.stringify({mediaAudit:audit,imageWarnings:imageResult.warnings}),prior]);
  // The draft is retained, but previous New HTML is never replaced on link failure.
  // W1.5D_Sol selects and inserts links in Sol's finished H2 sections.
  // The recoverable unlinked draft was saved above before any new API call.
  var linked=glb_runW15DSol_(a,html);
  html=glb_canonicalAbbeyUrls_(linked.html);
  if(html.length>48000)throw Error('W1.5D_Sol linked output too large; draft preserved.');
  target.getRange(a.row,col).setValue(html);
  var date=glb_stamp_(a.row,GLB_SOL_HEADER);
  q.sh.getRange(q.row,7).setValue(date);
  glb_mark_(id,issues?'SOL REVIEW':'SOL DONE',issues?'Article generated; review media or image-dimension warnings in production drafts.':'Article generated; W1.5D_Sol links verified and saved to posts New HTML.',Number(res.cost)||0,'SOL');
  return {success:true,status:issues?'SOL REVIEW':'SOL DONE',cost:Number(res.cost)||0};
 }catch(err){
  glb_mark_(id,'SOL REVIEW',String(err.message||err)+' — do not auto-repeat paid request.',Number(res&&res.cost)||0,'SOL');
  return {success:false,message:String(err.message||err)};
 }
}
/**
 * Explicit Sol-only action. Never invokes Content Intelligence or resets its
 * completion stamp/cost. The operator selects exactly one paid Sol call per ID.
 * W5/W5C remain separate actions outside this mode.
 */
function glb_runSolOnly(postId){
 var id=String(postId||'').trim();
 if(!/^\d+$/.test(id))return {success:false,message:'Invalid Post ID'};
 var a=glb_lookup_(id),q=glb_queueState_(id);
 if(Number(q.values[1])!==a.row)
  return {success:false,message:'Posts row changed for '+id};
 return glb_runSol(id,true);
}

function glb_openSidebar(){
 glb_setup_();
 SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutputFromFile('glb_BatchSidebar').setTitle('Content Intelligence → Google Love Sol'));
}

/** Direct operator-selected batch: no queue setup, retry decisions or state gating.
 * Processes each supplied ID once per click. Existing stages are not changed.
 */
function glb_runDirectPost(postId,phase){
 var a=glb_lookup_(String(postId));
 if(phase==='CI'){
  glb_mark_(a.id,'CI RUNNING','Content Intelligence running');
  var ci=runMasterContentIntelligenceBatchRow(a.row,a.material);
  if(!ci||!ci.success){glb_mark_(a.id,'CI REVIEW',String(ci&&ci.message||'CI failed'));return {success:false,message:String(ci&&ci.message||'CI failed')};}
  var sh=glb_posts_();
  if(a.type==='Case Study'){
   var h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0],ix=h.indexOf('Evidence Status');
   if(ix<0||String(sh.getRange(a.row,ix+1).getDisplayValue()).indexOf('SOURCE-QUOTED | sha256:')!==0)
    return {success:false,message:'Case-study evidence extraction was not completed'};
  }
  var stamp=glb_utc_(),q=glb_queueState_(a.id);
  q.sh.getRange(q.row,6).setValue(stamp);
  glb_mark_(a.id,'CI DONE','Content Intelligence completed',Number(ci.cost||0),'CI');
  return {success:true,stage:'CI DONE'};
 }
 if(phase==='SOL'){
  // Allow user-directed execution after CI completes, irrespective of older queue status.
  var state=glb_queueState_(a.id),current=String(state.values[4]||'');
  if(current!=='CI DONE')return {success:false,message:'Content Intelligence has not completed for this run'};
  return glb_runSol(a.id);
 }
 return {success:false,message:'Unknown phase'};
}


/** Run the original W5/W5C on the exact selected Post ID.
 * The legacy stages use the active row; set and verify it for each call.
 */
function glb_runSeoStage(postId,phase){
 var a=glb_lookup_(String(postId)),sh=glb_posts_(),ss=SpreadsheetApp.getActiveSpreadsheet();
 if(phase!=='W5'&&phase!=='W5C')throw Error('Unknown SEO stage '+phase);
 var q=glb_queueState_(a.id);
 var state=String(q.values[4]||'');
 if(phase==='W5'&&!/^(SOL DONE|SOL REVIEW)$/.test(state))
  return {success:false,message:'W5 requires generated Sol HTML; queue state '+state};
 if(phase==='W5'&&state==='SOL REVIEW'&&/^LINK AUDIT FAILED:/.test(String(q.values[9]||'')))
  return {success:false,message:'W5 stopped: Google Love internal-link audit failed; review the saved Sol draft before proceeding.'};
 if(phase==='W5C'&&state!=='W5 DONE')
  return {success:false,message:'W5C requires W5 DONE; queue state '+state};
 var headings=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
 var htmlCol=headings.indexOf('New HTML')+1;
 if(!htmlCol||!String(sh.getRange(a.row,htmlCol).getValue()||'').trim())
  return {success:false,message:'New HTML missing for '+a.id};
 // Avoid relying on whichever row the operator last selected in the browser.
 ss.setActiveSheet(sh);
 sh.setActiveRange(sh.getRange(a.row,1));
 if(String(sh.getRange(a.row,4).getDisplayValue()).trim()!==a.id||
    sh.getActiveRange().getRow()!==a.row)throw Error('Could not select correct Post ID row');
 glb_mark_(a.id,phase+' RUNNING',phase+' running on posts row '+a.row);
 try{
  var result=phase==='W5'?bc_runW5Automated():generateSchemaForActiveRow();
  if(!result||!result.success)throw Error(String(result&&result.message||phase+' failed'));
  if(phase==='W5'){
   var h=headings.indexOf('New H1')+1,d=headings.indexOf('New Meta Description')+1;
   if(!h||!d||!String(sh.getRange(a.row,h).getDisplayValue()).trim()||
     !String(sh.getRange(a.row,d).getDisplayValue()).trim())
    throw Error('W5 reported success but H1/Meta was not saved');
  }else{
   if(!String(sh.getRange(a.row,92).getValue()||'').includes('application/ld+json'))
    throw Error('W5C reported success but schema was not saved');
  }
  glb_mark_(a.id,phase==='W5'?'W5 DONE':'READY FOR IMAGE / W6',
    phase==='W5'?'H1 and meta generated.':'Schema generated. Check featured image, then run W6.',
    Number(result.cost||0));
  return {success:true,status:phase==='W5'?'W5 DONE':'READY FOR IMAGE / W6',message:result.message||''};
 }catch(e){
  glb_mark_(a.id,phase+' REVIEW',String(e.message||e)+' — verify stage output before repeating.');
  return {success:false,message:String(e.message||e)};
 }
}
