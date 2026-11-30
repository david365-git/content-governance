/** Private owner-only web console. Deploy as user accessing, only myself. */
function doGet() {
  scm_webGuard_();
  return HtmlService.createHtmlOutputFromFile('Web_Console').setTitle('Abbey Social Content Manager');
}
function scm_webGuard_() {
  const active=String(Session.getActiveUser().getEmail()||'').toLowerCase();
  const effective=String(Session.getEffectiveUser().getEmail()||'').toLowerCase();
  if(!active||active!==effective)throw Error('Access denied. Deploy as the accessing user, with access restricted to yourself.');
  scm_checkSetup();
}
function scm_webSnapshot() {
  scm_webGuard_();
  const articles=scm_rows_(SCM.articles).rows.map(r=>r.item);
  const images=scm_rows_(SCM.images).rows.map(r=>r.item);
  const queue=scm_rows_(SCM.queue).rows.map(r=>r.item);
  const reviews=new Map(scm_reviewRows_().rows.map(r=>[String(r.item['Social Post ID']),r.item]));
  const jobs=new Map(scm_rows_('Image Processing').rows.map(r=>[String(r.item['Opportunity ID'])+'|'+String(r.item.Platform||'GBP'),r.item]));
  const titles=new Map(articles.map(a=>[String(a['Article Post ID']),String(a.Title||'')]));
  const posts=queue.filter(p=>p['Social Post ID']).map(p=>{
    const id=String(p['Social Post ID']), status=String(p['Publication Status']||''), review=reviews.get(id);
    const job=jobs.get(String(p['Opportunity ID'])+'|'+String(p.Platform));
    const imageReady=/^https:\/\/www\.abbeyfloorcare\.co\.uk\/wp-content\/uploads\/abbey-social-temp\/social-[a-f0-9]{64}\.jpg$/i.test(String(p['Prepared JPG URL']||''));
    const quality=String(review?.Status||'NOT REVIEWED');
    const qualityCurrent=quality==='APPLIED' && String(review['Suggested Draft']||'').trim()===String(p['Draft Text']||'').trim() && (String(p.Platform)!=='PINTEREST'||String(review['Suggested Pin Title']||'').trim()===String(p['Pinterest Pin Title']||'').trim());
    return {imageState:imageReady?'READY':String(job?.['Processing Status']||'')==='FAILED'?'FAILED':'PENDING',qualityCurrent,reviewReason:String(review?.Notes||'').slice(0,400),lastError:String(p['Last Error']||job?.['Last Error']||'').slice(0,250),id,articleId:String(p['Article Post ID']),title:titles.get(String(p['Article Post ID']))||'',platform:String(p.Platform),date:scm_validDate_(p['Scheduled Date']),time:String(p['Scheduled Time (UK)'] instanceof Date?Utilities.formatDate(p['Scheduled Time (UK)'],'Europe/London','HH:mm'):p['Scheduled Time (UK)']||''),status,approval:String(p.Approval),image:String(p['Prepared JPG URL']||''),quality:String(review?.Status||'NOT REVIEWED'),canRecord:scm_manualCanRecord_(p),published:String(p['Published UTC']||''),url:String(p['Platform Post ID']||'')};
  });
  return {articles:articles.filter(a=>a['Article Post ID']).map(a=>{
    const id=String(a['Article Post ID']), own=posts.filter(p=>p.articleId===id);
    return {id,title:String(a.Title||''),url:String(a['Article URL']||''),stone:String(a['Stone Type']||''),locality:String(a.Locality||''),images:images.filter(i=>String(i['Article Post ID'])===id&&i.Decision==='GENERATE').length,posts:own.length,published:own.filter(p=>p.status==='PUBLISHED').length};
  }),posts,automatic:false};
}
function scm_webPost(id) {
  scm_webGuard_();
  return scm_manualGetPost(String(id));
}
function scm_webDownload(id) {
  scm_webGuard_();
  return scm_manualDownloadJpg(String(id));
}
function scm_webRecord(id,url) {
  scm_webGuard_();
  return scm_manualMarkPublished(String(id),String(url||''));
}
function scm_webAction(action) {
  scm_webGuard_();
  const actions={discover:scm_scanAllArticles,plan:scm_batchPlanGBP,build:scm_buildManualPublishing,review:scm_socialImprove,gbp:scm_autoGBPAdvance};
  if(!Object.prototype.hasOwnProperty.call(actions,action))throw Error('Unknown action');
  return scm_formatNoticeResult_(actions[action]());
}

/** Individual bounded stages. Browser chains stages; no publishing or trigger changes. */
function scm_webPreparationStage(stage) {
  scm_webGuard_();
  const allowed=['discover','plan','gbpApply','gbpReview','build','socialReview','images','refresh'];
  if(!allowed.includes(stage))throw Error('Invalid preparation stage');
  if(stage==='build'){const r=scm_buildManualPublishing();if(r.status==='BUSY')throw Error('Another processing operation is running. Retry later.');return scm_formatNoticeResult_(r);}
  if(stage==='socialReview')return scm_formatNoticeResult_(scm_socialImprove());
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('Another processing operation is running. Retry later.');
  try {
    const tasks={discover:scm_scanAllArticles,plan:scm_batchPlanGBP,gbpApply:scm_autoPromoteAIPassed_,gbpReview:scm_generateReviewedAIPreviews,images:scm_autoPrepareQueuedImages,refresh:scm_manualRefreshViews_};
    const result=tasks[stage]();
    return scm_formatNoticeResult_(result);
  } finally {lock.releaseLock();}
}
