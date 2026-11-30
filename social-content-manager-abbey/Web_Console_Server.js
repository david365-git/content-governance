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
  const titles=new Map(articles.map(a=>[String(a['Article Post ID']),String(a.Title||'')]));
  const posts=queue.filter(p=>p['Social Post ID']).map(p=>{
    const id=String(p['Social Post ID']), status=String(p['Publication Status']||''), review=reviews.get(id);
    return {id,articleId:String(p['Article Post ID']),title:titles.get(String(p['Article Post ID']))||'',platform:String(p.Platform),date:scm_validDate_(p['Scheduled Date']),time:String(p['Scheduled Time (UK)'] instanceof Date?Utilities.formatDate(p['Scheduled Time (UK)'],'Europe/London','HH:mm'):p['Scheduled Time (UK)']||''),status,approval:String(p.Approval),image:String(p['Prepared JPG URL']||''),quality:String(review?.Status||'NOT REVIEWED'),canRecord:scm_manualCanRecord_(p),published:String(p['Published UTC']||''),url:String(p['Platform Post ID']||'')};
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
