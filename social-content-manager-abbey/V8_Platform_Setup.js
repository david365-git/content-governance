/** Extend only existing platform list validation, leaving other columns untouched. */
function scm_v8PlatformValidation_(){
 const props=PropertiesService.getScriptProperties();
 if(props.getProperty('SCM_LINKEDIN_VALIDATION_V8')==='YES')return;
 const book=scm_book_();
 const targets=['Social Posts Queue','Image Processing','Image Settings','Publishing Schedule','Publication Log','Ready to Publish','Published Posts'];
 for(const name of targets){
  const sheet=book.getSheetByName(name);if(!sheet||!sheet.getLastColumn())continue;
  const keys=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0],col=keys.indexOf('Platform')+1;
  if(!col||sheet.getMaxRows()<2)continue;
  const range=sheet.getRange(2,col,sheet.getMaxRows()-1,1),rules=range.getDataValidations();
  let changed=false;
  for(let i=0;i<rules.length;i++){
   const rule=rules[i][0];if(!rule)continue;
   if(rule.getCriteriaType()===SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST){
    const args=rule.getCriteriaValues(),values=args[0];
    if(!values.includes('LINKEDIN')){rules[i][0]=rule.copy().requireValueInList([...values,'LINKEDIN'],args[1]!==false).build();changed=true;}
   }else if(rule.getCriteriaType()===SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE){
    const values=rule.getCriteriaValues()[0].getValues().flat().map(String);
    if(!values.includes('LINKEDIN'))throw Error('Platform validation in '+name+' uses a source range; add LINKEDIN to that range before preparing.');
   }
  }
  if(changed)range.setDataValidations(rules);
 }
 props.setProperty('SCM_LINKEDIN_VALIDATION_V8','YES');
}
/** Verified UI topics only. Original alt text, not caption or invented visual evidence. */
function scm_pinPublishingDetails_(id){
 const p=scm_rows_(SCM.queue).rows.find(r=>String(r.item['Social Post ID'])===String(id))?.item;
 if(!p)return {pinTopics:[],pinAlt:''};
 const a=scm_rows_(SCM.articles).rows.find(r=>String(r.item['Article Post ID'])===String(p['Article Post ID']))?.item;
 const im=scm_rows_(SCM.images).rows.find(r=>String(r.item['Opportunity ID'])===String(p['Opportunity ID']))?.item;
 const stone=String(a?.['Stone Type']||''),title=String(a?.Title||''),angle=String(im?.['Distinct Post Angle']||'');
 const topics=[];
 if(/tile|floor|limestone|marble|travertine|slate|terrazzo|quarry|terracotta|porcelain|ceramic|victorian|minton/i.test(stone+' '+title))topics.push('Floor Tile');
 if(/stone|limestone|marble|travertine|slate|granite|sandstone/i.test(stone+' '+title))topics.push('Stone');
 if(/clean|soil|dirt|maintenance|mop/i.test(title+' '+angle))topics.push('Floor Cleaners');
 const source=String(p['Original Image URL']||'');
 const tag=scm_imageTags_(a?.['Finished HTML']||'').find(x=>x.url===source);
 return {pinTopics:topics,pinAlt:tag?scm_plainText_(tag.alt):''};
}
