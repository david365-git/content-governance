function cgcAzonSheet_(){
 var sh=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('CGC_SPREADSHEET_ID')).getSheetByName('azon');
 if(!sh)throw Error('Azon sheet missing.');
 var h=sh.getRange(1,7,1,5).getDisplayValues()[0];
 if(h.join('|')!=='stone|prod-name|img-link|aff-link|azon-url')throw Error('Unexpected Azon catalogue headers.');
 return sh;
}
function cgcAzonValid_(p){return !!p.name&&/^https:\/\/[^\/\s]+\/\S+$/i.test(p.image)&&/^https:\/\/(?:amzn\.to|(?:www\.)?amazon\.co\.uk|(?:www\.)?amazon\.com|link\.amazon)\/\S+$/i.test(p.affiliate);}
function cgcAzonCatalog_(){
 var sh=cgcAzonSheet_(),rows=sh.getRange(2,7,Math.max(1,sh.getLastRow()-1),5).getDisplayValues(),seen=Object.create(null),products=[];
 rows.forEach(function(v,i){if(!v.some(Boolean))return;var p={id:i+2,category:v[0],name:v[1],image:v[2],affiliate:v[3],url:v[4],revision:cgcEditorHash_(JSON.stringify(v))};p.valid=cgcAzonValid_(p);products.push(p);var k=p.name.trim().toLowerCase();if(seen[k]){p.valid=false;seen[k].valid=false;}else seen[k]=p;});
 return products;
}
function cgcAzonCatalog(id){var c=cgcEditorCell_(id),sh=cgcAzonSheet_(),stone=c.cell.getSheet().getRange(c.cell.getRow(),7).getDisplayValue(),stones=sh.getRange('A2').getDataValidation();var options=[];if(stones){var args=stones.getCriteriaValues();if(stones.getCriteriaType()===SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST)options=args[0];else if(stones.getCriteriaType()===SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE)options=args[0].getDisplayValues().reduce(function(a,v){return a.concat(v);},[]);}return {products:cgcAzonCatalog_(),title:c.title,stone:stone,stones:options.filter(String)};}
function cgcAzonSaveProduct(id,product){
 cgcEditorCell_(id);
 if(!product||typeof product!=='object')throw Error('Missing product details.');
 var keys=['category','name','image','affiliate','url'],v=keys.map(function(k){var x=String(product[k]||'').trim();if(x.length>2000||/^[=+@-]/.test(x)||/[\r\n]/.test(x))throw Error('Invalid '+k);return x;});
 if(!v[0]||!cgcAzonValid_({name:v[1],image:v[2],affiliate:v[3]})||(v[4]&&!/^https:\/\/(?:www\.)?amazon\.co\.uk\/\S+$/i.test(v[4])))throw Error('Enter category, product name, HTTPS image URL, Amazon affiliate link and optional Amazon UK product URL.');
 var lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  var sh=cgcAzonSheet_(),catalog=cgcAzonCatalog_(),row=Number(product.id||0);
  if(catalog.some(function(p){return p.id!==row&&p.name.trim().toLowerCase()===v[1].toLowerCase();}))throw Error('Another catalogue row has that product name.');
  if(row){var current=catalog.find(function(p){return p.id===row;});if(!current||current.revision!==product.revision)throw Error('Product changed. Refresh before editing.');}
  else{row=sh.getLastRow()+1;if(row>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),1);}
  var range=sh.getRange(row,7,1,5);if(range.getFormulas()[0].some(Boolean))throw Error('Product contains formulas. Edit those in the sheet.');
  range.setValues([v]);SpreadsheetApp.flush();
  return {products:cgcAzonCatalog_(),message:'Product saved in Azon row '+row+'.'};
 }finally{lock.releaseLock();}
}
function cgcAzonGenerate(id,items,intro){
 cgcEditorCell_(id);
 if(!Array.isArray(items)||items.length!==3||new Set(items.map(function(x){return String(x.id);})).size!==3)throw Error('Select three different products.');
 if(typeof intro!=='string'||!intro.trim()||intro.length>500)throw Error('Enter introductory text (maximum 500 characters).');
 var catalog=cgcAzonCatalog_(),chosen=items.map(function(item){var p=catalog.find(function(x){return String(x.id)===String(item.id);});if(!p||!p.valid||p.revision!==item.revision)throw Error('Product changed or invalid; refresh catalogue.');return p;});
 var data=[[]].concat(chosen.map(function(p){var v=[];v[7]=p.name;v[8]=p.image;v[9]=p.affiliate;return v;}));
 var html=azonBuildProductHTML_(chosen.map(function(p){return p.name;}),intro.trim(),data);
 if(!html||html.indexOf('ERROR:')===0)throw Error(html||'Generation failed');
 return {html:html};
}
function cgcW2CLoadSavedCT(id,revision){var c=cgcFiContext_(id,false);if(!revision||cgcW2CRevision_(c)!==revision)throw Error('Article changed; reload FL before loading saved CT.');return {html:String(c.sh.getRange(c.a.row,98).getValue()||'')};}
