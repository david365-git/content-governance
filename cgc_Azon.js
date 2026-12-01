function cgcAzonCatalog_(){
 var ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('CGC_SPREADSHEET_ID')),sh=ss.getSheetByName('azon');
 if(!sh)throw Error('Azon sheet missing.');
 var rows=sh.getRange(1,7,sh.getLastRow(),4).getDisplayValues(),h=rows[0];
 if(h[0]!=='stone'||h[1]!=='prod-name'||h[2]!=='img-link'||h[3]!=='aff-link')throw Error('Unexpected Azon catalogue headers.');
 var products=[],seen={};
 rows.slice(1).forEach(function(v,i){var name=v[1].trim(),key=name.toLowerCase();if(!name)return;if(seen[key]){seen[key].duplicate=true;return;}var item={id:i+2,category:v[0],name:name,image:v[2].trim(),affiliate:v[3].trim(),duplicate:false};seen[key]=item;products.push(item);});
 return products.filter(function(p){return !p.duplicate&&/^https:\/\/[^\/\s]+\/.+/i.test(p.image)&&/^https:\/\/(?:amzn\.to|(?:www\.)?amazon\.co\.uk|(?:www\.)?amazon\.com)\/.+/i.test(p.affiliate);});
}
function cgcAzonCatalog(id){
 var c=cgcFiContext_(id,false);return {material:c.a.material,products:cgcAzonCatalog_().map(function(p){return {id:p.id,name:p.name,category:p.category,image:p.image};})};
}
function cgcAzonGenerate(id,ids,intro){
 cgcFiContext_(id,false);
 if(!Array.isArray(ids)||ids.length!==3||new Set(ids.map(String)).size!==3)throw Error('Select three different products.');
 if(typeof intro!=='string'||!intro.trim()||intro.length>500)throw Error('Enter introductory text (maximum 500 characters).');
 var catalog=cgcAzonCatalog_(),chosen=ids.map(function(id){var p=catalog.find(function(x){return String(x.id)===String(id);});if(!p)throw Error('Product unavailable; refresh catalogue.');return p;});
 var data=[[]].concat(chosen.map(function(p){var v=[];v[7]=p.name;v[8]=p.image;v[9]=p.affiliate;return v;}));
 var html=azonBuildProductHTML_(chosen.map(function(p){return p.name;}),intro.trim(),data);
 if(!html||html.indexOf('ERROR:')===0)throw Error(html||'Generation failed');
 return {html:html};
}
function cgcW2CLoadSavedCT(id,revision){
 var c=cgcFiContext_(id,false);
 if(!revision||cgcW2CRevision_(c)!==revision)throw Error('Article changed; reload FL before loading saved CT.');
 return {html:String(c.sh.getRange(c.a.row,98).getValue()||'')};
}
