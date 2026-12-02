/** Web app entry point and browser tab identity. */
function cgcTab_(output,kind,id) {
  var tabs={
    governance:{title:'Governance',label:'G',colour:'163b65'},
    editor:{title:'HTML',label:'H',colour:'7030a0'},
    featured:{title:'FI',label:'FI',colour:'805400'},
    w2c:{title:'W2C + Azon',label:'W2',colour:'245da8'},
    w6:{title:'W6',label:'W6',colour:'364152'}
  };
  var tab=tabs[kind],title=tab.title+(id?' – '+id:' – Abbey');
  output.setTitle(title);
  // Optional first-party HTTPS PNG overrides via script properties.
  var custom=PropertiesService.getScriptProperties().getProperty('CGC_FAVICON_'+kind.toUpperCase());
  var url=custom||('https://placehold.co/64x64/'+tab.colour+'/ffffff/png?text='+encodeURIComponent(tab.label));
  try{output.setFaviconUrl(url);}catch(e){Logger.log('Favicon could not be set for '+kind+': '+e.message);}
  return output;
}
function doGet(e) {
  var id=e&&e.parameter&&e.parameter.edit;
  if(id){if(!/^\d+$/.test(id))throw Error('Invalid Post ID');return cgcTab_(cgcEditorOutput_(id,false),'editor',id);}
  var fi=e&&e.parameter&&e.parameter.fi;
  if(fi){if(!/^\d+$/.test(fi))throw Error('Invalid Post ID');return cgcTab_(cgcFiOutput_(fi),'featured',fi);}
  var w2c=e&&e.parameter&&e.parameter.w2c;
  if(w2c){if(!/^\d+$/.test(w2c))throw Error('Invalid Post ID');return cgcTab_(cgcW2COutput_(w2c),'w2c',w2c);}
  var w6=e&&e.parameter&&e.parameter.w6;
  if(w6){if(!/^\d+$/.test(w6))throw Error('Invalid Post ID');return cgcTab_(cgcW6Output_(w6),'w6',w6);}
  return cgcTab_(cgcOpenConsole(),'governance','');
}
