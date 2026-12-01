/** Web app entry point. Verify no existing doGet before deployment. */
function doGet(e) {
  var id=e&&e.parameter&&e.parameter.edit;
  if(id){if(!/^\d+$/.test(id))throw Error('Invalid Post ID');return cgcEditorOutput_(id,false);}
  var fi=e&&e.parameter&&e.parameter.fi;
  if(fi){if(!/^\d+$/.test(fi))throw Error('Invalid Post ID');return cgcFiOutput_(fi);}
  var w2c=e&&e.parameter&&e.parameter.w2c;
  if(w2c){if(!/^\d+$/.test(w2c))throw Error('Invalid Post ID');return cgcW2COutput_(w2c);}
  var w6=e&&e.parameter&&e.parameter.w6;
  if(w6){if(!/^\d+$/.test(w6))throw Error('Invalid Post ID');return cgcW6Output_(w6);}
  return cgcOpenConsole();
}
