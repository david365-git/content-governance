/** Web app entry point. Verify no existing doGet before deployment. */
function doGet(e) {
  var id=e&&e.parameter&&e.parameter.edit;
  if(id){if(!/^\d+$/.test(id))throw Error('Invalid Post ID');return cgcEditorOutput_(id,false);}
  var fi=e&&e.parameter&&e.parameter.fi;
  if(fi){if(!/^\d+$/.test(fi))throw Error('Invalid Post ID');return cgcFiOutput_(fi);}
  return cgcOpenConsole();
}
