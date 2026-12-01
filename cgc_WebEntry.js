/** Web app entry point. Verify no existing doGet before deployment. */
function doGet(e) {
  var id=e&&e.parameter&&e.parameter.edit;
  if(id){if(!/^\d+$/.test(id))throw Error('Invalid Post ID');return cgcEditorOutput_(id,false);}
  return cgcOpenConsole();
}
