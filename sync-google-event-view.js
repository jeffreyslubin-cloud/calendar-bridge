// Verified Google Calendar backup projection. Preserve cancellation exceptions
// in downloadable JSON, but exclude them from active appointment matching.
// Google includes cancelled recurring instances with showDeleted=false.
(function(root){
'use strict';
function active(events) {
  if(!Array.isArray(events))throw Error('Invalid Google Calendar event collection');
  const output=[];
  for(const event of events) {
    if(!event||typeof event.id!=='string'||!event.id)
      throw Error('Invalid Google Calendar event identity');
    if(event.status==='cancelled') {
      if(!event.recurringEventId||!event.originalStartTime)
        throw Error('Unrecognized cancelled Google event; refusing to ignore');
      continue;
    }
    output.push(event);
  }
  return output;
}
function noActiveRecurrences(events) {
  if(active(events).some(e=>e.recurrence||e.recurringEventId))
    throw Error('Active recurring Google appointment requires separate review');
  return true;
}
const api={active,noActiveRecurrences};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeGoogleEventView=api;
})(typeof window!=='undefined'?window:globalThis);
