// Strict source date shape validation for Calendar Bridge imports.
// All-day end dates are EXCLUSIVE (per RFC 5545 and Google Calendar).
(function(root){
'use strict';
const day=/^\d{4}-\d{2}-\d{2}$/;
const instant=/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/;
function validDay(s){
 if(typeof s!=='string'||!day.test(s))return false;
 const d=new Date(s+'T00:00:00.000Z');
 return Number.isFinite(d.getTime())&&d.toISOString().slice(0,10)===s;
}
function kind(source){
 if(!source||!source.summary?.trim()||!source.uid||
    typeof source.start!=='string'||typeof source.end!=='string')
    throw Error('Invalid source event');
 const a=source.start,b=source.end;
 if(validDay(a)&&validDay(b)&&b>a)return 'all-day';
 if(instant.test(a)&&instant.test(b)&&
    Number.isFinite(Date.parse(a))&&Number.isFinite(Date.parse(b))&&
    b>a)return 'timed';
 throw Error('Invalid event: mismatched timed/all-day event range');
}
function googleTimeField(s){
 if(validDay(s))return {date:s};
 if(instant.test(s)&&Number.isFinite(Date.parse(s)))return {dateTime:s};
 throw Error('Invalid Calendar event time');
}
function normalizeGoogleField(field){
 if(field?.date!==undefined&&field?.dateTime===undefined&&validDay(field.date))
    return field.date;
 if(field?.dateTime!==undefined&&field?.date===undefined&&
    Number.isFinite(Date.parse(field.dateTime)))
    return new Date(field.dateTime).toISOString();
 return null;
}
const api={kind,googleTimeField,normalizeGoogleField,validDay};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeEventShape=api;
})(typeof window!=='undefined'?window:globalThis);
