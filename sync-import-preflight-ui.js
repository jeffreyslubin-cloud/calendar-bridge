// Chrome popup read-only first-import review. This button cannot import.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const button=document.getElementById('syncImportPreflightButton');
const output=document.getElementById('syncImportPreflightStatus');
const calendarInput=document.getElementById('googleCalendarId');
if(!button||!output||!calendarInput)return;
async function outlookPreview(){
    const [tab]=await chrome.tabs.query({active:true,currentWindow:true});
    if(!tab?.id)throw Error('Open Outlook Calendar before reviewing import');
    const req={
        action:'exportCalendar',destination:'preview',
        timezone:document.getElementById('timezone').value,
        exportDays:Number(document.getElementById('exportDays').value),
        calendarName:document.getElementById('calendarName').value.trim()||null,
        includeDeclined:document.getElementById('includeDeclined').checked,
        includeOOO:document.getElementById('includeOOO').checked
    };
    return new Promise((resolve,reject)=>{
        chrome.tabs.sendMessage(tab.id,req,response=>{
            if(chrome.runtime.lastError||!response?.success||
               response.delivery!=='preview'||!response.ics)
                reject(Error(response?.error||'Outlook scan failed'));
            else resolve(response);
        });
    });
}
button.addEventListener('click',async()=>{
    button.disabled=true;
    output.textContent='Rechecking Outlook, Google Calendar and synchronization history…';
    try{
        const auth=await chrome.identity.getAuthToken({interactive:true});
        const token=typeof auth==='string'?auth:auth?.token;
        if(!token)throw Error('Google authorization unavailable');
        const getAccountId=async()=>{
            const r=await fetch(
                'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
                {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+token}});
            if(!r.ok)throw Error('Cannot verify Google account (HTTP '+r.status+')');
            return (await r.json()).id;
        };
        const store=window.CalendarBridgeDriveJournal.makeStore(
            fetch,token,window.CalendarBridgeHistoryJournal,
            ()=>crypto.randomUUID());
        const identity=window.CalendarBridgeDeviceIdentity.makeIdentity(
            chrome.storage.local,()=>crypto.randomUUID(),navigator.locks);
        const backup=window.CalendarBridgeBackup.makeBackup(fetch,token);
        const preflight=window.CalendarBridgeImportPreflight.makePreflight({
            outlookPreview,googleBackup:id=>backup.capture(id),
            readHistory:(acct,id)=>store.read(acct,id),
            getAccountId,parseICS:window.CalendarBridgePreview.parseICS,
            planner:window.CalendarBridgeSync,
            journal:window.CalendarBridgeHistoryJournal,
            deviceIdentity:identity
        });
        const result=await preflight.inspect(calendarInput.value);
        output.textContent='Read-only import review for '+result.calendarName+
            ': '+result.outlookCount+' Outlook events, '+
            result.googleCount+' Google events; '+
            result.candidates+' potential additions; '+
            result.unchanged+' unchanged; '+
            result.excluded+' permanently excluded. '+
            (result.blockers.length?'Blocked: '+result.blockers.join('; ')+'. ':
            'No preflight conflicts found. ')+
            'Import remains disabled; no appointments or history changed.';
    }catch(e){
        output.textContent='Import review stopped: '+
            (e?.message||String(e))+
            '. Nothing changed.';
    }finally{button.disabled=false;}
});
});
