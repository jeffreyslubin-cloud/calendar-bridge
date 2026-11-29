// Google Drive appDataFolder append-only snapshot store.
// NOT linked into extension UI. No calendar writes. This is a prototype for
// backup/recovery; multi-device writes remain disabled until race-safe locking
// and recovery are implemented and live tested.
(function(root) {
'use strict';
const PREFIX = 'calendar-bridge-snapshot-v1-';
// Separate primary-calendar history from the existing Work Schedule history.
const PRIMARY_PREFIX = 'calendar-bridge-primary-snapshot-v1-';
function prefixFor(accountId, calendarId) {
    return calendarId === 'primary' || (accountId && calendarId === accountId)
        ? PRIMARY_PREFIX : PREFIX;
}
const BASE = 'https://www.googleapis.com/drive/v3/files';
const UPLOAD = 'https://www.googleapis.com/upload/drive/v3/files';
function makeStore(fetchImpl, token, journal, uuid, options = {}) {
    if (typeof fetchImpl !== 'function' || !token || !journal ||
        typeof uuid !== 'function') throw Error('Missing Drive journal dependencies');
    // Only cache immutable snapshots when Drive supplies a content checksum
    // and modification timestamp. If metadata changes, stop rather than
    // silently trusting stale history.
    const snapshotsCache=new Map();
    // A compact locally stored checkpoint survives Chrome popup closure.
    // It is usable ONLY when every previously validated Drive snapshot
    // remains listed with its exact original immutable MD5 fingerprint.
    // It is an acceleration cache, never an alternative history source.
    const checkpointStorage=options.checkpointStorage===undefined?
        root.chrome?.storage?.local:options.checkpointStorage;
    function checkpointKey(accountId, calendarId) {
        return 'calendarBridgeDriveCheckpointV1:'+accountId+':'+calendarId;
    }
    function fingerprint(f) {
        return f?.id && f?.modifiedTime && f?.md5Checksum &&
            f?.size !== undefined ?
            [f.modifiedTime,f.md5Checksum,String(f.size)].join(':'):null;
    }
    async function loadCheckpoint(key) {
        if(!checkpointStorage?.get)return null;
        try {
            const item=await checkpointStorage.get(key);
            return item?.[key]||null;
        } catch { return null; }
    }
    async function saveCheckpoint(key, data) {
        if(!checkpointStorage?.set)return;
        try { await checkpointStorage.set({[key]:data}); }
        catch { /* Cache failures cannot affect authoritative history. */ }
    }
    function reusableCheckpoint(cp, entries, accountId, calendarId) {
        if(cp?.version!==1||cp.accountId!==accountId||
            cp.calendarId!==calendarId||!Array.isArray(cp.files)||
            !cp.files.length||!cp.headData||
            cp.files.length>entries.length)return false;
        const byId=new Map();
        for(const f of entries) {
            if(!f.id||byId.has(f.id))return false;
            byId.set(f.id,f);
        }
        const oldIds=new Set();
        for(const f of cp.files) {
            if(!f||typeof f.id!=='string'||oldIds.has(f.id)||
                typeof f.signature!=='string'||!f.signature||
                !Number.isSafeInteger(f.generation)||f.generation<0||
                !Number.isFinite(Date.parse(f.createdAt||''))||
                (f.generation===0?f.previousFileId!==null:
                    typeof f.previousFileId!=='string'||!f.previousFileId))
                return false;
            const live=byId.get(f.id);
            if(!live||fingerprint(live)!==f.signature)return false;
            oldIds.add(f.id);
        }
        const head=cp.files.find(f=>f.id===cp.headId);
        if(!head||head.generation!==cp.files.length-1||
            cp.headData.generation!==head.generation||
            cp.headData.previousFileId!==head.previousFileId||
            cp.headData.createdAt!==head.createdAt||
            cp.headData.history?.accountId!==accountId||
            cp.headData.history?.calendarId!==calendarId)
            return false;
        return true;
    }
    function checkpointRows(cp, accountId, calendarId) {
        const minimal={version:1,accountId,calendarId,entries:{}};
        return cp.files.map(f=>({fileId:f.id,data:
            f.id===cp.headId?cp.headData:{
              journalVersion:1,generation:f.generation,
              previousFileId:f.previousFileId,createdAt:f.createdAt,
              history:minimal
            }}));
    }
    function captureCheckpoint(records, entries, resolved, accountId, calendarId) {
        const meta=new Map(entries.map(f=>[f.id,f]));
        if(records.some(r=>!fingerprint(meta.get(r.fileId))))return null;
        return {version:1,accountId,calendarId,
            files:records.map(r=>({
                id:r.fileId,signature:fingerprint(meta.get(r.fileId)),
                generation:r.data.generation,
                previousFileId:r.data.previousFileId,
                createdAt:r.data.createdAt
            })),headId:resolved.head.fileId,
            headData:resolved.head.data};
    }
    async function request(url, options = {}) {
        const response = await fetchImpl(url, {
            ...options, cache: 'no-store',
            headers: {Authorization: 'Bearer ' + token, ...(options.headers || {})}
        });
        if (!response?.ok) throw Error('Drive journal request failed: HTTP ' + (response?.status || 'unknown'));
        return response;
    }
    async function listFiles(accountId, calendarId) {
        const selectedPrefix = prefixFor(accountId, calendarId);
        const list = [];
        let next = '';
        do {
            const url = new URL(BASE);
            url.searchParams.set('spaces', 'appDataFolder');
            url.searchParams.set('q', "name contains '" + selectedPrefix + "' and trashed = false");
            url.searchParams.set('fields', 'nextPageToken,files(id,name,mimeType,modifiedTime,md5Checksum,size)');
            url.searchParams.set('pageSize', '1000');
            if (next) url.searchParams.set('pageToken', next);
            const page = await (await request(url.toString())).json();
            if (!Array.isArray(page.files)) throw Error('Invalid Drive journal listing');
            list.push(...page.files.filter(f => f.name?.startsWith(selectedPrefix)));
            next = page.nextPageToken || '';
        } while (next);
        if (list.length > 2000) throw Error('Excessive history snapshots; maintenance needed');
        return list;
    }
    async function read(accountId, calendarId) {
        if (!accountId || !calendarId) throw Error('Missing account or calendar identity');
        const entries = await listFiles(accountId, calendarId);
        const key=checkpointKey(accountId,calendarId);
        const checkpoint=await loadCheckpoint(key);
        // A fingerprint change to a previously verified immutable snapshot
        // is tampering/corruption, NOT a normal cache miss. Fail closed.
        if(checkpoint?.version===1&&checkpoint.accountId===accountId&&
           checkpoint.calendarId===calendarId&&
           Array.isArray(checkpoint.files)) {
            const listed=new Map(entries.map(f=>[f.id,f]));
            for(const previous of checkpoint.files) {
                const current=listed.get(previous.id);
                if(current && previous.signature &&
                   fingerprint(current)!==previous.signature)
                    throw Error('Verified immutable history snapshot changed; recovery required');
            }
        }
        // A missing snapshot, incomplete checkpoint, or unexpected new file
        // falls back to full chain validation (or verified-prefix extension).
        const usable=reusableCheckpoint(checkpoint,entries,accountId,calendarId);
        const cachedRows=usable?checkpointRows(checkpoint,accountId,calendarId):[];
        const oldIds=new Set(cachedRows.map(r=>r.fileId));
        const fresh=usable?entries.filter(f=>!oldIds.has(f.id)):entries;
        const newRows=new Array(fresh.length);
        let cursor=0;
        await Promise.all(Array.from({length:Math.min(8,fresh.length)},async()=>{
            while(cursor<fresh.length) {
                const i=cursor++,f=fresh[i];
                if(!f.id)throw Error('Invalid snapshot file ID');
                const signature=fingerprint(f);
                const prior=snapshotsCache.get(f.id);
                if(prior && signature && prior.signature!==signature)
                    throw Error('Previously saved history snapshot was modified; recovery required');
                let data;
                if(prior && signature && prior.signature===signature)
                    data=prior.data;
                else {
                    data=await (await request(BASE+'/'+encodeURIComponent(f.id)+
                        '?alt=media')).json();
                    if(signature)snapshotsCache.set(f.id,{signature,data});
                }
                newRows[i]={fileId:f.id,data};
            }
        }));
        const rows=[...cachedRows,...newRows];
        const resolved=journal.resolve(rows,accountId,calendarId);
        if(resolved.state==='loaded') {
            const next=captureCheckpoint(rows,entries,resolved,accountId,calendarId);
            if(next)await saveCheckpoint(key,next);
        }
        return resolved;
    }
    async function append(expectedFileId, history, accountId, calendarId) {
        journal.validHistory(history);
        if (history.accountId !== accountId || history.calendarId !== calendarId) {
            throw Error('History identity mismatch');
        }
        const prior = await read(accountId, calendarId);
        const headId = prior.head?.fileId || null;
        if (headId !== expectedFileId) throw Error('History changed; abort and reload');
        const generation = prior.state === 'uninitialized' ? 0 : prior.head.data.generation + 1;
        const data = journal.snapshot(generation, headId, history, new Date().toISOString());
        // Each generation is an immutable file. A future read will detect forks.
        const name = prefixFor(accountId, calendarId) + String(generation).padStart(7, '0') + '-' + uuid() + '.json';
        const boundary = 'cb_' + uuid().replace(/[^a-zA-Z0-9]/g, '');
        const meta = JSON.stringify({name, parents:['appDataFolder'], mimeType:'application/json'});
        const body = '--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
            meta + '\r\n--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
            JSON.stringify(data) + '\r\n--' + boundary + '--';
        const response = await request(UPLOAD + '?uploadType=multipart&fields=id', {
            method:'POST', headers:{'Content-Type':'multipart/related; boundary=' + boundary}, body
        });
        const result = await response.json();
        if (!result.id) throw Error('Drive did not confirm snapshot creation');
        // Even success is not permission to run calendar writes. Re-read to
        // check for competing snapshots and fail if another writer raced.
        const checked = await read(accountId, calendarId);
        if (checked.head?.fileId !== result.id) throw Error('Snapshot race; recovery required');
        // Return the exact authoritative, resolved state already verified
        // after POST. Transaction callers can validate it without issuing
        // another identical Drive listing/chain read.
        return {fileId:result.id, generation, verifiedState:checked};
    }
    return {listFiles, read, append};
}
const api = {PREFIX, PRIMARY_PREFIX, prefixFor, makeStore};
if (typeof module !== 'undefined' && module.exports) module.exports = api;
root.CalendarBridgeDriveJournal = api;
})(typeof window !== 'undefined' ? window : globalThis);
