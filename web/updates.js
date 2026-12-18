/* Rebuild the catalog from the original records and the generated Pages file list.
   Published revisions are real documents, with a stable record ID and file slot. */
(() => {
  'use strict';
  const root = new URL('../', document.currentScript.src);
  const original = window.ampItems;
  const folder = 'Uploads/';
  const allowed = ['docx','dotx','pptx','potx','xlsx','xltx','pdf','png','jpg','jpeg','txt'];
  const office = ['docx','dotx','pptx','potx'];
  const isOffice = ext => office.includes(ext);
  const group = ext => ({docx:'Word',dotx:'Word',pptx:'PowerPoint',potx:'PowerPoint',pdf:'PDF',xlsx:'Excel',xltx:'Excel',txt:'Text'})[ext] || 'Brand';
  const extension = name => name.split('.').pop().toLowerCase();
  const listeners = new Set();
  let current = original, revision = '', last = '', request, error = false;
  const offline = location.protocol === 'file:';
  // Plain GitHub uploads also have stable IDs, including across a same-name replacement.
  function rawId(name) {
    let x = 2166136261, y = 5381;
    for (const c of name) {
      x = Math.imul(x ^ c.codePointAt(0), 16777619);
      y = Math.imul(y,33) ^ c.codePointAt(0);
    }
    return 'new-' + [x,y].map(n => (n>>>0).toString(16).padStart(8,'0')).join('');
  }
  const safeTitle = value => Array.from(value.normalize('NFC').trim()
    .replace(/[^\p{L}\p{N} +&()'-]+/gu,' ').trim().replace(/ +/g,'_')).slice(0,42).join('');
  function filename(title, id, slot, ext, editable, previous=0) {
    const prefix = safeTitle(title);
    if (!/[\p{L}\p{N}]/u.test(prefix)) throw Error('Enter a title with letters or numbers.');
    if (!id) id = 'new-' + Array.from(crypto.getRandomValues(new Uint8Array(8)),b=>b.toString(16).padStart(2,'0')).join('');
    const stamp = Math.max(Date.now(), previous+1);
    return 'AMP-'+prefix+'--'+id+'.'+slot+'.'+stamp+'.'+(editable?'e':'d')+'.'+ext;
  }
  function parse(path) {
    if (typeof path !== 'string' || !/^\/Uploads\/[^/\\\u0000-\u001f]+$/.test(path)) return;
    const name = path.slice(9), ext = extension(name);
    if (name === 'Readme.txt' || !allowed.includes(ext) || /^[._#~]/.test(name)) return;
    const match = name.match(/^AMP-(.+)--([A-Za-z0-9-]+)\.(\d{1,2})\.(\d{13})\.([ed])\.(\w+)$/);
    const href = folder + encodeURIComponent(name);
    if (match) {
      return {id:match[2],slot:+match[3],stamp:+match[4],editable:match[5]==='e',
        title:match[1].replaceAll('_',' '),path:href,ext};
    }
    if (/^AMP-.*--.*\.\d{13}\./.test(name)) return; // A renamed revision must never replace a different slot.
    const title = name.slice(0,name.lastIndexOf('.')).replace(/[-_]+/g,' ').trim();
    if (title) return {id:rawId(name),slot:0,stamp:1,title,path:href,ext,editable:isOffice(ext)};
  }
  function build(paths,buildRevision) {
    const records = JSON.parse(JSON.stringify(original));
    const lookup = new Map(records.map(r=>[r.id,r]));
    const changes = paths.map(parse).filter(Boolean).sort((a,b)=>a.stamp-b.stamp || a.path.localeCompare(b.path));
    for (const change of changes) {
      const {id,slot,title,ext,path,stamp,editable} = change;
      let r = lookup.get(id);
      if (!r && /^new-[0-9a-f]{16}$/.test(id) && slot===0) {
        r = {id,key:id,theme:'Shared',custom:true,title,group:group(ext),desc:'Published AMP+ template',
          pages:['web/icon-512.png'],edit:[],files:[{path:'',label:ext.toUpperCase(),ext}]};
        lookup.set(id,r); records.push(r);
      }
      const file = r?.files[slot];
      if (!file || file.ext !== ext) continue;
      if (!file.history) {
        file.history=[];
        if (file.path) file.originalPath=file.path;
      }
      if (file.path) file.history.unshift({path:file.path,updated:file.updated||0,editable:r.edit.includes(file.path)});
      const wasEditor = r.edit.indexOf(file.path);
      if (wasEditor >= 0) r.edit.splice(wasEditor,1);
      if (editable && (isOffice(ext)||ext==='pdf') &&
          (r.custom || lookupOriginal(id,slot))) {
        r.edit.push(path);
      }
      if (r.custom) r.title=title;
      file.updated=stamp; file.path=path;
      file.version=stamp===1 && /^[0-9a-f]{40}$/i.test(buildRevision) ? buildRevision : '';
      r.updated=stamp;
    }
    // A rendered proof must only appear with the exact immutable version it represents.
    const handoff=lookup.get('new-7a9a898526115135');
    if(handoff?.files[0].path==='Uploads/AMP-Airfield_Shift_Handoff--new-7a9a898526115135.0.1797623051216.e.dotx'){
      handoff.pages=['web/previews/Shift-Handoff-1797623051216.png'];
      handoff.desc='Record runway, taxiway and apron conditions, then assign follow-up actions for the next shift.';
    }
    return records;
  }
  function lookupOriginal(id,slot) {
    const r=original.find(x=>x.id===id);
    return r?.edit.includes(r.files[slot]?.path);
  }
  function emit() {
    for (const fn of listeners) {
      try { fn(current,{revision,error,offline}); } catch(e) { console.error(e); }
    }
  }
  // Keep only public catalog metadata in this tab, never file contents or drafts.
  // A fallback can help visitors find files but cannot authorize a publication.
  const snapshotKey='amp-list:v1:'+root.pathname;
  let known;
  function valid(data){
    return data?.schema===1 && Array.isArray(data.files) &&
      data.files.every(path=>typeof path==='string' && path.startsWith('/Uploads/')) &&
      data.files.includes('/Uploads/Readme.txt') && /^[a-f0-9]{40}$/i.test(data.revision);
  }
  function snapshot(){
    try {
      const entry=JSON.parse(sessionStorage.getItem(snapshotKey));
      const age=Date.now()-entry?.saved;
      if(age>=0 && age<1800000 && valid(entry.data))return entry.data;
    }catch{} // Storage can be disabled.
  }
  async function readList(query,signal){
    const url=new URL('published.json',root);
    url.searchParams.set('v',query);
    const response=await fetch(url,{cache:'no-store',credentials:'omit',redirect:'error',signal});
    if(!response.ok)throw Error('File list unavailable');
    const data=await response.json();
    if(!valid(data))throw Error('Incomplete file list');
    return data;
  }
  async function poll(force=false) {
    if (offline) return current;
    if (request) return request;
    request = (async()=>{
      const controller=new AbortController();
      const timeout=setTimeout(()=>controller.abort(),9000);
      let changed=false;
      try {
        known ??= snapshot();
        let data=await readList(force?Date.now():Math.floor(Date.now()/90000),controller.signal);
        if(known){
          const incoming=new Set(data.files);
          if(known.files.some(path=>!incoming.has(path))){
            // Confirm removals using an independent cache key before dropping links.
            data=await readList('confirm-'+Date.now(),controller.signal);
          }
        }
        const state=JSON.stringify(data);
        if (last!==state || error) {
          current=build(data.files,data.revision);
          revision=data.revision; last=state; changed=true;
        }
        known=data;
        try{sessionStorage.setItem(snapshotKey,JSON.stringify({saved:Date.now(),data}))}catch{}
        error=false;
      } catch {
        if(!last && known){
          current=build(known.files,known.revision);
          revision=known.revision;last=JSON.stringify(known);
        }
        changed=!error;error=true;
      } finally {clearTimeout(timeout)}
      if (changed) emit();
      return current;
    })();
    try { return await request; } finally { request=undefined; }
  }
  function watch(fn) {
    listeners.add(fn);
    if (offline || last || error) fn(current,{revision,error,offline});
    else poll();
    return ()=>listeners.delete(fn);
  }
  const check=()=>{ if (!document.hidden && listeners.size) poll(); };
  setInterval(check,90000);
  document.addEventListener('visibilitychange',check);
  window.addEventListener('pageshow',e=>{if(e.persisted)check()});
  window.addEventListener('online',check);
  function href(file) {
    return file.version?file.path+'?v='+file.version:file.path;
  }
  window.AMPUpdates={watch,poll,filename,allowed,isOffice,extension,lookupOriginal,href,
    get current(){return current},get failed(){return error},get revision(){return revision}};
})();
