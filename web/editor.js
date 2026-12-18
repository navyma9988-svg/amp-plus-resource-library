'use strict';
const get=id=>document.getElementById(id);
const el=(tag,text)=>{const e=document.createElement(tag);if(text!=null)e.textContent=text;return e};
const params=new URLSearchParams(location.search),master=params.has('master');
// Keep new controls with their script so a cached V2 page can load it safely.
get('instructions').after(Object.assign(el('button','Retry'),{id:'retry',className:'primary',type:'button',hidden:true}));
get('forget').before(Object.assign(el('button','Export earlier drafts as text'),{id:'recoverDraft',className:'text',type:'button',hidden:true}));
const versionNote=el('p');
versionNote.setAttribute('role','status');
versionNote.id='versionNote';versionNote.hidden=true;
get('finish').prepend(versionNote);
let item;
function status(text,err=false){get('status').textContent=text;get('status').classList.toggle('error',err)}
function script(src){
 return new Promise((resolve,reject)=>{const s=document.createElement('script');s.onload=resolve;s.onerror=()=>reject(Error('The editor could not load. Reload this page or download the template.'));s.src=src;document.head.append(s)})
}
async function input(path){
 if(location.protocol==='file:'){
  await script('web/local/'+item.id+'-'+path.split('.').pop()+'.js');
  const v=atob(window.fileData);delete window.fileData;
  const buffer=new Uint8Array(v.length);for(let i=0;i<v.length;i++)buffer[i]=v.charCodeAt(i);
  return buffer.buffer;
 }
 const response=await fetch(AMPUpdates.href(item.files.find(f=>f.path===path)));
 if(!response.ok)throw Error('The template could not be opened. Check your connection and try again.');
 return response.arrayBuffer();
}
async function openEditor(records){
 const kind=params.get('kind');
 item=records.find(r=>r.id===params.get('id'));
 const slot=Number(params.get('master')),file=item?.files[slot];
 const path=master ? (file?.ext===kind && (AMPUpdates.isOffice(kind)||item?.edit.includes(file.path))?file.path:null) :
    item?.edit.find(s=>s.toLowerCase().endsWith('.'+kind));
 if(AMPUpdates.failed && (master||!path||path.startsWith('Uploads/'))){
   get('name').textContent='Waiting for the library';
   get('instructions').textContent='We’ll retry when the connection returns. You can also retry now.';
   document.querySelector('.preview').hidden=true;
   status('Unable to check the latest template.',true);
   const retry=get('retry');
   retry.hidden=false;
   retry.onclick=async()=>{retry.disabled=true;await AMPUpdates.poll(true);retry.disabled=false};
   // Retry only the initial read. Never reopen fields or replay a save.
   const stop=AMPUpdates.watch((items,state)=>{
     if(state.error)return;
     stop();retry.hidden=true;
     document.querySelector('.preview').hidden=false;
     get('instructions').textContent='Your changes stay on this device. Download a copy before closing.';
     status('Opening the template…');
     openEditor(items).catch(openFailed);
   });
   return;
 }
 if(!path){get('name').textContent='Template unavailable';get('instructions').textContent='Choose a template from the library to begin.';document.querySelector('.preview').hidden=true;status('This template link may be out of date.',true);return}
 const isPDF=kind==='pdf',isWord=kind==='dotx'||kind==='docx',type=isPDF?'pdf':isWord?'docx':'pptx';
 get('back').href='index.html#'+(item.custom?'Latest':item.theme==='Shared'?'Shared':item.key);
 get('name').textContent=item.title;
 get('title').textContent=item.theme+'   /   '+(isPDF?'Fillable PDF':isWord?'Word':'PowerPoint');
 document.title='Edit '+item.title+' | AMP+';
 get('tip').textContent=isPDF?'Use Latin characters. Filled fields remain editable in a compatible PDF reader.':isWord?'Blank prompt fields keep their labels in Word. Review long answers and page breaks before printing.':'Edit text and table labels here. Change images and chart data in PowerPoint. Check text fit before presenting.';
 get('native').href=AMPUpdates.href(item.files.find(f=>f.path===path));get('native').download=item.title+'.'+kind;
 get('see').href=item.files.find(f=>f.ext==='pdf')?.path||item.pages[0]||path;
 get('save').textContent=master?'Publish':'Download '+type.toUpperCase();
 if(item.custom && item.pages[0]==='web/icon-512.png'){
   get('see').hidden=get('enlarge').hidden=true;get('sampleLabel').textContent='';
 }
 if(master){
   get('masterOptions').hidden=false;
   get('title').textContent='Edit master  /  '+item.theme+'  /  '+kind.toUpperCase();
   get('instructions').textContent='You are revising the '+file.label.toLowerCase()+'. Publish updates this file for everyone. Other files and sample previews stay unchanged.';
   get('back').href='manage.html#update/'+item.id;get('back').textContent='Manage templates';
   get('tip').textContent=isPDF?'Your entries become the default values in the fillable PDF.':
     'Keep square brackets around prompts visitors should fill in. Remove the brackets to make that text part of the design. Check text fit in '+(isWord?'Word.':'PowerPoint.');
 } else if(AMPUpdates.failed){
   get('instructions').textContent='Updates are unavailable. You are editing a copy of the original version.';
 }
 const full=get('full');
 get('enlarge').onclick=()=>{
    full.src=get('proof').src;full.classList.remove('large');get('zoom').textContent='Zoom in';
    get('viewer').showModal();get('viewport').scrollTo(0,0);
 };
 get('zoom').onclick=()=>{const large=full.classList.toggle('large');get('zoom').textContent=large?'Fit page':'Zoom in'};
 get('dismiss').onclick=()=>get('viewer').close();
 const preview=n=>{get('proof').src=item.pages[n];Array.from(get('previewBar').children).forEach((button,j)=>button.setAttribute('aria-pressed',String(j===n)))};
 if(item.pages.length>1) item.pages.forEach((p,i)=>{const b=el('button','Slide '+(i+1));b.onclick=()=>preview(i);get('previewBar').append(b)});
 preview(0);
 const api=await AMPDocument.open(await input(path),kind,master);
 document.documentElement.dataset.processing=api.background?'worker':'local';
 if(!api.fields.length)throw Error('No editable text found. Download the original to edit it in its app.');
 const fields=[],groups=new Map();
 for(const [i,desc] of api.fields.entries()){
  const name=desc.group||'Details';
  if(!groups.has(name)){
   const group=el('details');group.open=!groups.size;
   group.append(el('summary',name));groups.set(name,group);get('fields').append(group);
   if(item.pages.length>1)group.ontoggle=()=>{let n=Number(name.match(/\d+/)?.[0]);if(group.open&&n>0&&n<=item.pages.length)preview(n-1)};
  }
  const label=el('label',desc.label||'Text '+(i+1)),node=el(desc.multiline?'textarea':'input');
  node.autocomplete='off';node.value=desc.value||'';
  if(node.tagName==='TEXTAREA')node.rows=3;
  if(desc.maxLength>0){
   node.maxLength=desc.maxLength;
   if(!master)label.append(Object.assign(el('small',' · '+desc.maxLength+' character'+(desc.maxLength===1?'':'s')+' max'),{className:'fieldLimit'}));
  }
  label.append(node);groups.get(name).append(label);fields.push(node)
 }
 const prefix=(master?'amp-master-v1:':'amp-draft-v1:')+item.id+':'+kind;
 const key=prefix+(path.startsWith('Uploads/')?':'+path:'');
 const schema=api.fields.map(f=>[f.group||'',f.label||'',!!f.multiline,f.maxLength||0]);
 const values=()=>fields.map(f=>f.value);
 let saved=JSON.stringify(values()),dirty=()=>JSON.stringify(values())!==saved;
 window.addEventListener('beforeunload',event=>{if(dirty()){event.preventDefault();event.returnValue=''}});
 function readDraft(id){
  try{const cached=JSON.parse(localStorage.getItem(id));return Array.isArray(cached?.data)&&cached.data.every(v=>typeof v==='string')?cached:null}catch{return null}
 }
 function localDraft(){
  const cached=readDraft(key);
  return cached?.data.length===fields.length && JSON.stringify(cached.schema)===JSON.stringify(schema)?cached:null;
 }
 function earlierDrafts(){
  try{
   return Object.keys(localStorage).filter(k=>k===prefix||k.startsWith(prefix+':Uploads/'))
    .filter(k=>k!==key||!localDraft()).map(readDraft).filter(Boolean);
  }catch{return []}
 }
 function refreshDraft(){
  const cache=localDraft();
  get('resume').hidden=!cache;
  get('forget').hidden=!readDraft(key);
  get('recoverDraft').hidden=!earlierDrafts().length;
  get('draftinfo').textContent=cache?'A draft is saved in this browser. Loading it replaces the current entries.':'Drafts are saved unencrypted in this browser. Use only public sample text on a trusted device.';
  if(!get('recoverDraft').hidden)get('draftinfo').textContent+=' Earlier drafts may use different fields. Export them to review before copying any answers.';
 }
 get('recoverDraft').onclick=()=>{
  const drafts=earlierDrafts();
  if(!drafts.length){refreshDraft();return}
  const text=drafts.map((d,n)=>['Draft '+(n+1),...d.data.map((v,i)=>(d.schema?.[i]?.[1]||'Field '+(i+1))+' — '+v)].join('\n')).join('\n\n');
  const a=el('a');a.download='AMP-'+item.id+'-earlier-drafts.txt';
  a.href=URL.createObjectURL(new Blob([text],{type:'text/plain;charset=utf-8'}));
  a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000);
 };
 get('draft').onclick=()=>{
  try{
   if(readDraft(key)&&!confirm(localDraft()?'Replace your saved draft for this template?':'An earlier draft uses different fields. Export it first if needed. Replace it now?'))return;
   localStorage.setItem(key,JSON.stringify({schema,data:values()}));
   saved=JSON.stringify(values());refreshDraft();status('Draft saved in this browser.')
  }catch{status('This browser cannot store a draft. Download your file to keep it.',true)}
 };
 get('resume').onclick=()=>{
  const cached=localDraft();if(!cached||dirty()&&!confirm('Replace your unsaved entries with the saved draft?'))return;
  invalidate();fields.forEach((f,i)=>f.value=cached.data[i]);saved=JSON.stringify(values());status('Saved draft loaded.')
 };
 get('forget').onclick=()=>{
  if(!confirm('Delete this saved draft from this browser? The open entries will remain.'))return;
  try{localStorage.removeItem(key);saved=JSON.stringify(api.fields.map(f=>f.value||''));refreshDraft();status('Saved draft deleted.')}catch{status('Could not delete the stored draft.',true)}
 };
 refreshDraft();
 // Alert people to replacements without touching the document they're editing.
 const opened=item.files.findIndex(f=>f.path===path);
 AMPUpdates.watch((items,state)=>{
  const latest=items.find(r=>r.id===item.id)?.files[opened];
  const changed=!latest || AMPUpdates.href(latest)!==AMPUpdates.href(item.files[opened]);
  versionNote.hidden=!changed && !state.error;
  versionNote.textContent=state.error?'Updates unavailable. Your entries are still here.':changed?
    'The library version changed. Save your work before reopening the template.':'';
 });
 let objectUrl=null,sharedFile;
 const fileName=(item.custom?'AMP-'+item.title:'AMP-'+item.key+'-'+item.theme)+'-Copy.'+type;
 function invalidate(){if(master)AMPPublish.clear();sharedFile=null;get('send').hidden=true;const link=get('ready');if(link)link.remove()}
 if(master) {
   let publishedValues=null;
   const refresh=()=>AMPPublish.controls(JSON.stringify(values())!==publishedValues);
   function publish(manualOnly){
     const changed=values(),snapshot=JSON.stringify(changed);
     const valid=()=>JSON.stringify(values())===snapshot;
     const file=async()=>({
       blob:await api.save(changed),
       name:AMPUpdates.filename(item.title,item.id,slot,kind,item.edit.includes(path),item.updated)
     });
     status(manualOnly?'Preparing your file…':'Checking publication…');
     AMPPublish.submit({manualOnly,file,item,slot,valid,done:()=>{
       if(!valid())return;
       saved=snapshot;
       if(!manualOnly)publishedValues=snapshot;
     }}).then(()=>status(AMPPublish.pending?'Check the publication status above.':dirty()?'Your edits are still on this device.':''));
   }
   get('save').onclick=event=>{if(event.isTrusted)publish(false)};
   get('manual').onclick=()=>publish(true);
   get('fields').addEventListener('input',()=>{invalidate();refresh();status('Unsaved changes')});
   document.addEventListener('amp-publish-finished',refresh);
   get('resume').addEventListener('click',refresh);
   get('draft').disabled=false;refresh();
   status('Publishing adds this version to the public library.');
   return;
 }
 get('fields').addEventListener('input',()=>{invalidate();status('Unsaved changes')});
 const exportFile=window.AMPCopy?.serialSaver(api) || (values=>api.save(values));
 get('save').onclick=async()=>{
  const btn=get('save');btn.disabled=true;invalidate();status('Preparing your file…');
  const changed=values();
  try{
   const blob=await exportFile(changed);
   if(JSON.stringify(values())!==JSON.stringify(changed)){status('You made another change. Download again to include it.');return}
   if(objectUrl)URL.revokeObjectURL(objectUrl);
   objectUrl=URL.createObjectURL(blob);
   const anchor=el('a','Open or save again');anchor.href=objectUrl;anchor.download=fileName;anchor.className='text';anchor.id='ready';
   document.querySelector('#finish .controls').append(anchor);anchor.click();
   saved=JSON.stringify(changed);
   status('Copy ready. If a preview opens, use Share or Save to Files.');
   if(navigator.canShare){
    try{sharedFile=new File([blob],fileName,{type:blob.type});get('send').hidden=!navigator.canShare({files:[sharedFile]})}catch{}
   }
  }catch(error){status(error.message||'Unable to save this file.',true)}
  finally{btn.disabled=false}
 };
 if(window.AMPCopy){
  const button=Object.assign(el('button','Save to drive'),{id:'driveExport',type:'button',className:'text'});
  get('save').after(button);
  button.onclick=()=>{
   const snapshot=values(),encoded=JSON.stringify(snapshot);
   AMPCopy.start({
    title:item.title,
    files:[{name:fileName.replace(/-Copy[.][^.]+$/,''),label:'Edited copy',ext:type,load:()=>exportFile(snapshot)}],
    valid:()=>JSON.stringify(values())===encoded,
    saved:()=>{saved=encoded;status('Saved to your chosen location.')}
   });
  };
 }
 get('send').onclick=async()=>{if(sharedFile){try{await navigator.share({files:[sharedFile],title:fileName})}catch(err){if(err.name!=='AbortError')status('Share this copy from your Downloads folder.',true)}}};
 get('draft').disabled=get('save').disabled=false;
 status('The original template stays unchanged.');
}
function openFailed(error){
 status(error.message||'The editor could not open this file.',true);
 if(!get('fields').childElementCount){
  get('retry').hidden=false;get('retry').onclick=()=>location.reload();
 }
}
AMPUpdates.poll().then(openEditor).catch(openFailed);
