'use strict';
const get=id=>document.getElementById(id);
const el=(tag,text)=>{const e=document.createElement(tag);if(text!=null)e.textContent=text;return e};
const params=new URLSearchParams(location.search),master=params.has('master');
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
async function openEditor(){
 const kind=params.get('kind');
 const records=await AMPUpdates.poll();
 item=records.find(r=>r.id===params.get('id'));
 const slot=Number(params.get('master')),file=item?.files[slot];
 const path=master ? (file?.ext===kind && (AMPUpdates.isOffice(kind)||item?.edit.includes(file.path))?file.path:null) :
    item?.edit.find(s=>s.toLowerCase().endsWith('.'+kind));
 if(master&&AMPUpdates.failed) throw Error('Reconnect and reload to check the latest template before editing.');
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
  if(desc.maxLength>0)node.maxLength=desc.maxLength;
  label.append(node);groups.get(name).append(label);fields.push(node)
 }
 const key=(master?'amp-master-v1:':'amp-draft-v1:')+item.id+':'+kind+(path.startsWith('Uploads/')?':'+path:'');
 const values=()=>fields.map(f=>f.value);
 let saved=JSON.stringify(values()),dirty=()=>JSON.stringify(values())!==saved;
 window.addEventListener('beforeunload',event=>{if(dirty()){event.preventDefault();event.returnValue=''}});
 function localDraft(){
  try{const cached=JSON.parse(localStorage.getItem(key));return cached&&Array.isArray(cached.data)&&cached.data.length===fields.length&&cached.data.every(v=>typeof v==='string')?cached:null}catch{return null}
 }
 function refreshDraft(){
  const cache=localDraft();
  get('resume').hidden=get('forget').hidden=!cache;
  get('draftinfo').textContent=cache?'A draft is saved in this browser. Loading it replaces the current entries.':'Drafts are saved unencrypted in this browser. Use only public sample text on a trusted device.';
 }
 get('draft').onclick=()=>{
  try{
   if(localDraft()&&!confirm('Replace your saved draft for this template?'))return;
   localStorage.setItem(key,JSON.stringify({data:values()}));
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
 get('save').onclick=async()=>{
  const btn=get('save');btn.disabled=true;invalidate();status('Preparing your file…');
  const changed=values();
  try{
   const blob=await api.save(changed);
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
 get('send').onclick=async()=>{if(sharedFile){try{await navigator.share({files:[sharedFile],title:fileName})}catch(err){if(err.name!=='AbortError')status('Share this copy from your Downloads folder.',true)}}};
 get('draft').disabled=get('save').disabled=false;
 status('The original template stays unchanged.');
}
openEditor().catch(error=>status(error.message||'The editor could not open this file.',true));
