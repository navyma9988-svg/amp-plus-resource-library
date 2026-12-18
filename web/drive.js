/* Private workspace. No account, catalog, URL parameters, draft store or publish route. */
(() => {
  'use strict';
  const $=id=>document.getElementById(id);
  const make=(tag,text,attrs={})=>Object.assign(document.createElement(tag),{textContent:text},attrs);
  const formats={docx:'Word',dotx:'Word',potx:'PowerPoint',pptx:'PowerPoint',pdf:'PDF'};
  const ext=name=>name.split('.').pop().toLowerCase();
  const stem=name=>name.slice(0,name.lastIndexOf('.'));
  function eligible(name){
    return !/^[.~#]|[\\/]|\.env|VAULT_DO_NOT_DELETE/i.test(name) && name.includes('.') && Object.hasOwn(formats,ext(name));
  }
  const canBrowse=isSecureContext && typeof window.showDirectoryPicker==='function';
  const say=(msg,error=false)=>{
    $('driveState').textContent=msg;
    $('driveState').classList.toggle('error',error);
  };
  const state=msg=>{$('editState').textContent=msg};
  let current=null,folder=null,entries=[],epoch=0,loading=false,limit=25,partial=false;
  const values=()=>current.inputs.map(node=>node.value);
  const dirty=()=>current && current.saved!==JSON.stringify(values());
  const pageName=name=>name.replace(/^AMP-/,'').replace(/[-_]+/g,' ');
  function busy(on){
    loading=on;
    for(const id of ['chooseFile','chooseFolder','refreshFolder'])$(id).disabled=on;
    for(const node of document.querySelectorAll('.localRow'))node.disabled=on;
  }
  function row(name,label,click){
    const link=make('button','',{type:'button',className:'localRow'});
    link.append(make('span',label),make('small',ext(name).toUpperCase()));
    link.onclick=click;link.disabled=loading;
    return link;
  }
  const filterText=s=>s.normalize('NFKC').toLowerCase().replace(/[-_.]+/g,' ');
  function draw(){
    const terms=filterText($('fileSearch').value).split(/\s+/).filter(Boolean);
    const format=$('fileKind').value;
    const found=entries.filter(e=>(!format||format===formats[ext(e.name)])&&terms.every(t=>e.key.includes(t)));
    const list=$('fileList');
    list.replaceChildren();
    for(const e of found.slice(0,limit)){
      list.append(row(e.name,e.name,()=>load(()=>e.handle.getFile(),e.handle)));
    }
    $('showMore').hidden=limit>=found.length;
    $('listed').textContent=(found.length?'Showing '+Math.min(limit,found.length)+' of '+found.length+' matching files.':'No matching Word, PowerPoint or PDF files.')+
      (partial?' First 1,000 entries only. Choose a smaller folder to see more.':' This folder only.');
  }
  function releaseFolder(){
    ++epoch;folder=null;entries=[];partial=false;limit=25;
    $('folder').hidden=true;$('folderName').textContent=$('listed').textContent='';
    $('fileSearch').value=$('fileKind').value='';$('fileList').replaceChildren();
    $('chooseFolder').textContent='Connect folder';busy(false);
  }
  async function listFolder(dir){
    releaseFolder();
    const run=epoch;
    busy(true);say('Reading filenames in the selected folder…');
    folder=dir;$('folder').hidden=false;$('folderName').textContent=dir.name;
    $('chooseFolder').textContent='Change folder';
    const files=[];let count=0;
    try{
      for await(const h of dir.values()){
        if(run!==epoch)return;
        if(++count>1000){partial=true;break}
        if(h.kind==='file'&&eligible(h.name))files.push({handle:h,name:h.name,key:filterText(h.name)});
      }
      if(run!==epoch)return;
      const compare=new Intl.Collator(undefined,{numeric:true,sensitivity:'base'}).compare;
      entries=files.sort((a,b)=>compare(a.name,b.name));busy(false);draw();
      say('Read-only folder. Choose a file to work on a copy.');
    }catch{
      if(run!==epoch)return;
      releaseFolder();say('Folder unavailable. Reconnect to your drive or choose a single file.',true);
    }
  }
  $('chooseFolder').hidden=!canBrowse;
  $('deviceHelp').textContent=canBrowse?'Connect one folder to search its filenames in this tab. Subfolders stay closed.':'Use Open a file to browse your device’s available drive locations.';
  $('chooseFolder').onclick=async()=>{
    if(loading||current)return;
    const run=epoch;
    busy(true);
    try{
      const dir=await window.showDirectoryPicker({mode:'read',id:'amp-templates'});
      if(run!==epoch)return;
      if(/^(?:VAULT_DO_NOT_DELETE|\.env(?:\..*)?)$/i.test(dir.name))throw Error();
      await listFolder(dir);
    }catch(e){
      if(run===epoch){busy(false);say(e.name==='AbortError'?'Folder selection canceled.':'Choose a permitted folder or open a single file.',e.name!=='AbortError')}
    }
  };
  $('disconnect').onclick=()=>{releaseFolder();say('Folder disconnected from this tab.');$('chooseFile').focus()};
  $('refreshFolder').onclick=()=>{if(folder&&!loading)listFolder(folder)};
  $('fileSearch').oninput=$('fileKind').onchange=()=>{limit=25;draw()};
  $('showMore').onclick=()=>{limit+=25;draw()};
  $('chooseFile').onclick=()=>{if(!current&&!loading)$('driveFile').click()};
  $('driveFile').oncancel=()=>say('File selection canceled.');
  $('driveFile').onchange=()=>{
    const file=$('driveFile').files[0];$('driveFile').value='';
    if(file)load(()=>file);
  };
  async function load(read,handle=null){
    if(loading||current)return;
    const run=++epoch;
    busy(true);say('Checking the selected file on this device…');
    let api;
    try{
      const file=await read();
      if(run!==epoch)return;
      if(!eligible(file.name))return say('Choose a DOCX, DOTX, PPTX, POTX or PDF file.',true);
      if(!file.size||file.size>25*1024*1024)return say('Choose a nonempty file no larger than 25 MiB.',true);
      const kind=ext(file.name);
      const bytes=await file.arrayBuffer();
      if(run!==epoch)return;
      api=await AMPDocument.open(bytes,kind,false,true);
      if(run!==epoch){api.close();return}
      if(api.fields.length>1000){api.close();return say('Open this large document in its own app.',true)}
      const source=new Blob([bytes],{type:file.type});
      const inputs=[],groups=new Map();
      $('driveFields').replaceChildren();
      for(const [i,f] of api.fields.entries()){
        const key=f.group||'Details';
        if(!groups.has(key)){
          const section=make('details','',{open:groups.size===0});
          section.append(make('summary',key));$('driveFields').append(section);groups.set(key,section);
        }
        const label=make('label',f.label||'Text '+(i+1));
        const node=make(f.multiline?'textarea':'input','',{value:f.value||'',autocomplete:'off',spellcheck:false});
        if(f.multiline)node.rows=3;
        if(f.maxLength>0){
          node.maxLength=f.maxLength;
          label.append(make('small',' · '+f.maxLength+' character'+(f.maxLength===1?'':'s')+' max'));
        }
        label.append(node);groups.get(key).append(label);inputs.push(node);
      }
      current={source,handle,api,save:AMPCopy.serialSaver(api),kind,name:stem(file.name),inputs};
      current.saved=JSON.stringify(values());
      say('');state('');$('open').hidden=true;$('workspace').hidden=false;
      $('docName').textContent=pageName(current.name);
      $('docKind').textContent=kind.toUpperCase()+'  /  '+inputs.length+' fields';
      $('docInfo').textContent=inputs.length?'Text edits apply to a new copy. Review the result in '+(kind==='pdf'?'a PDF reader':formats[kind])+' before sharing.':'No compatible fields found. Keep the original format and edit it in its own app.';
      $('exportEdit').hidden=!inputs.length;
      $('docName').focus({preventScroll:true});window.scrollTo(0,0);
    }catch(e){
      if(run!==epoch)return;
      api?.close();current=null;$('driveFields').replaceChildren();
      say(e.name==='NotReadableError'||e.name==='NotFoundError'||e.name==='NotAllowedError'?
        'The file is unavailable. Check permissions, refresh the folder or make the file available offline.':
        'Could not open this file. Choose a supported template without encryption, macros, active content or attachments.',true);
    }finally{if(run===epoch)busy(false)}
  }
  $('driveFields').oninput=()=>state(dirty()?'Changes in this tab only.':'');
  function exportCopy(edited){
    if(!current)return;
    const doc=current,answers=values(),signature=JSON.stringify(answers);
    const kind=edited?({dotx:'docx',potx:'pptx'}[doc.kind]||doc.kind):doc.kind;
    AMPCopy.start({title:pageName(doc.name),folder,source:doc.handle,
      files:[{name:doc.name,label:edited?'Edited copy':'Original',ext:kind,
        load:()=>edited?doc.save(answers):doc.source}],
      valid:()=>doc===current&&(!edited||signature===JSON.stringify(values())),
      saved:()=>{if(edited){current.saved=signature;state('Saved to the selected location. Check sync in your drive app.')}}
    });
  }
  $('exportEdit').onclick=()=>exportCopy(true);
  $('exportOriginal').onclick=()=>exportCopy(false);
  function clearDocument(){
    ++epoch;current?.api.close();current=null;
    $('driveFields').replaceChildren();$('docName').textContent=$('docKind').textContent=$('docInfo').textContent='';
    $('workspace').hidden=true;$('open').hidden=false;state('');say('');busy(false);
  }
  $('closeFile').onclick=()=>{
    if(dirty()&&!confirm('Close this file? Check that you have saved or downloaded a copy. This tab will discard your entries.'))return;
    clearDocument();$('chooseFile').focus();window.scrollTo(0,0);
  };
  window.addEventListener('beforeunload',e=>{if(dirty()){e.preventDefault();e.returnValue=''}});
  window.addEventListener('pagehide',()=>{
    if($('saveSheet').open)$('saveSheet').close();
    clearDocument();releaseFolder();$('driveFile').value='';
  });
  for(const sample of window.ampSamples||[]){
    $('sampleFiles').hidden=false;
    $('samples').append(row(sample.name,pageName(stem(sample.name)),()=>load(()=>{
      const raw=atob(sample.base64),bytes=new Uint8Array(raw.length);
      for(let i=0;i<raw.length;i++)bytes[i]=raw.charCodeAt(i);
      return new File([bytes],sample.name);
    })));
  }
})();
