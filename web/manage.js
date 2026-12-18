(() => {
  'use strict';
  const $=id=>document.getElementById(id), updates=window.AMPUpdates;
  const source=$('source'), slots=$('slot'), title=$('newTitle'), prepare=$('prepare');
  let records=updates.current,item=null,stagedFor=null,slot=0,ready=false,editable=false,generation=0;
  const eligible=r=>r.files.some(f=>updates.allowed.includes(f.ext));
  function list(){
    const terms=$('needle').value.toLowerCase().split(/\s+/);
    $('choices').replaceChildren();
    for(const r of records.filter(eligible)) {
      const files=r.files.filter(f=>updates.allowed.includes(f.ext));
      const text=[r.title,r.theme,r.group,r.key,...files.flatMap(f=>[f.ext,f.label])].join(' ').toLowerCase();
      if (!terms.every(term=>text.includes(term))) continue;
      const link=document.createElement('a'), label=document.createElement('span'), info=document.createElement('small');
      link.href='#update/'+r.id;
      info.textContent=r.theme+'  /  '+[...new Set(files.map(f=>f.ext.toUpperCase()))].join(' · ');
      label.textContent=r.title;label.append(info);link.append(label);$('choices').append(link);
    }
    if(!$('choices').childElementCount)$('choices').textContent='No matching files. Try memo or Word.';
  }
  function report(text,error=false){$('checked').textContent=text;$('checked').classList.toggle('error',error)}
  function reset(){
    ++generation;ready=false;editable=false;stagedFor=null;source.value='';AMPPublish.controls(false);report('');AMPPublish.clear();
  }
  const linkName=f=>decodeURIComponent(f.path.split('/').pop());
  function selectFile() {
    reset();
    clearWarning();
    slot=Number(slots.value);
    renderFile();
  }
  function renderFile(){
    $('current').hidden=false;
    const file=item.files[slot], kind=file.ext, canEdit=item.edit.includes(file.path)||updates.isOffice(kind);
    $('edit').hidden=!canEdit;
    $('edit').href='edit.html?id='+item.id+'&kind='+kind+'&master='+slot;
    $('current').href=updates.href(file);$('current').download=linkName(file);
    source.accept='.'+kind;
    $('fileHeading').textContent='Replace this '+kind.toUpperCase();
    $('formats').textContent='Choose a revised '+kind.toUpperCase()+' file up to 25 MiB. Other files in this set stay unchanged.';
    $('which').textContent=canEdit?'Edit the text here or replace the file below. Previews show the original design.':'Edit the downloaded file in its own app, then select the revised file below.';
    $('history').hidden=!file.history?.length;$('versions').replaceChildren();
    for(const old of file.history||[]){
      const a=document.createElement('a');a.href=old.path;a.download=linkName(old);
      a.textContent=old.updated>1?new Date(old.updated).toLocaleString():'Original version';
      $('versions').append(a);
    }
  }
  function route() {
    clearWarning();
    const [action,id]=location.hash.slice(1).split('/');
    const revise=action==='update';
    item=revise?records.find(r=>r.id===id && eligible(r)):null;
    reset();title.value='';
    $('picker').hidden=!revise||!!item;$('change').hidden=!item;
    $('upload').hidden=revise&&!item;$('naming').hidden=revise;
    for (const id of ['add','revise']) $(id).toggleAttribute('aria-current',id==='revise'?revise:!revise);
    if(item){
      $('title').textContent=item.title;$('desc').textContent=item.theme+' · '+item.desc;
      slots.replaceChildren();
      item.files.forEach((f,i)=>{ if(updates.allowed.includes(f.ext))slots.add(new Option(f.label+' · '+f.ext.toUpperCase(),i)) });
      const master=item.files.findIndex(f=>item.edit.includes(f.path));
      if(master>=0)slots.value=String(master);
      selectFile();
    }else if(revise)list();
    else{
      source.accept=updates.allowed.map(ext=>'.'+ext).join(',');
      $('fileHeading').textContent='Choose a file';
      $('formats').textContent='Word, PowerPoint, Excel, PDF, PNG, JPEG or plain text up to 25 MiB. Check for private content and metadata before sharing.';
    }
    window.scrollTo(0,0);
  }
  slots.onchange=selectFile;
  function clearWarning(){
    if(!updates.failed && !updates.offline){
      $('network').textContent='';$('network').classList.remove('error');
    }
  }
  $('needle').oninput=list;
  title.oninput=()=>{AMPPublish.clear();refresh()};
  source.onchange=async()=>{
    const file=source.files[0], epoch=++generation;
    if(!item || records.includes(item))clearWarning();
    // Pin the version the owner chose, even if another version arrives mid-check.
    stagedFor=item;
    ready=false;AMPPublish.controls(false);AMPPublish.clear();report('');
    if(!file)return;
    const ext=updates.extension(file.name);
    if(!updates.allowed.includes(ext)||(item&&item.files[slot].ext!==ext))return report('Choose a supported file in the requested format.',true);
    if(!file.size||file.size>25*1024*1024)return report('Choose a nonempty file no larger than 25 MiB.',true);
    if(!item&&!title.value)title.value=file.name.replace(/\.[^.]+$/,'').replace(/[-_]+/g,' ').slice(0,42);
    report('Checking your file on this device…');
    try{
      const api=await AMPDocument.open(await file.arrayBuffer(),ext,false,true);
      api.close();
      if(epoch!==generation)return;
      editable=!!api.fields.length && (!item || item.custom || updates.lookupOriginal(item.id,slot));
      ready=true;refresh();
      report(editable?'Ready for browser editing and download.':'Ready for download. Open in the original app to make changes.');
    }catch(e){if(epoch===generation)report(e.message||'Choose a different file.',true)}
  };
  function refresh(){
    AMPPublish.controls(ready && (item || !!title.value.trim()));
  }
  function publish(manualOnly){
    const file=source.files[0], epoch=generation, selected=title.value;
    if(!ready||!file||(!item&&!selected.trim()))return;
    const name=updates.filename(item?item.title:selected,item?.id,item?slot:0,updates.extension(file.name),editable,item?.updated);
    const valid=()=>generation===epoch && selected===title.value && file===source.files[0];
    return AMPPublish.submit({manualOnly,item:stagedFor,slot,valid,file:()=>({blob:file,name}),done:()=>{
      if(!manualOnly && valid()){
        ready=false;source.value='';title.value='';report('File accepted. Check the publication status below.');
      }
    }});
  }
  function start(manualOnly){
    try{publish(manualOnly)}catch(e){report(e.message,true)}
  }
  prepare.onclick=event=>{if(event.isTrusted)start(false)};
  $('manual').onclick=()=>start(true);
  document.addEventListener('amp-publish-finished',refresh);
  addEventListener('hashchange',route);
  let started=false;
  updates.watch((items,state)=>{
    records=items;
    $('network').classList.toggle('error',state.error||state.offline);
    $('network').textContent=state.error||state.offline?'Live file list unavailable. Reconnect and refresh before publishing.':'';
    if(!started){started=true;route()}
    else if(!$('picker').hidden){
      const id=location.hash.split('/')[1];
      if(!state.error && records.some(r=>r.id===id && eligible(r)))route();
      else list();
    }
    else if(item && !state.error){
      const latest=records.find(r=>r.id===item.id);
      if(!latest?.files[slot]){
        // Retain the selection and its original version for the conflict check.
        $('network').textContent='This template is no longer listed. Choose another template before publishing.';
        $('network').classList.add('error');
        $('current').hidden=$('edit').hidden=true;
        return;
      }
      item=latest;
      $('title').textContent=item.title;
      $('desc').textContent=item.theme+' · '+item.desc;
      renderFile();
      if(source.files.length && stagedFor && updates.href(stagedFor.files[slot])!==updates.href(item.files[slot])){
        $('network').textContent='A newer version is available. Check the current file and reselect your replacement.';
        $('network').classList.add('error');
      }
    }
  });
})();
