/* Save only the prepared copy. This module holds no access tokens or folder history. */
(() => {
  'use strict';
  const office='application/vnd.openxmlformats-officedocument.';
  const mime={dotx:office+'wordprocessingml.template',docx:office+'wordprocessingml.document',
    potx:office+'presentationml.template',pptx:office+'presentationml.presentation',
    xlsx:office+'spreadsheetml.sheet',xltx:office+'spreadsheetml.template',
    pdf:'application/pdf',txt:'text/plain',jpg:'image/jpeg',jpeg:'image/jpeg',png:'image/png'};
  const supported=ext=>Object.hasOwn(mime,ext);
  const clean=s=>Array.from(s.normalize('NFC').replace(/[\u0000-\u001f\u007f\u202a-\u202e\u2066-\u2069]/g,'')
    .replace(/[^\p{L}\p{N} _+()-]+/gu,'-').trim().replace(/[ -]+/g,'-')).slice(0,52).join('');
  const make=(tag,attrs={},text='')=>Object.assign(document.createElement(tag),{textContent:text},attrs);
  const btn=(id,text)=>make('button',{id,type:'button',className:'text'},text);
  const sheet=make('dialog',{id:'saveSheet'});
  sheet.setAttribute('aria-labelledby','copyTitle');
  const top=make('div',{className:'bar'}),close=btn('copyClose','Close'),main=make('div',{className:'inside'});
  top.append(make('span',{},'AMP+  /  Save a copy'),close);
  const title=make('h2',{id:'copyTitle'}),label=make('label',{htmlFor:'copyVariant'},'Choose a file');
  const select=make('select',{id:'copyVariant'});label.append(select);
  const state=make('p',{id:'copyStatus'}),again=btn('copyRetry','Try again');
  state.setAttribute('role','status');
  const ready=make('div',{id:'copyReady'}),name=make('span',{id:'copyName'}),row=make('div',{className:'driveRow'});
  const picker=btn('copyPicker','Choose location'),share=btn('copyShare','Share file'),download=make('a',{id:'copyDownload',className:'text'},'Download');
  const guidance=make('p');
  row.append(picker,share,download);ready.append(name,row);
  main.append(title,label,ready,state,again,guidance);sheet.append(top,main);document.body.append(sheet);
  let version=0,job=null,file=null,url=null,request=null,writing=false;
  const message=(text,error=false)=>{state.textContent=text;state.classList.toggle('error',error)};
  function release(){
    ++version;request?.abort();request=null;
    if(url)URL.revokeObjectURL(url);
    file=url=null;download.removeAttribute('href');download.removeAttribute('download');
    name.textContent='';ready.hidden=again.hidden=true;
  }
  function reset(){
    release();job=null;title.textContent=state.textContent=guidance.textContent='';select.replaceChildren();
  }
  function lock(on){
    writing=on;select.disabled=close.disabled=share.disabled=picker.disabled=on;download.hidden=on;
  }
  function dismiss(){
    if(writing)return;
    sheet.close();reset();
  }
  close.onclick=dismiss;
  sheet.oncancel=e=>{e.preventDefault();dismiss()};
  sheet.onclose=()=>{if(!sheet.open&&job)reset()};
  function issue(e){
    message(e.name==='AbortError'?'Canceled. Your open file is unchanged.':
      'Could not complete the handoff. Check the destination before trying again, or use Download.',true);
  }
  async function prepare(){
    release();const pending=version,option=job.files[Number(select.value)||0];
    request=new AbortController();
    message('Preparing a copy…');guidance.textContent='';
    try{
      const blob=await option.load(request.signal);
      if(pending!==version||!sheet.open)return;
      if(!job.valid())throw Error('The entries changed. Close and prepare a fresh copy.');
      if(!supported(option.ext)||!blob?.size||blob.size>25*1024*1024)throw Error('Use the original download link for this file.');
      const suffix=Array.from(crypto.getRandomValues(new Uint8Array(12)),v=>v.toString(16).padStart(2,'0')).join('');
      const filename=(clean(option.name)||'AMP')+'-Copy-'+suffix+'.'+option.ext;
      file=new File([blob],filename,{type:mime[option.ext]});
      url=URL.createObjectURL(file);download.href=url;download.download=filename;
      name.textContent=filename;
      picker.hidden=typeof window.showSaveFilePicker!=='function'||!isSecureContext;
      share.hidden=true;
      try{share.hidden=!(navigator.share&&navigator.canShare?.({files:[file]}))}catch{}
      for(const b of [picker,share,download])b.className='text';
      (!picker.hidden?picker:!share.hidden?share:download).className='primary';
      ready.hidden=false;
      message('Copy ready. Choose where to keep it.');
      guidance.textContent=(!picker.hidden?'Choose a new file in a synced or shared folder. ':!share.hidden?'Choose your drive app or Save to Files in the share menu. ':'Move the downloaded file from Downloads to a shared folder in your drive app. ')+'Verify sync and who can see it in the destination app.';
    }catch(e){
      if(pending!==version||!sheet.open)return;
      message(e.name==='Error'?e.message:'Could not prepare this file. Try again.',true);
      again.hidden=false;
    }
  }
  select.onchange=again.onclick=prepare;
  function usable(){
    if(!file||!job||writing)return false;
    if(job.valid())return true;
    release();message('This version changed. Close and prepare a fresh copy.',true);return false;
  }
  download.onclick=e=>{
    if(!usable()){e.preventDefault();return}
    message('Download requested. Check Downloads or Files before closing your work.');
  };
  share.onclick=async()=>{
    if(!usable())return;
    lock(true);
    try{
      await navigator.share({files:[file]});
      message('Share menu completed. Check the destination app to confirm the file was saved.');
    }catch(e){issue(e)}
    finally{lock(false)}
  };
  picker.onclick=async()=>{
    if(!usable())return;
    lock(true);
    let writer;
    try{
      const opts={id:'amp-copies',suggestedName:file.name};
      if(job.folder)opts.startIn=job.folder;
      const handle=await window.showSaveFilePicker(opts);
      if(!job.valid())throw Error();
      if(!handle.name.toLowerCase().endsWith('.'+file.name.split('.').pop())){
        message('Keep the original extension. Choose a new filename and try again.',true);return;
      }
      if((job.source&&await handle.isSameEntry(job.source))||(await handle.getFile()).size){
        message('Choose a new filename. AMP+ won’t replace that file.',true);return;
      }
      writer=await handle.createWritable({mode:'exclusive'});
      if(!job.valid()||(await handle.getFile()).size){
        await writer.abort();writer=null;message('The file changed. Choose a new filename.',true);return;
      }
      await writer.write(file);
      if(!job.valid())throw Error();
      await writer.close();writer=null;
      const saved=await handle.getFile();
      if(saved.size!==file.size)throw Error();
      message('Saved in the selected location as '+handle.name+'. Check cloud sync in your drive app.');
      job.saved?.();
    }catch(e){
      if(writer)try{await writer.abort()}catch{}
      issue(e);
    }finally{lock(false)}
  };
  function start({title:heading,files,valid=()=>true,folder,source,saved}){
    if(!files.length||sheet.open)return;
    reset();lock(false);job={files,valid,folder,source,saved};
    title.textContent=heading;
    files.forEach((f,i)=>select.add(new Option(f.label+' · '+f.ext.toUpperCase(),i)));
    label.hidden=files.length<2;select.value='0';
    sheet.showModal();sheet.scrollTop=0;prepare();
  }
  function original(record,updates){
    const files=record.files.filter(f=>supported(f.ext)).map(f=>({
      name:['AMP',record.theme,record.title,f.label].join('-'),ext:f.ext,label:f.label,
      load:async signal=>{
        const u=new URL(updates.href(f),location.href);
        if(u.origin!==location.origin||!['https:','http:'].includes(u.protocol))throw Error('Use the direct file download in this offline preview.');
        const r=await fetch(u,{signal,credentials:'omit',redirect:'error',cache:'no-store'});
        if(!r.ok||r.headers.get('content-type')?.includes('text/html'))throw Error('Could not load the original. Check your connection or use Download.');
        return r.blob();
      }
    }));
    const current=()=>updates.current?.find(x=>x.id===record.id);
    const same=()=>!updates.failed && current()?.files.length===record.files.length && current().files.every((f,i)=>record.files[i]&&updates.href(f)===updates.href(record.files[i]));
    start({title:record.title,files,valid:same});
  }
  // A document worker has a single response handler. Closing the sheet drops
  // its stale UI result, but the worker must finish before the next export.
  function serialSaver(api){
    let tail=Promise.resolve();
    return values=>{
      const result=tail.then(()=>api.save(values));
      tail=result.catch(()=>{});
      return result;
    };
  }
  window.AMPCopy={start,supported,original,serialSaver};
})();
