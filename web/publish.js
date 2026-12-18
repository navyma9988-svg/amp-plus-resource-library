/* A publish has three states: waiting for GitHub, waiting for Pages, and live. */
(() => {
  'use strict';
  const panel=document.getElementById('publish');
  if(!panel || !window.AMPPhone)return;
  const repo='https://github.com/navyma9988-svg/amp-plus-resource-library';
  const receiptKey='amp-publish:receipt:v1';
  const $=id=>document.getElementById(id);
  const primary=$('prepare')||$('save');
  const manual=$('manual');
  let busy=false,receipt,downloadURL,observer,pollTimer;
  const node=(tag,text,cls='')=>Object.assign(document.createElement(tag),{textContent:text,className:cls});
  const link=(text,href,cls)=>Object.assign(node('a',text,cls),{href,rel:'noopener noreferrer',target:'_blank'});
  function controls(enabled){
    primary.disabled=manual.disabled=!enabled||busy||!!receipt;
    primary.textContent=busy?'Publishing…':'Publish';
  }
  function clear(){
    if(receipt||busy)return;
    if(downloadURL)URL.revokeObjectURL(downloadURL);
    downloadURL=null;panel.hidden=true;panel.replaceChildren();
  }
  function show(heading,body,error=false){
    panel.replaceChildren(node('h2',heading),node('p',body,error?'error':''));
    panel.hidden=false;
  }
  async function verify(item,slot) {
    const latest=await AMPUpdates.poll(true);
    if(AMPUpdates.failed || location.protocol==='file:') throw Error('Connect to the live library to check the current version. Your entries are still here.');
    const file=item && latest.find(r=>r.id===item.id)?.files[slot];
    if(item && (!file || AMPUpdates.href(file)!==AMPUpdates.href(item.files[slot])))
      throw Error('This file changed while you were working. Save your draft and reopen the newest master.');
    return AMPUpdates.revision;
  }
  function remember(value) {
    receipt=value;
    try {
      if(value)localStorage.setItem(receiptKey,JSON.stringify(value));
      else localStorage.removeItem(receiptKey);
    }catch{} // Private browsing may permit memory only.
  }
  function stopWatching(){
    observer?.();observer=null;
    clearInterval(pollTimer);pollTimer=null;
  }
  function finish() {
    stopWatching();
    const latest=stored();
    if(latest && latest.name!==receipt?.name)receipt=null;
    else remember(null);
    document.dispatchEvent(new Event('amp-publish-finished'));
  }
  function deployed(items,state){
    if(!receipt||state.error||!receipt.confirmed)return;
    const path='Uploads/'+encodeURIComponent(receipt.name);
    const record=items.find(r=>r.files.some(f=>f.path===path));
    const older=!record&&items.some(r=>r.files.some(f=>f.history?.some(v=>v.path===path)));
    if(!record&&!older)return;
    finish();
    show(older?'Newer version live':'Published',older?'Your revision was published and has since been replaced.':record.title+' is now available at the shared link.');
    panel.append(Object.assign(node('a','View in library','primary'),{href:'index.html#Latest'}));
    panel.querySelector('p').className='published';
  }
  async function reconcile(){
    if(busy||!receipt)return;
    const button=$('checkNow'),msg=$('progressInfo');
    button.disabled=true;msg.textContent='Checking the exact file on GitHub…';
    try{
      const state=await AMPPhone.execute(null,null,receipt);
      if(state.status==='sent') {
        remember({...receipt,confirmed:true});waitForPages();
      } else if(state.status==='absent' && Date.now()-receipt.time<30000){
        msg.textContent='GitHub has not confirmed the file yet. Check again in 30 seconds.';
      } else {
        finish();
        show('Update not published',state.status==='conflict'?'The library changed. Reopen the latest file before publishing.':'GitHub has no record of this file. You can tap Publish to try again.',true);
      }
    }catch(e){msg.textContent=e.message}
    finally{button.disabled=false}
  }
  function waitForPages(){
    stopWatching();
    const confirmed=receipt.confirmed;
    show(confirmed?'Saved to GitHub':'Checking publication',confirmed?
      'The library will update automatically. GitHub Pages can take up to ten minutes.':
      'The connection ended without confirmation. Check the upload before trying again.');
    const check=node('button',confirmed?'Check now':'Check upload','text');
    check.id='checkNow';check.type='button';
    const msg=node('p','','muted');msg.id='progressInfo';
    const build=link('Build status',repo+'/actions');
    panel.append(check,build,msg);
    if(/^[a-f0-9]{40}$/.test(receipt.commit||''))panel.append(link('View commit',repo+'/commit/'+receipt.commit));
    const dismiss=node('button','Stop tracking','text');dismiss.type='button';dismiss.id='stopTracking';
    dismiss.onclick=()=>{
      if(busy||check.disabled)return;
      if(!confirm('Check GitHub history first. Stopping only clears this status. It cannot undo an upload, and publishing again may create a duplicate.'))return;
      finish();show('Tracking stopped','Review GitHub history before preparing another revision.');
    };
    const links=node('div','','buttons');
    links.append(link('GitHub history',repo+'/commits/main/'),dismiss);panel.append(links);
    if(confirmed){
      check.onclick=async()=>{
        check.disabled=true;
        await AMPUpdates.poll(true);
        msg.textContent=AMPUpdates.failed?'Connection unavailable. We’ll check again.':'Waiting for GitHub Pages to finish.';
        check.disabled=false;
      };
      observer=AMPUpdates.watch(deployed);
      if(receipt) {
        let count=0;
        pollTimer=setInterval(()=>{
          if(++count>35||!receipt)clearInterval(pollTimer);
          else if(!document.hidden)AMPUpdates.poll(true);
        },15000);
        AMPUpdates.poll(true);
      }else stopWatching();
    }else check.onclick=reconcile;
  }
  async function packageFile(blob){
    if(!blob.size||blob.size>25*1024*1024)throw Error('Choose a file up to 25 MiB.');
    // Git identifies a blob using the hash of this header and exact bytes.
    const header=new TextEncoder().encode('blob '+blob.size+'\0');
    const bytes=await new Blob([header,blob]).arrayBuffer();
    const digest=await crypto.subtle.digest('SHA-1',bytes);
    const oid=Array.from(new Uint8Array(digest),b=>b.toString(16).padStart(2,'0')).join('');
    const data=await new Promise((resolve,reject)=>{
      const reader=new FileReader();
      reader.onload=()=>resolve(reader.result.split(',')[1]);
      reader.onerror=()=>reject(Error('Unable to read this file.'));
      reader.readAsDataURL(blob);
    });
    return {data,blob:oid};
  }
  function stored(){
    try{const r=JSON.parse(localStorage.getItem(receiptKey));if(r&&typeof r.name==='string'&&/^[0-9a-f]{40}$/.test(r.blob))return r}catch{}
    return null;
  }
  function manualDownload(blob,name,done,item,slot) {
    show('Manual upload','Save the prepared file without renaming it. Upload it in the GitHub folder and commit to main.');
    downloadURL=URL.createObjectURL(blob);
    const save=node('a','Save to Files','primary');
    save.download=name;save.href=downloadURL;save.id='saveRevision';
    save.addEventListener('click',done);
    const upload=link('Open GitHub upload',repo+'/upload/main/Uploads');
    upload.id='uploadGitHub';
    upload.onclick=async event=>{
      event.preventDefault();
      try{await verify(item,slot);if(upload.isConnected)location.assign(upload.href)}
      catch(e){show('Check the current version',e.message,true)}
    };
    const links=node('div','','buttons');links.append(save,upload);panel.append(links);
  }
  async function submit({file,item,slot,valid,done,manualOnly}){
    if(busy||receipt)return;
    const existing=stored();
    if(existing){receipt=existing;waitForPages();if(receipt)controls(false);return}
    clear();busy=true;controls(false);
    const unchanged=()=>{if(!valid())throw Error('The selection changed. Review it and tap Publish again.')};
    try{
      if(manualOnly){
        await verify(item,slot);unchanged();
        const payload=await file();unchanged();
        if(!payload.blob.size||payload.blob.size>25*1024*1024)throw Error('Choose a file up to 25 MiB.');
        manualDownload(payload.blob,payload.name,done,item,slot);return;
      }
      show('Publishing','Checking the latest version. Keep this page open.');
      const result=await AMPPhone.execute(async()=>{
        const base=await verify(item,slot);
        unchanged();
        const payload=await file();
        const encoded=await packageFile(payload.blob);
        unchanged();
        return {...encoded,base,name:payload.name};
      },job=>{
        unchanged();
        if(stored())throw Error('Another publication is pending. Reopen Manage to check its status.');
        remember({name:job.name,base:job.base,blob:job.blob,time:Date.now(),confirmed:false});
        show('Publishing','Sending this revision to GitHub. Keep this page open until GitHub confirms it.');
      });
      if(result.status==='conflict'){
        if(receipt)remember(null);
        throw Error('A change reached GitHub before yours. Wait for Pages to update and reopen your file.');
      }
      if(result.status==='sent'){
        if(receipt)remember({...receipt,confirmed:true,commit:result.commit});
        if(valid())done();
        if(!receipt)show('Already published','This version is already on GitHub.');
      }
      if(receipt)waitForPages();
    }catch(e){
      if(receipt&&['access','denied','size','conflict'].includes(e.code))remember(null);
      if(receipt)waitForPages();
      else show('Not published',e.message||'The file could not be sent. Your entries are still here.',true);
    }finally{
      busy=false;
      document.dispatchEvent(new Event('amp-publish-finished'));
      if(!panel.hidden&&!$('ownerDialog').open)panel.scrollIntoView({block:'start'});
    }
  }
  if(AMPPhone.live && (receipt=stored()))waitForPages();
  addEventListener('beforeunload',event=>{if(busy){event.preventDefault();event.returnValue=''}});
  window.AMPPublish={submit,controls,clear,get busy(){return busy},get pending(){return !!receipt}};
})();
