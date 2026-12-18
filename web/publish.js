/* File handoff only. Authentication and all writes happen on github.com. */
(() => {
  'use strict';
  const repo='https://github.com/navyma9988-svg/amp-plus-resource-library';
  const panel=document.getElementById('publish');
  function node(tag,text,cls) {
    const el=document.createElement(tag);el.textContent=text;
    if(cls) el.className=cls;
    return el;
  }
  let url,unsubscribe;
  function clear() {
    if(url) URL.revokeObjectURL(url);
    unsubscribe?.();url=undefined;unsubscribe=undefined;
    panel.hidden=true;panel.replaceChildren();
  }
  async function verify(item,slot) {
    const latest=await AMPUpdates.poll(true);
    if(AMPUpdates.failed || location.protocol==='file:') throw Error('Connect to the live library to verify the current version. Your entries are still here.');
    const file=item && latest.find(r=>r.id===item.id)?.files[slot];
    if(item && (!file || AMPUpdates.href(file)!==AMPUpdates.href(item.files[slot])))
      throw Error('This file changed while you were working. Save your draft and open the newest master before publishing.');
  }
  function show(blob,name,editable,item,slot) {
    clear();
    const path='Uploads/'+encodeURIComponent(name);
    url=URL.createObjectURL(blob);
    const save=node('a','1. Save to Files','primary');save.href=url;save.download=name;save.id='saveRevision';
    const upload=node('a','2. Upload on GitHub ↗','primary');
    upload.href=repo+'/upload/main/Uploads';upload.target='_blank';upload.rel='noopener noreferrer';upload.id='uploadGitHub';
    const controls=node('div','','buttons');controls.append(save,upload);
    const status=node('p','Waiting for the published version.');status.setAttribute('role','status');
    const check=node('button','Check now','text');check.id='checkNow';check.type='button';
    check.onclick=async()=>{check.disabled=true;await AMPUpdates.poll(true);check.disabled=false;
      if(!check.hidden)status.textContent=AMPUpdates.failed?'Cannot reach the published file list. Check your connection.':'Not live yet. After committing, allow up to ten minutes for GitHub Pages.'};
    const build=node('a','Build status');build.href=repo+'/actions';build.target='_blank';build.rel='noopener';
    panel.append(node('h2','Publish your update'),node('p','Save this file without renaming it. Then select it on GitHub and choose Commit changes on main.'),
      node('p',name,'filename'),controls,node('p','Files and previous versions are public. Only a GitHub user with write access can publish.'),
      node('p',editable?'Visitors can edit a copy in the library.':'Visitors can download this file and use its native app.','muted'),status,check,build);
    const folder=node('a','Open the Uploads folder');folder.href=repo+'/tree/main/Uploads';folder.target='_blank';folder.rel='noopener noreferrer';
    const help=node('p','Upload page unavailable? ');help.append(folder,document.createTextNode(' and use Add file → Upload files in a browser.'));panel.append(help);
    panel.hidden=false;
    unsubscribe=AMPUpdates.watch((records,state)=>{
      const live=records.find(r=>r.files.some(f=>f.path===path));
      const latest=item && records.find(r=>r.id===item.id)?.files[slot];
      if(live) {
        status.className='published';status.textContent='Published. The shared library now includes '+live.title+'.';
        upload.hidden=check.hidden=true;
        const link=node('a','View in library');link.href='index.html#Latest';
        if(!panel.querySelector('a[href="index.html#Latest"]'))panel.append(node('br',''),link);
      } else if(latest && latest.path!==item.files[slot].path) {
        status.className='error';status.textContent='A different revision is now live. Open the latest master before preparing another update.';
        upload.hidden=check.hidden=true;
      } else if(state.error)status.textContent='Waiting for a connection to check the published version.';
    });
    panel.scrollIntoView({block:'start'});
  }
  window.AMPPublish={show,clear,verify};
})();
