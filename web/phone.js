/* Owner authorization stays in this closure. GitHub receives only HTTPS API
   calls. No token in a URL, document, worker, log, draft or browser storage. */
(() => {
  'use strict';
  const mount=document.getElementById('publisher');
  const manage=location.pathname.endsWith('/manage.html');
  if (!mount || (!manage && !new URLSearchParams(location.search).has('master'))) return;
  const live=location.origin==='https://navyma9988-svg.github.io' &&
    ['/amp-plus-resource-library/manage.html','/amp-plus-resource-library/edit.html'].includes(location.pathname) &&
    window.top===window.self && isSecureContext;
  const owner='navyma9988-svg', repo='amp-plus-resource-library', root=owner+'/'+repo;
  const repoID='R_kgDOWYytJA',endpoint='https://api.github.com/graphql';
  const slot='amp-phone:passkey:v1', ttl=15*60*1000;
  const encode=s=>new TextEncoder().encode(s);
  const random=size=>crypto.getRandomValues(new Uint8Array(size));
  const context=encode('AMP+ publishing | '+root+' | main | v1');
  const $=id=>document.getElementById(id);
  let ephemeral,expires,timer,record,enrollment,generation=0;
  const readRecord=()=>{try{return JSON.parse(localStorage.getItem(slot))}catch{return null}};
  const stateQuery='query State($path:String!) { viewer{login} repository(owner:"navyma9988-svg",name:"amp-plus-resource-library"){ id nameWithOwner isPrivate viewerPermission ref(qualifiedName:"refs/heads/main"){id target{oid}} object(expression:$path){oid} } }';
  const mutation='mutation Publish($input:CreateCommitOnBranchInput!) { createCommitOnBranch(input:$input){commit{oid}} }';
  const validOID=oid=>/^[0-9a-f]{40}$/.test(oid);
  function failure(code,message){return Object.assign(Error(message),{code})}
  async function github(token,query,variables) {
    if(!live || !token) throw failure('access','Use the live AMP+ site to connect your phone.');
    const controller=new AbortController(), timeout=setTimeout(()=>controller.abort(),90000);
    try {
      const r=await fetch(endpoint,{method:'POST',redirect:'error',credentials:'omit',cache:'no-store',
        referrerPolicy:'no-referrer',signal:controller.signal,
        headers:{'Authorization':'Bearer '+token,'Content-Type':'application/json','Accept':'application/json'},
        body:JSON.stringify({query,variables})});
      if(r.status===401)throw failure('access','GitHub rejected this token. Disconnect and create a new one.');
      if(r.status===403||r.status===429)throw failure('denied','GitHub blocked the request. Check access and rate limits before trying again.');
      if(r.status===413)throw failure('size','This upload is too large for direct publishing. Use the manual option.');
      if(!r.ok)throw failure('network','GitHub did not confirm the request.');
      const result=await r.json();
      if(result.errors?.length){
        const codes=result.errors.map(e=>e.type);
        if(codes.includes('FORBIDDEN'))throw failure('denied','GitHub denied write access. Check Contents read and write for the AMP+ repository.');
        if(codes.includes('STALE_DATA'))throw failure('conflict','Another change reached main first. Wait for the update and reopen the master.');
        throw failure('github','GitHub could not confirm the change. Check the repository and your token permissions.');
      }
      return result.data;
    } catch(e){
      if(typeof e.code==='string')throw e;
      throw failure('network','No confirmation from GitHub. Check your connection.');
    } finally{clearTimeout(timeout)}
  }
  async function inspect(token,name='Readme.txt'){
    const data=await github(token,stateQuery,{path:'refs/heads/main:Uploads/'+name});
    const r=data?.repository;
    if(data?.viewer?.login!==owner || r?.id!==repoID || r.nameWithOwner!==root || r.isPrivate ||
       !['ADMIN','MAINTAIN','WRITE'].includes(r.viewerPermission) || !r.ref?.id || !validOID(r.ref.target?.oid))
      throw failure('access','Use the AMP+ repository owner account with access to this library.');
    return {ref:r.ref.id,head:r.ref.target.oid,existing:r.object?.oid};
  }
  function note(message,error=false){
    $('authMessage').textContent=message;
    $('authMessage').classList.toggle('error',error);
  }
  function drop(){
    ++generation;clearTimeout(timer);ephemeral=expires=enrollment=undefined;
    $('ownerKey').value='';$('confirmPhone').textContent='Remember with passkey';
  }
  function forget(){
    drop();record=null;
    try{localStorage.removeItem(slot)}catch{}
    render();note('Device connection removed. Revoke the token on GitHub to invalidate it.');
  }
  function render(){
    record=live?readRecord():null;
    if(ephemeral && Date.now()>=expires)drop();
    const active=!!(record||ephemeral);
    $('connection').textContent=record?'Passkey ready':ephemeral?'Connected for this page':'Connect phone';
    $('connection').setAttribute('aria-label',active?'Manage GitHub connection':'Connect phone to GitHub');
    $('connectInfo').hidden=active;$('disconnect').hidden=!active;
    $('confirmPhone').hidden=!ephemeral || !!record || !window.PublicKeyCredential;
    $('authState').textContent=record?'Your phone will ask for its passkey when you publish.':
      ephemeral?'This page is connected for 15 minutes. Protect your token with a passkey to use it on future visits.':
      'Only the navyma9988-svg owner should continue. Visitors can edit copies without connecting.';
    $('authTitle').textContent=active?'Publishing access':'Connect your phone';
    $('donePhone').textContent=ephemeral?'Continue on this page':'Close';
  }
  function openSetup(){
    render();note('');
    if(!$('ownerDialog').open)$('ownerDialog').showModal();
    $('ownerDialog').scrollTop=0;
  }
  function showError(e) {
    note(e.code && typeof e.code==='string'?e.message:'Your phone could not use a passkey. Continue on this page or use the manual option.',true);
  }
  async function checkToken(){
    const field=$('ownerKey'),btn=$('verifyPhone');
    const initial=generation;
    const token=field.value.trim();field.value='';
    if(!/^github_pat_[A-Za-z0-9_]{40,200}$/.test(token))return note('Use a fine-grained token from GitHub. Passwords and classic tokens are not accepted.',true);
    btn.disabled=true;note('Checking the owner account on GitHub…');
    try {
      await inspect(token);
      if(initial!==generation||!$('ownerDialog').open)return;
      drop();ephemeral=token;expires=Date.now()+ttl;
      timer=setTimeout(()=>{drop();render()},ttl);
      render();note('Owner verified. GitHub checks write permission when you publish.');
    } catch(e){showError(e)}
    finally{btn.disabled=false}
  }
  async function obtain(id,salt){
    const result=await navigator.credentials.get({publicKey:{
      challenge:random(32),timeout:60000,userVerification:'required',
      allowCredentials:[{type:'public-key',id}],extensions:{prf:{eval:{first:salt}}}
    }});
    return result?.getClientExtensionResults().prf?.results?.first;
  }
  function keyFor(bytes){
    return crypto.subtle.importKey('raw',bytes,{name:'AES-GCM'},false,['encrypt','decrypt']);
  }
  async function enroll(){
    if(!live||!ephemeral||Date.now()>=expires)return render();
    const btn=$('confirmPhone');btn.disabled=true;
    try {
      let prf;
      if(!enrollment) {
        const salt=random(32);
        const c=await navigator.credentials.create({publicKey:{
          rp:{name:'AMP+ template publishing'},user:{id:random(32),name:owner,displayName:'AMP+ publisher'},
          challenge:random(32),pubKeyCredParams:[{type:'public-key',alg:-7},{type:'public-key',alg:-257}],
          authenticatorSelection:{residentKey:'required',userVerification:'required'},
          attestation:'none',timeout:60000,extensions:{prf:{eval:{first:salt}}}
        }});
        const ext=c.getClientExtensionResults().prf;
        if(!ext?.enabled && !ext?.results?.first)throw Error();
        enrollment={salt,id:new Uint8Array(c.rawId)};
        prf=ext?.results?.first;
        if(!prf){btn.textContent='Finish with passkey';note('Confirm your new passkey to finish setup.');return}
      }else prf=await obtain(enrollment.id,enrollment.salt);
      if(!prf || !ephemeral || !enrollment)throw Error();
      const iv=random(12),key=await keyFor(prf);
      const sealed=await crypto.subtle.encrypt({name:'AES-GCM',iv,additionalData:context},key,encode(ephemeral));
      if(!enrollment||!ephemeral)throw Error();
      const data={id:[...enrollment.id],salt:[...enrollment.salt],iv:[...iv],sealed:[...new Uint8Array(sealed)]};
      localStorage.setItem(slot,JSON.stringify(data));
      drop();render();note('Connected. Tap Publish to send the selected template to GitHub.');
    } catch(e){showError(e)}
    finally{btn.disabled=false}
  }
  async function unlock(){
    render();
    if(!live)throw failure('access','Open the official AMP+ library in your own browser to publish.');
    if(!record){
      if(ephemeral)return ephemeral;
      openSetup();throw failure('setup','Connect this phone first. Tap Publish again when you are ready.');
    }
    const saved=record;
    try {
      const prf=await obtain(new Uint8Array(saved.id),new Uint8Array(saved.salt));
      if(!prf || JSON.stringify(readRecord())!==JSON.stringify(saved))throw Error();
      const key=await keyFor(prf);
      const buf=await crypto.subtle.decrypt({name:'AES-GCM',iv:new Uint8Array(saved.iv),additionalData:context},
        key,new Uint8Array(saved.sealed));
      return new TextDecoder().decode(buf);
    }catch{throw failure('locked','Passkey unavailable or canceled. Nothing was sent. Check your phone connection or reconnect.')}
  }
  // Scope the operation to an immutable upload, using the verified main revision.
  // Return only the result to the editor, never the credential.
  const validName=name=>typeof name==='string' && /^AMP-[\p{L}\p{N}_+&()'-]+--[A-Za-z0-9-]+\.\d{1,2}\.\d{13}\.[ed]\.(?:docx|dotx|pptx|potx|xlsx|xltx|pdf|png|jpg|jpeg|txt)$/u.test(name);
  async function execute(prepare,onProgress,prior){
    const start=generation,snapshot=JSON.stringify(readRecord());
    const token=await unlock();
    function authorized(){
      const active=ephemeral===token && Date.now()<expires;
      if(generation!==start || snapshot!==JSON.stringify(readRecord()) ||
        (!active && !readRecord()))throw failure('locked','The connection ended. Connect again before publishing.');
    }
    authorized();
    if(prior){
      if(!validName(prior.name)||!validOID(prior.blob))throw Error('Check the existing revision in GitHub history.');
      const state=await inspect(token,prior.name);
      return classify(state,prior);
    }
    const job=await prepare();
    if(!validName(job.name)||!validOID(job.base)||!validOID(job.blob))throw Error('Check the template and refresh the live library.');
    authorized();
    const state=await inspect(token,job.name);
    if(state.existing || state.head!==job.base) return classify(state,job);
    const input={branch:{id:state.ref},expectedHeadOid:state.head,message:{headline:'Publish AMP+ template revision'},
      fileChanges:{additions:[{path:'Uploads/'+job.name,contents:job.data}]}};
    authorized();
    onProgress(job);
    try{
      const data=await github(token,mutation,{input});
      const commit=data?.createCommitOnBranch?.commit?.oid;
      if(validOID(commit))return {status:'sent',commit};
    }catch(e){
      if(['access','denied','size','conflict'].includes(e.code))throw e;
    }
    // A timeout or malformed reply is ambiguous. Only read back, never re-send.
    try{authorized();return classify(await inspect(token,job.name),job)}
    catch{return {status:'unknown'}}
  }
  function classify(state,job){
    if(state.existing===job.blob)return {status:'sent'};
    if(state.existing||state.head!==job.base)return {status:'conflict'};
    return {status:'absent'};
  }
  if(live){
    mount.hidden=false;
    $('connection').onclick=openSetup;
    $('verifyPhone').onclick=checkToken;
    $('confirmPhone').onclick=enroll;
    $('disconnect').onclick=forget;
    $('donePhone').onclick=()=>$('ownerDialog').close();
    $('ownerDialog').onclose=()=>{$('ownerKey').value=''};
    addEventListener('pagehide',()=>{drop();$('ownerDialog').close()});
    addEventListener('pageshow',render);
    addEventListener('storage',e=>{if(e.key===slot||e.key===null){drop();render()}});
    render();
  }
  window.AMPPhone={execute,live};
})();
