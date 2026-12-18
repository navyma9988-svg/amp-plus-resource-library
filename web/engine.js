/* Only load the selected parser, in one worker per open document. */
(() => {
  'use strict';
  const scripts = kind => kind==='pdf' ? ['pdf-lib.min.js','pdf.js'] : ['jszip.min.js','office.js'];
  const inWorker=typeof document==='undefined', loaded=new Map();
  async function load(name) {
    if(loaded.has(name)) return loaded.get(name);
    if(inWorker){ importScripts(name+'?v=2'); loaded.set(name,true); return; }
    const promise=new Promise((resolve,reject)=>{
      const script=document.createElement('script');
      script.onload=resolve;script.onerror=()=>reject(Error('Could not load the document editor.'));
      script.src='web/'+name+'?v=2';document.head.append(script);
    });
    loaded.set(name,promise);
    return promise;
  }
  async function check(buffer,kind) {
    const bytes=new Uint8Array(buffer);
    const starts=(...signature)=>signature.every((n,i)=>bytes[i]===n);
    if (!bytes.length || bytes.length>25*1024*1024) throw Error('Select a nonempty file of 25 MiB or less.');
    if (kind==='txt') {
      const str=new TextDecoder().decode(bytes.subarray(0,1024));
      if (!str.includes('\u0000') && !str.startsWith('---')) return;
    } else if (kind==='pdf' && starts(37,80,68,70,45)) return;
    else if (kind==='png' && starts(137,80,78,71,13,10,26,10)) return;
    else if (['jpg','jpeg'].includes(kind) && starts(255,216,255)) return;
    else if (['docx','dotx','pptx','potx','xlsx','xltx'].includes(kind) && starts(80,75,3,4)) {
      await load('jszip.min.js');
      const zip=await JSZip.loadAsync(buffer);
      const entries=Object.values(zip.files);
      if(entries.length>5000 || entries.reduce((n,f)=>n+(f._data?.uncompressedSize||0),0)>150*1024*1024)
        throw Error('This document is too large to inspect on a phone.');
      const content=await zip.file('[Content_Types].xml')?.async('string');
      const key={d:'wordprocessingml',p:'presentationml',x:'spreadsheetml'}[kind[0]];
      const type=kind.endsWith('tx')?'template':({d:'document',p:'presentation',x:'sheet'})[kind[0]];
      const main={d:'word/document.xml',p:'ppt/presentation.xml',x:'xl/workbook.xml'}[kind[0]];
      if (entries.some(f=>/vbaProject|activeX/i.test(f.name)) || /macroEnabled|vbaProject/i.test(content))
        throw Error('Choose a document without macros or ActiveX.');
      if (zip.file(main) && content?.includes(key+'.'+type+'.main+xml')) return;
    }
    throw Error('The file does not match its extension. Export it in the selected format and try again.');
  }
  async function parse(buffer,kind,master,inspect) {
    if(inspect) await check(buffer,kind);
    if(inspect && !['docx','dotx','pptx','potx','pdf'].includes(kind))return {fields:[]};
    for (const name of scripts(kind)) await load(name);
    try {
      return kind==='pdf' ? await self.loadPdf(buffer,master) : await self.loadOffice(buffer,kind,master);
    } catch(e) {
      if(inspect && kind==='pdf')return {fields:[]};
      throw e;
    }
  }
  if(inWorker){
    self.window=self;
    let api;
    self.onmessage=async({data})=>{
      try {
        if(data.values) self.postMessage({blob:await api.save(data.values)});
        else {
          api=await parse(data.buffer,data.kind,data.master,data.inspect);
          self.postMessage({fields:api.fields});
        }
      } catch(e) { self.postMessage({error:e.message||'Unable to read this file.'}); }
    };
    return;
  }
  async function open(buffer,kind,master=false,inspect=false) {
    let worker;
    const fallback=async()=>{
      worker?.terminate();
      const api=await parse(buffer,kind,master,inspect);
      return {...api,close:()=>{},background:false};
    };
    if(location.protocol==='file:' || !window.Worker)return fallback();
    try {worker=new Worker('web/engine.js');} catch{return fallback()}
    const ask=(data,transfer=[])=>new Promise((resolve,reject)=>{
      const timer=setTimeout(()=>{worker.terminate();reject(Error('Processing timed out. Reload or use a smaller document.'))},60000);
      worker.onmessage=e=>{
        clearTimeout(timer);
        if(e.data.error)reject(Error(e.data.error));else resolve(e.data);
      };
      worker.onerror=e=>{e.preventDefault();clearTimeout(timer);reject(Object.assign(Error('Background processing unavailable.'),{unavailable:true}))};
      worker.postMessage(data,transfer);
    });
    try {
      const copy=buffer.slice(0);
      const {fields}=await ask({buffer:copy,kind,master,inspect},[copy]);
      return {fields,close:()=>worker.terminate(),background:true,save:async values=>(await ask({values})).blob};
    } catch(e) {
      worker.terminate();
      if(e.unavailable || /importScripts/.test(e.message)) return fallback();
      throw e;
    }
  }
  window.AMPDocument={open};
})();
