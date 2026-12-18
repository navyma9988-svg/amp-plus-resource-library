/* Offline AMP+ editor for this library's own OOXML files. No macros, network or upload path. */
(() => {
  'use strict';
  const types = {
    word: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    slide: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  };
  const decode = text => text.replace(/&(#x[\da-f]+|#\d+|amp|apos|lt|gt|quot);/gi, (_, k) =>
    k[0] === '#' ? String.fromCodePoint(k[1] === 'x' ? parseInt(k.slice(2),16) : +k.slice(1)) :
      ({amp:'&', apos:"'", lt:'<', gt:'>', quot:'"'})[k]);
  const esc = v => String(v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g,'')
    .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
  const clean = s => s.replace(/\s+/g,' ').trim();
  const natural = (a,b) => a.localeCompare(b,'en',{numeric:true});
  const nice = s => s.length > 70 ? s.slice(0,67)+'…' : s;
  const num = (r,s) => (s.match(r)||[]).length;
  // Keep each run's original byte boundaries. Only the contents of edited text tags change.
  function tokens(xml, re, offset=0) {
    return Array.from(xml.matchAll(re), m => ({
      index:offset+m.index, length:m[0].length, start:m[1], text:decode(m[2]), edits:[]
    }));
  }
  function editToken(token, start, end, i) {
    token.edits.push({start,end,i});
  }
  function labelFor(prompt) {
    const pretty = prompt===prompt.toUpperCase() && prompt.length>3 ?
      prompt[0]+prompt.slice(1).toLowerCase().replace(/\bid\b/g,'ID') : prompt;
    return pretty.replace(/\.$/,'');
  }

  window.loadOffice = async function loadOffice(buffer,kind) {
    kind=String(kind).toLowerCase().replace(/^\./,'');
    if (!['docx','dotx','pptx','potx'].includes(kind)) throw Error('Unsupported Office format');
    const word=kind.startsWith('d'), mime=types[word?'word':'slide'];
    const zip=await JSZip.loadAsync(buffer);
    const files=Object.keys(zip.files);
    const entry=zip.file('[Content_Types].xml');
    if (!entry || !zip.file(word?'word/document.xml':'ppt/presentation.xml')) throw Error('Missing Office document data');
    const originalTypes = await entry.async('string');
    const contentTypes=originalTypes.replace(/application\/vnd\.openxmlformats-officedocument\.(?:wordprocessingml|presentationml)\.template\.main\+xml/g,mime+'.main+xml');
    if (!contentTypes.includes(mime+'.main+xml')) throw Error('This Office template is not supported');
    const parts=word ? ['word/document.xml', ...files.filter(s=>/^word\/(?:header|footer)\d+\.xml$/.test(s)).sort(natural)] :
      files.filter(s=>/^ppt\/slides\/slide\d+\.xml$/.test(s)).sort(natural);
    const fields=[], documents=[], shared=new Map();
    const add=(group,label,value,multiline,placeholder=false)=>{
      const index=fields.length;
      fields.push({label,value,group,multiline:!!multiline});
      if(placeholder)prompts.add(index);
      return index;
    };
    const prompts=new Set();
    let fallback=false;
    function parseWord(file,xml,nodes) {
      const body=file==='word/document.xml';
      let table=0, row=0, last=0, seen=0;
      for(const para of xml.matchAll(/<w:p(?=[\s>])[^>]*?>([\s\S]*?)<\/w:p>/g)){
        const between=xml.slice(last,para.index);
        table+=num(/<w:tbl(?=[\s>])/g,between);
        if(between.includes('</w:tbl>') || /<w:tbl(?=[\s>])/.test(between)) row=0;
        row+=num(/<w:tr(?=[\s>])/g,between);
        last=para.index+para[0].length;
        const runs=tokens(para[0],/(<w:t(?:\s+[^>]*?)?>)([^<]*)<\/w:t>/g,para.index);
        if(!runs.length)continue;
        const text=runs.map(r=>r.text).join('');
        const defaultGroup=!body?(file.includes('header')?'Header':'Footer'):row?'Table '+table+' · Row '+row:'Document';
        if(fallback && body) {
          for(const run of runs){
            if(!clean(run.text))continue;
            const value=run.text;
            const i=add(defaultGroup,nice(clean(value)),value,value.length>46);
            editToken(run,0,value.length,i);
          }
        } else {
          for(const m of text.matchAll(/\[([^\[\]]+)\]/g)){
            if(!clean(m[1]))continue;
            const prompt=labelFor(clean(m[1]));
            const contact=/^(office address|city,? state|business email|office phone|website)/i.test(prompt);
            const before=text.slice(0,m.index).trim();
            const context=/^[A-Z][ A-Z-]{1,18}$/.test(before)?labelFor(before)+' · ':'';
            const group=contact?'Contact details (optional)':defaultGroup;
            const label=prompt==='Illustrative project'?'Project name or status':context+prompt;
            const id=group+'|'+label;
            let index=!body?shared.get(id):undefined;
            if(index===undefined){
              index=add(group,label,'',prompt.length>35 || /^(recipient|message|notes|comments|address)/i.test(prompt),true);
              if(!body)shared.set(id,index);
            }
            let k=0,first=true;
            // A prompt can span multiple styled XML runs, including adjacent prompts in one paragraph.
            for(const run of runs) {
              const a=Math.max(0,m.index-k), b=Math.min(run.text.length,m.index+m[0].length-k);
              if(a<b){editToken(run,a,b,index);run.edits.at(-1).continued=!first;first=false}
              k+=run.text.length;
            }
            seen++;
          }
        }
        nodes.push(...runs.filter(r=>r.edits.length));
      }
      return seen;
    }
    function parseSlide(file,xml,nodes) {
      const group='Slide '+Number(file.match(/slide(\d+)\.xml/)[1]);
      let heads=[];
      let shapeName='', shapeNo=0, runNo=0, row=0, cell=0;
      const line=/<p:(?:sp|graphicFrame)(?=[\s>])[^>]*>|<p:cNvPr\b[^>]*>|<a:(?:tr|tc)(?=[\s>])[^>]*>|(<a:t(?:\s+[^>]*?)?>)([^<]*)<\/a:t>/g;
      for(const m of xml.matchAll(line)){
        if(!m[1]){
          if(m[0].startsWith('<p:cNvPr')){
            const full=decode(m[0].match(/\bname="([^"]*)"/)?.[1]||'');
            shapeName=nice(clean(full));runNo=0;row=0;cell=0;heads=[];
          }else if(m[0].startsWith('<a:tr')){row++;cell=0}
          else if(m[0].startsWith('<a:tc'))cell++;
          else {shapeNo++;runNo=0;row=0;cell=0}
          continue;
        }
        const raw=decode(m[2]);
        if(!clean(raw))continue;
        const localBefore=xml.slice(Math.max(0,m.index-4500),m.index);
        if(localBefore.lastIndexOf('<a:fld ')>localBefore.lastIndexOf('</a:fld>'))continue;
        const begin=localBefore.search(/<a:r(?=[\s>])[^>]*>(?:(?!<\/a:r>)[\s\S])*$/);
        const style=begin>=0?localBefore.slice(begin):'';
        const node={index:m.index,length:m[0].length,start:m[1],text:raw,style,edits:[]};
        const match=raw.match(/^\s*\[([^\[\]]+)\]\s*$/);
        const base=match?labelFor(clean(match[1])):(shapeName||'Text '+shapeNo);
        runNo++;
        if(row===1 && !heads[cell]) heads[cell]=nice(clean(raw));
        const label=row
          ? row===1 ? 'Heading · Column '+cell : 'Row '+row+' · '+(heads[cell]||('Column '+cell))
          : base+(runNo>1?' · '+runNo:'');
        const i=add(group,label,match?'':raw,!!style&&(raw.length>46||/description|body|note|summary|detail/i.test(base)),!!match);
        editToken(node,0,raw.length,i);
        nodes.push(node);
      }
    }
    for(const file of parts){
      const xml=await zip.file(file).async('string'), nodes=[];
      if(word){
        if(!parseWord(file,xml,nodes) && file==='word/document.xml'){
          fallback=true;
          parseWord(file,xml,nodes);
        }
      }else parseSlide(file,xml,nodes);
      if(nodes.length)documents.push({file,xml,nodes});
    }
    // Distinguish sequential repeated labels without merging independent values.
    const counts=new Map(), order=new Map();
    for(const field of fields){
      const k=field.group+'|'+field.label;
      counts.set(k,(counts.get(k)||0)+1);
    }
    for(const field of fields){
      const k=field.group+'|'+field.label;
      if(counts.get(k)>1){
        const ordinal=(order.get(k)||0)+1;order.set(k,ordinal);
        field.label+=' · '+ordinal;
      }
    }
    const defaults=fields.map(f=>f.value);
    async function save(values) {
      const out=await JSZip.loadAsync(buffer);
      if(contentTypes!==originalTypes)out.file('[Content_Types].xml',contentTypes);
      for(const {file,xml,nodes} of documents){
        const chunks=[];let cursor=0;
        for(const node of nodes){
          let result=node.text;
          for(let k=node.edits.length-1;k>=0;k--){
            const e=node.edits[k], raw=values[e.i];
            if(raw==null) continue;
            const v=String(raw).replace(/\r\n?/g,'\n');
            if(v===defaults[e.i] || (prompts.has(e.i)&&!v.trim()))continue;
            let insertion=e.continued?'':v;
            // A title can contain separate bold and italic runs separated only by a trailing space.
            if(insertion && !prompts.has(e.i)){
              const original=defaults[e.i];
              if(!/^\s/.test(insertion)) insertion=(original.match(/^\s+/)?.[0]||'')+insertion;
              if(!/\s$/.test(insertion)) insertion+=original.match(/\s+$/)?.[0]||'';
            }
            result=result.slice(0,e.start)+insertion+result.slice(e.end);
          }
          if(result===node.text)continue;
          const start=word&&!node.start.includes('xml:space=')?node.start.slice(0,-1)+' xml:space="preserve">':node.start;
          const end=word?'</w:t>':'</a:t>';
          const separator=word?'</w:t><w:br/>'+start:node.style?'</a:t></a:r><a:br/>'+node.style+start:' ';
          const updated=start+result.split('\n').map(esc).join(separator)+end;
          chunks.push(xml.slice(cursor,node.index),updated);
          cursor=node.index+node.length;
        }
        if(cursor){chunks.push(xml.slice(cursor));out.file(file,chunks.join(''))}
      }
      const bytes=await out.generateAsync({type:'uint8array',compression:'DEFLATE',compressionOptions:{level:4}});
      return new Blob([bytes],{type:mime});
    }
    return {fields,save};
  };
})();
