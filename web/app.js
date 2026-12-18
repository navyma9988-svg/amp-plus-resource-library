'use strict';
let catalog=window.ampItems;
const updates=window.AMPUpdates||{href:file=>file.path,watch:()=>{}};
const by=id=>document.getElementById(id);
const create=(tag,str,c)=>{let e=document.createElement(tag);if(str!==undefined)e.textContent=str;if(c)e.className=c;return e};
const a=(label,url,c)=>{let e=create('a',label,c);e.href=url;return e};
const groups=[
 ['libraries','Design libraries','Explore the collection in three styles, or choose a template above to start editing.','HTML'],
 ['Memorandum','Word memorandums','Start a new memo or read a complete example.','Word'],
 ['Letterhead','Word letterheads','Change the five contact lines, recipient and letter, then save your copy.','Word'],
 ['Project-Brief','Project briefs','Compare alternatives and explain your recommendation.','Word'],
 ['Meeting-Agenda','Meeting agendas','Build a one-hour agenda with leads and expected outcomes.','Word'],
 ['Briefing','PowerPoint briefings','Five slides in each design. Select a slide to compare the layouts.','PowerPoint'],
 ['Tabloid-Exhibit','11 × 17 exhibits','Landscape PowerPoint sheets with editable text, replaceable photos and print proofs.','PowerPoint'],
 ['Photo-Study','11 × 17 photo exhibits','Replace photos and captions in the browser, then save or print a copy.','Interactive'],
 ['Decision','Decision memos','Fill a decision memo and save your own editable PDF.','PDF'],
 ['Agenda','Workshop forms','Enter times, topics and responsibilities for your next meeting.','PDF'],
 ['Review-Request','Review requests','Personalize the subject and message, then copy them to email.','Email'],
 ['Workshop-Follow-Up','Follow-up emails','Assign owners and deadlines after the workshop.','Email'],
 ['Workshop','Workshop invitations','Import the PDF in Adobe Express and check it against the PNG.','Adobe Express']
];
const directions=['Horizon','Airside','Signal'];
const select=by('family'), box=by('pieces'), tools=by('toggles'), search=by('search');
for(const [k,t,,format] of groups){
 select.add(new Option(t,k));
 const el=a(t,'#'+k);el.append(create('small',format)); by('index').append(el);
}
const links=(r,parent)=>{
 for(const path of r.edit){
  const kind=path.split('.').pop().toLowerCase();
  parent.append(a(r.edit.length>1?(kind==='pdf'?'Fill PDF':'Edit Word'):'Edit a copy','edit.html?id='+r.id+'&kind='+kind,'start'));
 }
 for(const file of r.files){
  const e=file.ext, label=r.custom?'Download '+e.toUpperCase():({docx:'Example DOCX',dotx:'Template DOTX',pptx:'Example PPTX',potx:'Template POTX',txt:file.label,html:r.group==='Email'?'Edit email':r.group==='Library'?'Open study':'Edit photos'})[e]||
   ((e==='pdf'&&!/PDF|proof|form/i.test(file.label))?file.label+' PDF':file.label);
  const f=a((file.updated&&!r.custom?'Updated · ':'')+label,updates.href(file),e==='html'?'start':'');f.title=file.path.split('/').pop();
  if(r.custom || ['dotx','docx','pptx','potx','ttf'].includes(e)) f.download=file.updated?r.title+'.'+e:file.path.split('/').pop();
  if(e==='pdf')f.setAttribute('aria-label',r.title+' · '+label);
  parent.append(f);
 }
};
function line(r){
 const el=create('div',undefined,'listrow'),h=create('div'),l=create('div',undefined,'rowbuttons');
 const title=action(r.title,e=>showRecord(r,e.currentTarget),'recordTitle');
 h.append(create('span',r.theme+'  /  '+r.group,'meta'),title,recordTools(r));links(r,l);el.append(h,l);return el;
}
function shared() {
 const wasOpen=[...by('records').children].map(node=>node.open);
 by('records').replaceChildren();
 for(const [title,items] of [
 ['Memos and project records',['Executive-Memo','Decision-Record','Meeting-Minutes','Site-Visit','Status-Report','Transmittal','Brief-Form']],
 ['Planning tools and fillable letterhead',['Phasing-Study','Project-Intake','Exhibit-Register','Fillable-Letterhead']],
 ['Photography and logos',['Logo','Logo-Reverse','Aircraft','Tower','Apron','Field-Team','Brand-Folder']],
 ['Design references and typefaces',['Compare','Brand-Guide','Express-Letterhead','Fonts']]
]){
 const details=create('details');details.append(create('summary',title));
 for(const key of items){const r=catalog.find(x=>x.key===key);if(r)details.append(line(r))}
 details.open=!!wasOpen[by('records').childElementCount];by('records').append(details)
 }
}
function display(n){
 const key=select.value;
 box.dataset.mode=key==='libraries'?(n===0?'wide':'phone'):key==='Briefing'?'slide':['Photo-Study','Tabloid-Exhibit'].includes(key)?'tabloid':'letter';
 box.replaceChildren(...directions.map((style,i)=>{
  const fig=create('figure'), l=create('figcaption',undefined,'links'),image=new Image(), heading=create('h3',style);
  const site=key==='libraries',r=catalog.find(o=>o.theme===style&&o.key===key);
  const proof=site?style+'/SharePoint/index.html':r.files.find(f=>f.ext==='pdf').path;
  const wrap=a('',proof,'frame');image.alt=style+' '+(site?'library':r.title)+' preview';
  image.decoding='async';if(i>0)image.loading='lazy';
  image.src=site?'web/previews/'+style+(n===0?'1440':'390')+'.jpg':r.pages[n];
  wrap.append(image);
  if(site)l.append(a('Open '+style,proof,'start'));else {links(r,l);l.append(recordTools(r))}
  fig.append(heading,wrap);if(r?.updated)fig.append(create('p','Original design preview','muted'));fig.append(l);return fig;
 }));
 updatePins();
 [...tools.children].forEach((e,i)=>e.setAttribute('aria-pressed',String(i===n)));
}
function change(key){
 let item=groups.find(g=>g[0]===key)||groups[0];
 select.value=item[0];by('note').textContent=item[2];
 const labels=item[0]==='libraries'?['Desktop','Phone']:item[0]==='Briefing'?['Slide 1','Slide 2','Slide 3','Slide 4','Slide 5']:[];
 tools.replaceChildren(...labels.map((text,i)=>{let b=create('button',text);b.onclick=()=>display(i);return b}));
 document.querySelectorAll('#quick a').forEach(el=>el.toggleAttribute('aria-current',el.hash==='#'+item[0]));
 display(item[0]==='libraries' && window.matchMedia('(max-width:760px)').matches ? 1 : 0);
}
const norm=t=>t.toLowerCase().normalize('NFKD').replace(/[\u0300-\u036f]/g,'').replace(/[×]/g,'x').replace(/11[\sx-]*17|17[\sx-]*11/g,'tabloid').replace(/[^\p{L}\p{N}]+/gu,' ').trim();
const buildIndex=()=>catalog.map(r=>norm([r.title,r.group,r.theme,r.key,r.desc,...r.files.flatMap(f=>[f.path,f.label]),r.key.includes('Exhibit')||r.key==='Photo-Study'||r.key==='Exhibit-Register'||r.key==='Phasing-Study'?'11x17 17x11 exhibits tabloid landscape':'',r.key==='Briefing'?'slides power point presentations':'',r.title.match(/memo/i)?'memos memorandum':'',r.files.some(f=>['dotx','docx'].includes(f.ext))?'word documents':'',r.files.some(f=>['potx','pptx'].includes(f.ext))?'powerpoint slides deck ppt':'',r.key==='Photo-Study'?'photo exhibit':'',r.edit.length?'editable':''].join(' ')));
let index=buildIndex();
// Only public record identifiers are bookmarked. Never put form data or searches in a shared URL.
const format=by('format'),design=by('design'),editable=by('editable'),detail=by('detail');
const savedKey='amp-catalog:bookmarks:v1';
let savedOnly=false,showAll=false,openId='',currentPage=0,returnFocus=null,backHash='',timer;
function readBookmarks(){
 try{
  const ids=JSON.parse(localStorage.getItem(savedKey)||'[]');
  return new Set(Array.isArray(ids)?ids.filter(id=>typeof id==='string' && /^[a-z0-9-]+$/i.test(id)):[]);
 }catch{return new Set()}
}
let bookmarks=readBookmarks();
function notice(t){
 if(detail.open){by('detailNote').textContent=t;return}
 by('message').textContent=t;by('message').hidden=false;
 clearTimeout(timer);timer=setTimeout(()=>by('message').hidden=true,4400);
}
function updatePins(){
 const n=catalog.filter(r=>bookmarks.has(r.id)).length;
 by('savedCount').textContent=n?String(n):'';
 for(const b of document.querySelectorAll('button.pin')){
  const active=bookmarks.has(b.dataset.id);
  b.textContent=active?'Saved ✓':'Save';b.setAttribute('aria-pressed',String(active));
  b.setAttribute('aria-label',(active?'Remove from saved':'Save template')+' · '+b.dataset.label);
 }
}
function action(label,handler,cls=''){
 const button=create('button',label,cls);button.type='button';button.onclick=handler;return button;
}
function pin(r){
 const b=action('Save',()=>{
  const add=!bookmarks.has(r.id);
  if(add)bookmarks.add(r.id);else bookmarks.delete(r.id);
  try{
   localStorage.setItem(savedKey,JSON.stringify([...bookmarks]));
   notice(add?'Saved in this browser.':'Removed from saved templates.');
  }catch{notice('Browser storage is unavailable. Changes last until this tab closes.')}
  if(savedOnly)filter();
  updatePins();
  if(!b.isConnected&&!detail.open)by('saved').focus({preventScroll:true});
 },'pin');
 b.dataset.id=r.id;b.dataset.label=r.theme+' · '+r.title;
 return b;
}
window.addEventListener('storage',event=>{
 if(event.key!==savedKey&&event.key!==null)return;
 bookmarks=readBookmarks();if(savedOnly)filter();updatePins();
});
function recordTools(r){
 const tools=create('div',undefined,'recordTools');
 const more=action('View details',e=>showRecord(r,e.currentTarget));
 more.setAttribute('aria-label','View details · '+r.theme+' · '+r.title);
 tools.append(more,pin(r));return tools;
}
function matchesFormat(r){
 const has=(...ext)=>r.files.some(f=>ext.includes(f.ext));
 switch(format.value){
  case 'Word':return has('dotx','docx');
  case 'PowerPoint':return has('potx','pptx');
  case 'Excel':return has('xlsx','xltx');
  case 'PDF':return has('pdf');
  case 'Images':return has('jpg','jpeg','png');
  case 'Email':return r.group==='Email';
  case '11 × 17':return ['Tabloid-Exhibit','Photo-Study','Exhibit-Register','Phasing-Study'].includes(r.key)||norm(r.title).includes('tabloid');
  default:return true;
 }
}
function hasEditor(r){return r.edit.length>0 || r.files.some(f=>f.ext==='html')}
function refinements(open){
 by('refine').hidden=!open;by('filters').setAttribute('aria-expanded',String(open));
}
function clearFilters(){
 format.value=design.value='';editable.checked=false;
}
function restoreBase(){
 const suffix=location.hash.startsWith('#file/')?'':location.hash;
 if(suffix==='#all'||suffix==='#saved'||!suffix) history.replaceState(null,'',location.pathname+location.search);
}
function filter(){
 const words=norm(search.value).split(' ').filter(Boolean);
 const filtered=!!(format.value||design.value||editable.checked);
 const looking=!!(words.length||filtered||savedOnly||showAll);
 by('filterLabel').textContent=filtered?'Filters · '+[format.value,design.value,editable.checked].filter(Boolean).length:'Filters';
 by('home').hidden=looking;by('lookup').hidden=!looking;
 by('Latest').hidden=looking||!by('published').childElementCount;
 by('saved').setAttribute('aria-pressed',String(savedOnly));
 by('filters').classList.toggle('applied',filtered);
 if(!looking){by('results').replaceChildren();return}
 const results=catalog.filter((r,i)=>
   (!savedOnly||bookmarks.has(r.id))&&(!design.value||design.value===r.theme)&&
   (!editable.checked||hasEditor(r))&&matchesFormat(r)&&words.every(t=>index[i].includes(t)));
 const heading=by('resultTitle');
 heading.replaceChildren(savedOnly?'Saved ':words.length?'Search ':'All ',create('em',words.length&&!savedOnly?'results':'templates'));
 const empty=savedOnly&&!bookmarks.size?'Tap Save beside a template to keep it in this browser.':'No matches. Try a shorter search or clear the filters.';
 by('matches').textContent=results.length?(results.length+' matching '+(results.length===1?'resource':'resources')):empty;
 by('results').replaceChildren(...results.map(line));updatePins();
}
function clearListing(){
 savedOnly=showAll=false;search.value='';clearFilters();refinements(false);
}
by('clear').onclick=()=>{restoreBase();clearListing();filter();search.focus()};
by('filters').onclick=()=>{
 refinements(by('refine').hidden);
 showAll=!by('refine').hidden||location.hash==='#all';
 filter();
};
by('saved').onclick=()=>{
 savedOnly=!savedOnly;
 if(savedOnly){search.value='';clearFilters();refinements(false);showAll=false}
 else restoreBase();
 filter();
};
by('resetFilters').onclick=()=>{clearFilters();filter()};
for(const f of [design,format,editable])f.onchange=filter;
search.oninput=filter;

async function share(r,copyOnly=false){
 if(location.protocol==='file:'){notice('Use the hosted library to share a link.');return}
 const url=new URL('.',location.href);
 if(r)url.hash='file/'+r.id;
 try{
  if(!copyOnly&&navigator.share){await navigator.share({title:r?'AMP+ · '+r.title:'AMP+ Resource Library',url:url.href});return}
  await navigator.clipboard.writeText(url.href);notice(r?'Template link copied.':'Library link copied.');
 }catch(err){if(err.name!=='AbortError')prompt('Copy this link',url.href)}
}
by('share').onclick=()=>share();
function drawDetail(){
 const r=catalog.find(item=>item.id===openId);
 by('detailLinks').replaceChildren();by('detailActions').replaceChildren();
 by('detailNote').textContent='';
 if(!r){
  by('detailMeta').textContent='AMP+ resource library';by('art').hidden=true;
  by('detailTitle').textContent=updates.failed?'Connection unavailable':!updates.revision&&location.protocol!=='file:'?'Checking the library…':'Template unavailable';
  by('summaryText').textContent=updates.failed?'Reconnect and try this link again.':'Close this view to search the library.';
  return;
 }
 by('detailMeta').textContent=r.theme+'  /  '+r.group;
 by('detailTitle').textContent=r.title;by('summaryText').textContent=r.desc;
 const sample=by('sample');
 const pages=r.custom&&r.pages[0]==='web/icon-512.png'?
   (['png','jpg','jpeg'].includes(r.files[0].ext)?[updates.href(r.files[0])]:[]):r.pages;
 by('art').hidden=!pages.length;by('turns').hidden=pages.length<2;
 const renderPage=delta=>{
  currentPage=(currentPage+delta+pages.length)%pages.length;
  sample.alt=r.title+' · Preview '+(currentPage+1);sample.src=pages[currentPage];
  by('pageNo').textContent=(currentPage+1)+' of '+pages.length;
 };
 if(pages.length){
  sample.onerror=()=>{by('art').hidden=true;by('detailNote').textContent='Preview unavailable. You can still open the file.'};
  renderPage(0);
 }else by('detailNote').textContent='Download to preview this file in its original app.';
 by('prevPage').onclick=()=>renderPage(-1);by('nextPage').onclick=()=>renderPage(1);
 if(!r.custom&&r.updated)by('detailNote').textContent='The image shows the original design. Downloads use the latest version.';
 if(updates.failed)by('detailNote').textContent='Update check failed. This file may be an older version.';
 by('detailActions').append(pin(r),action('Copy link',()=>share(r,true)));
 if(navigator.share)by('detailActions').append(action('Share',()=>share(r)));
 if(window.AMPCopy && r.files.some(f=>AMPCopy.supported(f.ext))){
  const save=action('Save a copy',()=>AMPCopy.original(r,updates),'text');
  save.id='driveCopy';by('detailLinks').append(save);
 }
 links(r,by('detailLinks'));updatePins();
}
function showRecord(r,button){
 returnFocus=button;backHash=location.hash;
 history.pushState({ampDetail:true},'', '#file/'+r.id);
 openId=r.id;currentPage=0;drawDetail();detail.showModal();detail.scrollTop=0;
}
function dismiss(){
 if(history.state?.ampDetail&&location.hash.startsWith('#file/'))history.back();
 else{history.replaceState(null,'',location.pathname+location.search);closeRecord()}
}
function closeRecord(){
 openId='';detail.close();
 // Deep links can open before the main gallery has been requested.
 if(!box.childElementCount)change('libraries');
 if(returnFocus?.isConnected)returnFocus.focus({preventScroll:true});
 else search.focus({preventScroll:true});
 returnFocus=null;
}
by('closeDetail').onclick=dismiss;
detail.oncancel=e=>{e.preventDefault();dismiss()};
function go(jump){
 const hash=location.hash.slice(1);
 if(hash.startsWith('file/')){
  openId=hash.slice(5);currentPage=0;drawDetail();
  if(!detail.open)detail.showModal();
  detail.scrollTop=0;
  return;
 }
 if(detail.open){
  closeRecord();
  if(location.hash===backHash)return;
 }
 clearListing();showAll=hash==='all';savedOnly=hash==='saved';
 if(showAll)refinements(true);
 filter();change(hash);updatePins();
 if(hash==='Latest'){by('Latest').scrollIntoView();return}
 if(hash==='Shared'){by('shared').scrollIntoView();return}
 if(jump&&(showAll||savedOnly||groups.some(g=>g[0]===hash))) by('collection').scrollIntoView();
}
select.onchange=()=>{if(location.hash==='#'+select.value)change(select.value);else location.hash=select.value};
window.addEventListener('hashchange',()=>go(true));
document.addEventListener('click',e=>{const l=e.target.closest('a[href^="#"]');if(l&&l.hash===location.hash)go(true)});
shared();go(!!location.hash);
let expanded=false;
function latest(){
 const updates=catalog.filter(r=>r.updated).sort((a,b)=>b.updated-a.updated);
 by('published').replaceChildren(...updates.slice(0,expanded?updates.length:3).map(line));
 by('moreUpdates').hidden=updates.length<=3;
 by('moreUpdates').textContent=expanded?'Show fewer':'All updates ('+updates.length+')';
}
by('moreUpdates').onclick=()=>{expanded=!expanded;latest()};
let first=true;
updates.watch((items,state)=>{
 by('sync').hidden=!state.error;
 by('sync').textContent=state.error?'Cannot check for new templates. Showing the last available library. ':'';
 if(state.error){
  const retry=action('Retry',async()=>{retry.disabled=true;await updates.poll(true);retry.disabled=false});
  by('sync').append(retry);
 }
 if(items!==catalog && (items.some(x=>x.updated)||catalog.some(x=>x.updated))){
  catalog=items;index=buildIndex();latest();shared();filter();updatePins();
  if(select.value!=='libraries')display(Math.max(0,[...tools.children].findIndex(b=>b.getAttribute('aria-pressed')==='true')));
  if(first&&location.hash==='#Latest')by('Latest').scrollIntoView();
 }
 if(detail.open)drawDetail();
 first=false;
});
