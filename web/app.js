'use strict';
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
  let kind=path.split('.').pop();
  parent.append(a(r.edit.length>1?(kind==='pdf'?'Fill PDF':'Edit Word'):'Edit a copy','edit.html?id='+r.id+'&kind='+kind,'start'));
 }
 for(const file of r.files){
  const e=file.ext, label=({docx:'Example DOCX',dotx:'Template DOTX',pptx:'Example PPTX',potx:'Template POTX',txt:file.label,html:r.group==='Email'?'Edit email':r.group==='Library'?'Open study':'Edit photos'})[e]||
   ((e==='pdf'&&!/PDF|proof|form/i.test(file.label))?file.label+' PDF':file.label);
  const f=a(label,file.path,e==='html'?'start':'');f.title=file.path.split('/').pop();
  if(['dotx','docx','pptx','potx','ttf'].includes(e)) f.download=file.path.split('/').pop();
  if(e==='pdf')f.setAttribute('aria-label',r.title+' · '+label);
  parent.append(f);
 }
};
function line(r){
 const el=create('div',undefined,'listrow'),h=create('div'),l=create('div',undefined,'rowbuttons');
 h.append(create('span',r.theme+'  /  '+r.group,'meta'),create('strong',r.title));links(r,l);el.append(h,l);return el;
}
for(const [title,items] of [
 ['Memos and project records',['Executive-Memo','Decision-Record','Meeting-Minutes','Site-Visit','Status-Report','Transmittal','Brief-Form']],
 ['Planning tools and fillable letterhead',['Phasing-Study','Project-Intake','Exhibit-Register','Fillable-Letterhead']],
 ['Photography and logos',['Logo','Logo-Reverse','Aircraft','Tower','Apron','Field-Team','Brand-Folder']],
 ['Design references and typefaces',['Compare','Brand-Guide','Express-Letterhead','Fonts']]
]){
 const details=create('details');details.append(create('summary',title));
 for(const key of items){const r=ampItems.find(x=>x.key===key);if(r)details.append(line(r))}
 by('records').append(details)
}
function display(n){
 const key=select.value;
 box.dataset.mode=key==='libraries'?(n===0?'wide':'phone'):key==='Briefing'?'slide':['Photo-Study','Tabloid-Exhibit'].includes(key)?'tabloid':'letter';
 box.replaceChildren(...directions.map((style,i)=>{
  const fig=create('figure'), l=create('figcaption',undefined,'links'),image=new Image(), heading=create('h3',style);
  const site=key==='libraries',r=ampItems.find(o=>o.theme===style&&o.key===key);
  const proof=site?style+'/SharePoint/index.html':r.files.find(f=>f.ext==='pdf').path;
  const wrap=a('',proof,'frame');image.alt=style+' '+(site?'library':r.title)+' preview';
  image.decoding='async';if(i>0)image.loading='lazy';
  image.src=site?'web/previews/'+style+(n===0?'1440':'390')+'.jpg':r.pages[n];
  wrap.append(image);
  if(site)l.append(a('Open '+style,proof,'start'));else links(r,l);
  fig.append(heading,wrap,l);return fig;
 }));
 [...tools.children].forEach((e,i)=>e.setAttribute('aria-pressed',String(i===n)));
}
function change(key){
 let item=groups.find(g=>g[0]===key)||groups[0];
 select.value=item[0];by('note').textContent=item[2];
 const labels=item[0]==='libraries'?['Desktop','Phone']:item[0]==='Briefing'?['Slide 1','Slide 2','Slide 3','Slide 4','Slide 5']:[];
 tools.replaceChildren(...labels.map((text,i)=>{let b=create('button',text);b.onclick=()=>display(i);return b}));
 document.querySelectorAll('#quick a').forEach(el=>el.toggleAttribute('aria-current',el.hash==='#'+item[0]));
 display(0);
}
const norm=t=>t.toLowerCase().replace(/[×]/g,'x').replace(/11[\sx-]*17|17[\sx-]*11/g,'tabloid').replace(/[^a-z0-9]+/g,' ').trim();
const index=ampItems.map(r=>norm([r.title,r.group,r.theme,r.key,r.desc,...r.files.flatMap(f=>[f.path,f.label]),r.key.includes('Exhibit')||r.key==='Photo-Study'||r.key==='Exhibit-Register'||r.key==='Phasing-Study'?'11x17 17x11 exhibits tabloid landscape':'',r.key==='Briefing'?'slides power point presentations':'',r.title.match(/memo/i)?'memos memorandum':'',r.group==='Word'?'documents':''].join(' ')));
function filter(){
 const words=norm(search.value).split(' ').filter(Boolean);
 by('home').hidden=!!words.length;by('lookup').hidden=!words.length;
 if(!words.length)return;
 const results=ampItems.filter((o,i)=>words.every(t=>index[i].includes(t)));
 by('matches').textContent=results.length?(results.length+' matching '+(results.length===1?'resource':'resources')):'No results. Try memo, exhibits or PowerPoint.';
 by('results').replaceChildren(...results.map(line));
}
by('clear').onclick=()=>{search.value='';filter();search.focus()};
search.oninput=filter;
function go(jump){
 const hash=location.hash.slice(1);search.value='';filter();
 if(hash==='Shared'){by('shared').scrollIntoView();return}
 change(hash);
 if(jump&&groups.some(g=>g[0]===hash)) by('collection').scrollIntoView();
}
select.onchange=()=>{location.hash=select.value;change(select.value)};
window.addEventListener('hashchange',()=>go(true));
document.addEventListener('click',e=>{const l=e.target.closest('a[href^="#"]');if(l&&l.hash===location.hash)go(true)});
go(!!location.hash);
let timer;
by('share').onclick=async()=>{
 const url=new URL('.',location.href).href;
 if(location.protocol==='file:'){alert('Sharing a web link requires the hosted site.');return}
 try{
  if(navigator.share){await navigator.share({title:'AMP+ Resource Library',url});return}
  await navigator.clipboard.writeText(url);by('message').textContent='Library link copied';by('message').hidden=false;
  clearTimeout(timer);timer=setTimeout(()=>by('message').hidden=true,3000);
 }catch(err){if(err.name!=='AbortError')prompt('Copy the library link',url)}
};
