const dirs=[];
'use strict';
const $=id=>document.getElementById(id);
const S=Object.assign({pat:'{date}_{org}_{type}_{topic}',ocr:true,ep:'',mdl:'',key:''},JSON.parse(localStorage.fnSettings||'{}'));if(!S.v2){S.pat='{date}_{org}_{type}_{topic}';S.ocr=true;S.v2=1;localStorage.fnSettings=JSON.stringify(S)}
const CDN={pdf:'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',
 pdfw:'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js',
 mammoth:'https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.6.0/mammoth.browser.min.js',
 xlsx:'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',
 tess:'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js'};
const loaded={};
function lib(u){return loaded[u]||(loaded[u]=new Promise((ok,no)=>{const s=document.createElement('script');s.src=u;s.onload=ok;s.onerror=()=>no(new Error('Could not load reader (offline?)'));document.head.appendChild(s)}))}
if('serviceWorker'in navigator)navigator.serviceWorker.getRegistrations().then(rs=>rs.forEach(r=>r.unregister()));

// ---------- reading ----------
const ext=n=>(n.match(/\.([^.]+)$/)||['',''])[1].toLowerCase();
async function readText(f){
 const e=ext(f.name),t=f.type;
 if(e==='pdf'||t==='application/pdf'){await lib(CDN.pdf);pdfjsLib.GlobalWorkerOptions.workerSrc=CDN.pdfw;
  const doc=await pdfjsLib.getDocument({data:await f.arrayBuffer()}).promise;let out='';
  for(let i=1;i<=Math.min(doc.numPages,8);i++){const c=await(await doc.getPage(i)).getTextContent();out+=c.items.map(x=>x.str+(x.hasEOL?'\n':' ')).join('')+'\n'}
  return {text:out,info:doc.numPages+' page(s)'}}
 if(e==='docx'){await lib(CDN.mammoth);const r=await mammoth.extractRawText({arrayBuffer:await f.arrayBuffer()});return {text:r.value}}
 if(['xlsx','xls','xlsm','ods'].includes(e)){await lib(CDN.xlsx);const wb=XLSX.read(await f.arrayBuffer());
  return {text:wb.SheetNames.slice(0,3).map(n=>'Sheet '+n+'\n'+XLSX.utils.sheet_to_csv(wb.Sheets[n]).slice(0,4000)).join('\n'),info:wb.SheetNames.length+' sheet(s)'}}
 if(t.startsWith('image/')||['ico','bmp','gif','webp','svg','tif','tiff','heic'].includes(e)){let txt='',cap='',title='';const src=f;f=await toPng(f);
  if(S.ocr){setStat('Reading '+f.name+' (first time downloads the vision model, a few hundred MB)...');let fl=null;try{fl=await florence(f,'<OCR>')}catch(x){console.warn(x)}if(fl!==null){fl=fl.replace(/\s+/g,' ').trim();const wc=fl.split(' ').filter(Boolean).length;if(/[A-Za-z]{3,}/.test(fl)){if(wc<=6)title=fl.toLowerCase().replace(/\b\w/g,m=>m.toUpperCase());else txt=fl}}else{await lib(CDN.tess);const o=await ocrBest(f);txt=o.txt;title=o.title}}
  if(!txt&&!title){setStat('Looking at the picture '+f.name+' (first time downloads ~250 MB model)...');try{cap=await florence(f,'<CAPTION>')}catch(e){try{cap=await caption(f)}catch(x){cap=''}}}
  let brand='';lastGuess='';if(!txt&&!title){try{setStat('Checking for known logos...');brand=await logoMatch(f)}catch(x){console.warn(x)}}
  return {text:txt,caption:cap,title,brand,guess:lastGuess,info:brand?'Image, recognized as '+brand+' logo':title&&!txt?'Image, title text read':txt?'Image, text read by OCR':(cap?'Image, described on device':'Image (no text or recognizable content found)')}}
 if(t.startsWith('text/')||['txt','md','csv','json','xml','html','htm','log','eml','ini','yml','yaml','js','py','sql','ps1','bat'].includes(e)){
  let s=await f.slice(0,200000).text();if(['html','htm','eml'].includes(e))s=s.replace(/<style[\s\S]*?<\/style>|<script[\s\S]*?<\/script>/gi,' ').replace(/<[^>]+>/g,' ').replace(/&nbsp;/g,' ');return {text:s}}
 return {text:'',info:'This file type cannot be read; name is based on file details'}}

// ---------- understanding (built-in rules) ----------
const TYPES=[['Invoice',/\binvoice\b/i],['Receipt',/\breceipt\b|thank you for your (purchase|order)/i],['Statement',/\bstatement\b|statement period|account summary/i],
 ['Bill',/\bamount due\b|\bbill(ing)? (date|period)\b|pay by/i],['W-2',/\bW-2\b|wage and tax statement/i],['1099',/\b1099(-[A-Z]+)?\b/],['Tax-Return',/form 1040|tax return/i],
 ['IRS-Notice',/internal revenue service|\bIRS\b/],['Policy',/\bpolicy (number|period)|declarations? page|coverage/i],['Claim',/\bclaim (number|no)/i],
 ['Contract',/\bagreement\b|\bcontract\b|hereinafter|terms and conditions/i],['Lease',/\blease\b/i],['Notice',/\bnotice\b/i],['Pay-Stub',/pay (stub|statement)|earnings statement|net pay/i],
 ['Resume',/\b(resume|curriculum vitae)\b|work experience|professional summary/i],['Lab-Results',/\blab(oratory)? results?\b|specimen|reference range/i],
 ['Prescription',/\bprescription\b|\brx\b/i],['Passport',/\bpassport\b/i],['Visa-Immigration',/\bUSCIS\b|I-797|I-485|I-765|H-1B|approval notice/i],
 ['Bank-Letter',/\bbank\b/i],['Report',/\breport\b/i],['Letter',/\bdear\b|sincerely/i],['Photo',/^$/]];
const ORGS=['IRS','USCIS','American Family','GoodLeap','T-Mobile','Verizon','AT&T','Comcast','Xfinity','Chase','Bank of America','Wells Fargo','Citi','Capital One','American Express','Discover','SoFi','Mercury','State Farm','Geico','Progressive','Allstate','Amazon','Apple','Google','Microsoft','Costco','Target','Walmart','Kaiser','Quest','LabCorp','Oshi','Edison','SoCalGas','LADWP','Fidelity','Vanguard','Schwab','Robinhood','PayPal','Venmo','Instarem','Dropbox','Netflix','Hulu','DMV','EY','Ernst & Young','UPS','FedEx','USPS'];
const MON={jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,sept:9,oct:10,nov:11,dec:12};
const pad=n=>String(n).padStart(2,'0');
function findDate(t){
 const c=[];let m;const ok=(y,mo,d)=>y>1980&&y<2100&&mo>=1&&mo<=12&&d>=1&&d<=31;
 const r1=/\b(20\d\d|19\d\d)[-\/.](\d{1,2})[-\/.](\d{1,2})\b/g;while(m=r1.exec(t))if(ok(+m[1],+m[2],+m[3]))c.push([m.index,+m[1],+m[2],+m[3]]);
 const r2=/\b(\d{1,2})[\/-](\d{1,2})[\/-](\d{2,4})\b/g;while(m=r2.exec(t)){let y=+m[3];if(y<100)y+=2000;if(ok(y,+m[1],+m[2]))c.push([m.index,y,+m[1],+m[2]])}
 const r3=/\b(jan|feb|mar|apr|may|jun|jul|aug|sept?|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+(\d{4})\b/gi;while(m=r3.exec(t)){const mo=MON[m[1].toLowerCase()];if(ok(+m[3],mo,+m[2]))c.push([m.index,+m[3],mo,+m[2]])}
 const r4=/\b(\d{1,2})\s+(jan|feb|mar|apr|may|jun|jul|aug|sept?|oct|nov|dec)[a-z]*\.?,?\s+(\d{4})\b/gi;while(m=r4.exec(t)){const mo=MON[m[2].toLowerCase()];if(ok(+m[3],mo,+m[1]))c.push([m.index,+m[3],mo,+m[1]])}
 if(!c.length){const y=t.match(/\b(?:tax year|year)\s*(20\d\d)\b/i);return y?y[1]:''}
 c.sort((a,b)=>a[0]-b[0]);const[,y,mo,d]=c[0];return `${y}-${pad(mo)}-${pad(d)}`}
function findOrg(t){const head=t.slice(0,3000);let best='',bi=1e9;
 for(const o of ORGS){const i=head.search(new RegExp('\\b'+o.replace(/[&.]/g,'\\$&')+'\\b',o.length<4?'':'i'));if(i>=0&&i<bi){bi=i;best=o}}
 if(best)return best;
 const m=head.match(/\b([A-Z][A-Za-z&]+(?:\s+[A-Z][A-Za-z&]+){0,3})\s+(Inc|LLC|Corp|Corporation|Company|Bank|Insurance|Ltd|Group|Hospital|Clinic|University)\b/);
 if(m)return m[1]+' '+m[2];
 const l=head.split('\n').map(s=>s.trim()).find(s=>/^[A-Z][A-Za-z0-9&' ]{2,30}$/.test(s)&&!/page|date|invoice|statement/i.test(s));return l||''}
function findType(t,f){if(!t.trim()){if(f.type.startsWith('image/'))return 'Photo';if(f.type.startsWith('video/'))return 'Video';if(f.type.startsWith('audio/'))return 'Audio';return ''}
 const head=t.slice(0,4000);for(const[n,r]of TYPES)if(n!=='Photo'&&r.test(head))return n;return 'Document'}
function findDetail(t){const a=t.match(/(?:total|amount due|balance|net pay)[^\d$]{0,20}\$?\s?([\d,]+\.\d{2})/i);
 const id=t.match(/\b(?:invoice|account|policy|claim|receipt|order|case|receipt number)\s*(?:#|no\.?|number)?\s*[:#]?\s*([A-Z0-9-]{4,20})\b/i);
 const out=[];if(id&&/\d/.test(id[1]))out.push(id[1].length>6?'x'+id[1].slice(-4):id[1]);if(a)out.push('$'+a[1].replace(/,/g,''));return out.join('_')}
let capP;async function caption(f){if(!capP)capP=import('https://cdn.jsdelivr.net/npm/@xenova/transformers@2.17.2').then(m=>{m.env.allowLocalModels=false;return m.pipeline('image-to-text','Xenova/vit-gpt2-image-captioning')});
 const p=await capP;const u=URL.createObjectURL(f);try{const o=await p(u);return (o[0]?.generated_text||'').trim()}finally{URL.revokeObjectURL(u)}}
const STOP=new Set('the a an and or of to in on for with by from at as is are was were be been this that these those it its your you our we us they their he she his her i me my not no yes all any can will may shall if then than which who whom what when where how page date total amount please call www com http https net org inc llc number account also more other into over under per each only such about there here have has had do does did would should could us dear sincerely'.split(' '));
function topic(t,n=3){const w=(t.toLowerCase().match(/[a-z][a-z'-]{2,}/g)||[]).filter(x=>!STOP.has(x));const c={};w.forEach((x,i)=>c[x]=(c[x]||0)+1+(i<60?1:0));
 return Object.entries(c).sort((a,b)=>b[1]-a[1]).slice(0,n).map(([x])=>x[0].toUpperCase()+x.slice(1)).join('-')}
function capTopic(c){return topic(c.replace(/\b(a|an|the|of|with|on|in|at|and|is|are|sitting|standing|that|there)\b/gi,' '),4)}
function setStat(m){$('status').textContent=m}
function summarize(t){const s=t.replace(/\s+/g,' ').trim();if(!s)return '';const sents=s.match(/[^.!?]{25,220}[.!?]/g)||[s.slice(0,240)];return sents.slice(0,2).join(' ').slice(0,320)}
const clean=s=>String(s||'').replace(/[<>:"\/\\|?*\x00-\x1f]/g,'').replace(/\s+/g,'-').replace(/-+/g,'-').replace(/^[-_.]+|[-_.]+$/g,'').slice(0,50);
function build(p,f){let n=S.pat.replace(/\{(\w+)\}/g,(_,k)=>clean(p[k]));n=n.replace(/_+/g,'_').replace(/^_|_$/g,'');
 if(!n)n=clean(f.name.replace(/\.[^.]+$/,''));const e=ext(f.name);return n.slice(0,120)+(e?'.'+e:'')}
function alternatives(p,f){const e=ext(f.name)?'.'+ext(f.name):'';const j=a=>a.map(clean).filter(Boolean).join('_')+e;
 return [...new Set([j([p.date,p.type,p.org]),j([p.org,p.type,p.date]),j([p.date,p.org,p.type,p.detail,p.person]),j([p.topic,p.date]),j([p.org,p.topic])])].filter(x=>x!==e)}

// ---------- optional AI ----------
async function ai(text,f,cap){const img=f.type.startsWith('image/')&&f.size<8e6?await new Promise(ok=>{const fr=new FileReader();fr.onload=()=>ok(fr.result);fr.readAsDataURL(f)}):null;const r=await fetch(S.ep,{method:'POST',headers:{'Content-Type':'application/json',Authorization:'Bearer '+S.key},
 body:JSON.stringify({model:S.mdl||'gpt-4o-mini',temperature:0.2,response_format:{type:'json_object'},messages:[{role:'system',content:'You read a file and return JSON: {"summary": "2 plain sentences on what it is", "date":"YYYY-MM-DD or YYYY or empty","org":"issuer/company","type":"short doc type","detail":"short key detail e.g. last-4 id or amount","person":"person it concerns or empty","topic":"2-4 words on the subject"}. Use short words, no file extension.'},{role:'user',content:img?[{type:'text',text:'Describe and name this image. OCR text: '+text.slice(0,4000)},{type:'image_url',image_url:{url:img}}]:'File name: '+f.name+'\n\n'+text.slice(0,12000)}]})});
 if(!r.ok)throw new Error('AI request failed ('+r.status+')');const j=await r.json();return JSON.parse(j.choices[0].message.content)}

// ---------- UI ----------
async function analyze(items){$('status').textContent='Reading '+items.length+' file(s)...';
 for(const it of items){const card=document.createElement('div');card.className='card';card.innerHTML=`<h3></h3><div class="m">Reading...</div>`;card.querySelector('h3').textContent=it.file.name;$('list').prepend(card);
  try{await show(card,it);card._file=it.file;await dedupe()}catch(e){card.querySelector('.m').textContent='Could not read: '+((e&&e.message)||String(e||'unknown error'))}}
 $('status').textContent=''}
async function show(card,{file:f,handle}){
 let r=null,aiErr='';await ollamaReady;if(S.ep&&(f.type.startsWith('image/')||/\.(ico|bmp|svg|webp|gif)$/i.test(f.name))){try{r={text:'',ai:await aiImage(f),info:'Image'}}catch(e){aiErr=e.message}}if(!r)r=await readText(f);const t=r.text||'';
 const stem=f.name.replace(/\.[^.]+$/,'');const fd=stem.match(/(20\d\d)[-_.]?(\d\d)[-_.]?(\d\d)/);
 let p={date:findDate(t)||(fd&&+fd[2]>=1&&+fd[2]<=12&&+fd[3]>=1&&+fd[3]<=31?fd[1]+'-'+fd[2]+'-'+fd[3]:''),org:findOrg(t),type:findType(t,f),detail:findDetail(t),person:'',topic:t.trim()?topic(t):(r.caption?capTopic(r.caption):'')};if(['Document','Photo'].includes(p.type)&&p.topic)p.type=f.type.startsWith('image/')&&!t.trim()?'':(p.type==='Photo'?'Screenshot':'');if(f.type.startsWith('image/')&&t.trim()&&p.type==='')p.type='Screenshot';let sum=r.caption&&!t.trim()?'Picture of '+r.caption.replace(/\.+$/,'')+'.':summarize(t),via=r.caption&&!t.trim()?'On-device image description':'Content rules';
 let usedAI=!!r.ai;if(S.ep&&!r.ai&&!autoEp){try{const a=await ai(t,f,r.caption);p=Object.assign(p,Object.fromEntries(Object.entries(a).filter(([k,v])=>v&&k!=='summary')));sum=a.summary||sum;via='AI';usedAI=true}catch(e){via='Built-in rules ('+e.message+')'}}
 let name=build(p,f);let smart=[];card._unsure=!usedAI&&!t.trim()&&!r.title&&!r.brand&&f.type.startsWith('image/');if(usedAI){}else if(r.brand&&!r.title&&!t.trim()){const E=ext(f.name)?'.'+ext(f.name):'';const b=clean(r.brand);p.topic=r.brand;p.type='Logo';name=b+'-Logo'+E;smart=[b+E,...(r.title?[clean(r.title)+E]:[]),...(r.caption?captionNames(r.caption).map(x=>x+E):[])];sum='The '+r.brand+' logo'+(r.caption?' (looks like '+r.caption.replace(/\.+$/,'')+')':'')+'.'}
 else if(r.caption&&!t.trim()&&!r.title){const E=ext(f.name)?'.'+ext(f.name):'';const cn=captionNames(r.caption);if(cn.length){p.topic=cn[0];name=cn[0]+E;smart=cn.slice(1).map(x=>x+E).concat(capTopic(r.caption)+E)}}
 else if(r.title&&!t.trim()){const ph=await phrase(r.title);if(ph){const E=ext(f.name)?'.'+ext(f.name):'';p.topic=ph;p.type='Logo';name=clean(ph)+E;smart=[clean(ph.split(' ').slice(0,2).join(' '))+E,clean(ph+' Logo')+E];sum='Image showing the text "'+ph+'".'}else{smart=await smartNames(r.title);const E=ext(f.name)?'.'+ext(f.name):'';p.topic=smart[0]||r.title;name=(smart[0]?smart[0]:clean(r.title))+E;smart=smart.slice(1).map(x=>x+E).concat(clean(r.title)+E);sum='Image showing the text "'+r.title+'"'+(smart.length&&p.topic!==r.title?' (reads as '+p.topic+')':'')+'.'}}
 if(card._unsure)sum='Not sure what this picture is, so please check the name. '+sum;if(!p.topic&&!p.org&&!p.detail)name=clean([p.date,p.type||'',clean(stem.replace(/(20\d\d)[-_.]?\d\d[-_.]?\d\d|[_-]\d+$|_\d{6}\b/g,' ').replace(/[_]+/g,' '))].filter(Boolean).join('_')).replace(/-?_-?/g,'_')+(ext(f.name)?'.'+ext(f.name):'');if(r.ai){const E=ext(f.name)?'.'+ext(f.name):'';const A=r.ai,n=clean(A.name||A.text_name||A.picture_name);p.topic=r.ai.name;p.org=r.ai.org||'';p.type='';name=n+E;smart=[...new Set([A.text_name,A.picture_name,p.org,[A.picture_name,A.text_name].filter(Boolean).map(clean).join('_')].filter(Boolean).map(x=>String(x).split('_').map(clean).filter(Boolean).join('_')).filter(x=>x&&x!==n))].map(x=>x+E);sum=r.ai.summary&&r.ai.summary!=='one sentence'?r.ai.summary:'Image of '+r.ai.name+'.';const both=[A.picture_name&&'From picture: '+A.picture_name,A.text_name&&'From text: '+A.text_name].filter(Boolean).join(' | ');sum=(sum?sum+' ':'')+both;via='AI vision ('+(S.mdl||'model')+')'}else if(aiErr){via+=' (AI failed: '+aiErr+')'}const kb=(f.size/1024).toFixed(1)+' KB';
 card.innerHTML=`<div class="top"><div class="th"></div><div class="info"><h3></h3><div class="m"></div><p class="sum"></p></div></div><div class="kv"></div>
 <label class="m">Suggested name</label><input type="text" class="nm"><div class="alts"></div>
 <div class="row" style="justify-content:flex-start"><button class="p rn"></button><button class="cp">Copy name</button></div>
 <details><summary class="m">Extracted text</summary><pre></pre></details>`;
 card.querySelector('h3').textContent=f.name;card.querySelector('.m').textContent=[f.type||ext(f.name).toUpperCase(),kb,r.info,via].filter(Boolean).join(' | ');
 card.querySelector('.sum').textContent=(sum||'No readable text. Name uses file details.');
 const kv=card.querySelector('.kv');for(const[k,v]of[['Subject',p.topic],['Type',p.type],['Date',p.date],['From',p.org],['Key detail',p.detail],['About',p.person]])if(v){const a=document.createElement('b');a.textContent=k;const b=document.createElement('span');b.textContent=v;kv.append(a,b)}
 const nm=card.querySelector('.nm');nm.value=name;
 const al=card.querySelector('.alts');for(const a of [...new Set([...smart,...alternatives(p,f)])]){if(a===name)continue;const s=document.createElement('span');s.textContent=a;s.onclick=()=>nm.value=a;al.append(s)}
 thumb(card.querySelector('.th'),f);
 card.querySelector('pre').textContent=t.slice(0,5000)||'(none)';
 card.querySelector('.cp').onclick=()=>navigator.clipboard.writeText(nm.value);
 const rn=card.querySelector('.rn');rn.textContent=handle&&handle.move?'Rename file':'Save renamed copy';
 card._handle=handle;card._go=()=>rn.onclick();const done=()=>{card._done=1;rn.textContent='Renamed';card.querySelector('h3').textContent=nm.value.trim()};
 rn.onclick=async()=>{const n=nm.value.trim();if(!n)return;
  let pre=null;if(handle&&window.showDirectoryPicker&&!dirs.length){try{pre=await showDirectoryPicker({id:'fn',mode:'readwrite',startIn:handle})}catch(e){if(e.name==='AbortError')return}}
  if(pre)dirs.push(pre);
  if(handle&&window.showDirectoryPicker){try{await renameInFolder(handle,f,n);done();return}catch(e){if(e.name==='AbortError')return;if(window.bulk){card._err=e.message;return}if(/Rename again/.test(e.message)){alert('Could not rename: '+e.message+'.');return}alert('Could not rename: '+e.message+'. Saving a renamed copy instead.')}}
  const u=URL.createObjectURL(f);const a=document.createElement('a');a.href=u;a.download=n;a.click();setTimeout(()=>URL.revokeObjectURL(u),5000);rn.textContent='Copy saved'}}

$('fi').onchange=e=>{analyze([...e.target.files].map(file=>({file})));e.target.value=''};
$('pick').onclick=async()=>{if(!window.showOpenFilePicker){$('fi').click();return}
 try{const hs=await showOpenFilePicker({multiple:true});const items=[];for(const h of hs){try{await h.requestPermission?.({mode:'readwrite'})}catch{}items.push({file:await h.getFile(),handle:h})}analyze(items)}catch(e){if(e.name!=='AbortError')alert(e.message)}};
const dz=$('drop');dz.ondragover=e=>{e.preventDefault();dz.classList.add('on')};dz.ondragleave=()=>dz.classList.remove('on');
dz.ondrop=async e=>{e.preventDefault();dz.classList.remove('on');const items=[];
 for(const i of e.dataTransfer.items){if(i.kind!=='file')continue;let h=null;try{h=i.getAsFileSystemHandle?await i.getAsFileSystemHandle():null}catch{}
  if(h&&h.kind==='file'){try{await h.requestPermission?.({mode:'readwrite'})}catch{}items.push({file:await h.getFile(),handle:h})}else{const f=i.getAsFile();if(f)items.push({file:f})}}
 analyze(items)};
$('setBtn').onclick=()=>{$('pat').value=S.pat;$('ocr').checked=S.ocr;$('ep').value=S.ep;$('mdl').value=S.mdl;$('key').value=S.key;$('dlg').showModal()};
$('save').onclick=()=>{Object.assign(S,{pat:$('pat').value||'{date}_{org}_{type}_{detail}',ocr:$('ocr').checked,ep:$('ep').value.trim(),mdl:$('mdl').value.trim(),key:$('key').value.trim()});localStorage.fnSettings=JSON.stringify(S)};
// Android/Windows share target & file handling (when installed)
if('launchQueue'in window)launchQueue.setConsumer(async p=>{if(p.files?.length)analyze(await Promise.all(p.files.map(async h=>({file:await h.getFile(),handle:h}))))});


// Rename via folder access: write new name, verify size, then remove old name.

// Android often cannot link a picked file to a picked folder, so fall back to same name + identical contents.
async function holds(d,h){try{const p=await d.resolve(h);if(p&&p.length===1)return true}catch{}
 try{const a=await h.getFile(),b=await(await d.getFileHandle(a.name)).getFile();if(a.size!==b.size)return false;
  const x=new Uint8Array(await a.arrayBuffer()),y=new Uint8Array(await b.arrayBuffer());return x.every((v,i)=>v===y[i])}catch{return false}}
async function findDir(h){for(const d of dirs){if(await holds(d,h))return d}return null}
async function renameInFolder(h,f,n){
 let d=await findDir(h);
 if(!d){dirs.length=0;throw new Error('"'+(await h.getFile()).name+'" was not found directly inside the chosen folder. Click Rename again and choose the folder that holds it')}
 if((await d.queryPermission({mode:'readwrite'}))!=='granted'&&(await d.requestPermission({mode:'readwrite'}))!=='granted')throw new Error('edit permission was not given');
 try{await d.getFileHandle(n);throw new Error('a file named "'+n+'" already exists')}catch(e){if(e.name!=='NotFoundError')throw e}
 const src=await h.getFile();const nh=await d.getFileHandle(n,{create:true});const w=await nh.createWritable();await w.write(src);await w.close();
 if((await nh.getFile()).size!==src.size){await d.removeEntry(n);throw new Error('copy check failed; original kept')}
 await d.removeEntry(src.name);
}



// Convert any browser-viewable image (ICO, BMP, GIF, WebP, SVG...) to a PNG large enough to read.
function toPng(f){return new Promise(ok=>{const u=URL.createObjectURL(f),im=new Image();
 im.onload=()=>{const w=im.naturalWidth||256,h=im.naturalHeight||256,k=Math.max(1,512/Math.max(w,h));const c=document.createElement('canvas');c.width=Math.round(w*k);c.height=Math.round(h*k);
  const g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);g.imageSmoothingEnabled=true;g.drawImage(im,0,0,c.width,c.height);URL.revokeObjectURL(u);
  c.toBlob(b=>ok(b?new File([b],f.name.replace(/\.[^.]+$/,'')+'.png',{type:'image/png'}):f),'image/png')};
 im.onerror=()=>{URL.revokeObjectURL(u);ok(f)};im.src=u})}

// Thumbnails: images shown directly, PDFs render page 1, others get a type tile.
async function thumb(box,f){const e=ext(f.name);
 const tile=()=>{box.innerHTML='';const t=document.createElement('div');t.className='tile';t.textContent=(e||'file').toUpperCase().slice(0,5);box.append(t)};
 try{
  if(f.type.startsWith('image/')||['ico','bmp','svg','webp','gif'].includes(e)){const im=new Image();im.onerror=tile;im.src=URL.createObjectURL(f);box.append(im);return}
  if(e==='pdf'){await lib(CDN.pdf);pdfjsLib.GlobalWorkerOptions.workerSrc=CDN.pdfw;const doc=await pdfjsLib.getDocument({data:await f.arrayBuffer()}).promise;
   const pg=await doc.getPage(1),v0=pg.getViewport({scale:1}),v=pg.getViewport({scale:240/v0.width});const c=document.createElement('canvas');c.width=v.width;c.height=v.height;
   await pg.render({canvasContext:c.getContext('2d'),viewport:v}).promise;box.append(c);return}
  if(f.type.startsWith('video/')){const vd=document.createElement('video');vd.muted=true;vd.preload='metadata';vd.src=URL.createObjectURL(f)+'#t=1';box.append(vd);return}
 }catch(x){}
 tile()}

document.addEventListener('click',e=>{const t=e.target.closest('.th');if(t)t.classList.toggle('big')});




// OCR tuned for logos/titles: try normal, high-contrast and inverted versions; keep the best.
async function ocrBest(f){const bmp=await createImageBitmap(f);const vars=[];
 for(const mode of ['plain','contrast','invert']){const k=Math.max(1,1400/Math.max(bmp.width,bmp.height));const c=document.createElement('canvas');c.width=bmp.width*k;c.height=bmp.height*k;
  const g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);g.drawImage(bmp,0,0,c.width,c.height);
  if(mode!=='plain'){const d=g.getImageData(0,0,c.width,c.height),p=d.data;let sum=0;for(let i=0;i<p.length;i+=4)sum+=p[i]*.3+p[i+1]*.59+p[i+2]*.11;const avg=sum/(p.length/4);
   for(let i=0;i<p.length;i+=4){let y=p[i]*.3+p[i+1]*.59+p[i+2]*.11;y=y>avg?255:0;if(mode==='invert')y=255-y;p[i]=p[i+1]=p[i+2]=y}g.putImageData(d,0,0)}
  vars.push(c)}
 let best={score:-1,txt:'',title:''};
 for(const c of vars){let r;try{r=await Tesseract.recognize(c,'eng')}catch{continue}
  const w=(r.data.words||[]).map(x=>({t:x.text.replace(/[^A-Za-z0-9&'-]/g,''),c:x.confidence,h:x.bbox.y1-x.bbox.y0})).filter(x=>x.t.length>=2&&/[A-Za-z]{2,}|\d{3,}/.test(x.t));
  const good=w.filter(x=>x.c>=70);const score=good.reduce((a,x)=>a+x.c*x.t.length,0);
  if(score>best.score){const maxH=Math.max(0,...good.map(x=>x.h));const big=good.filter(x=>x.h>=maxH*.7&&x.t.length>=3).slice(0,4).map(x=>x.t);
   const title=big.join(' ').toLowerCase().replace(/\b\w/g,m=>m.toUpperCase());
   best={score,txt:good.length>=6?(r.data.text||'').trim():'',title}}}
 return best}

// Florence-2 (on device): reads stylized text (<OCR>) and describes photos (<CAPTION>).
let flP;
function florenceLoad(){return flP||(flP=(async()=>{const T=await import('https://cdn.jsdelivr.net/npm/@huggingface/transformers@3.1.2');
 const id='onnx-community/Florence-2-base-ft';const gpu=!!navigator.gpu;
 const pc=p=>{if(p.status==='progress'&&p.total){prog[p.file]=[p.loaded,p.total];let l=0,t=0;for(const[a,b]of Object.values(prog)){l+=a;t+=b}setStat('Downloading vision model (one time): '+Math.round(l/1048576)+' of '+Math.round(t/1048576)+' MB')}if(p.status==='ready')setStat('Vision model loaded, reading image...')};const prog={};
 const opt=gpu?{dtype:{embed_tokens:'fp16',vision_encoder:'fp16',encoder_model:'q4',decoder_model_merged:'q4'},device:'webgpu',progress_callback:pc}:{dtype:'q8',progress_callback:pc};
 let model;try{model=await T.Florence2ForConditionalGeneration.from_pretrained(id,opt)}catch(e){model=await T.Florence2ForConditionalGeneration.from_pretrained(id,{dtype:'q8',progress_callback:pc})}
 return {T,model,proc:await T.AutoProcessor.from_pretrained(id),tok:await T.AutoTokenizer.from_pretrained(id)}})().catch(e=>{flP=null;throw e}))}
async function florence(f,task){const {T,model,proc,tok}=await florenceLoad();setStat('Reading image with vision model...');return withTimeout(florenceRun(T,model,proc,tok,f,task),90000)}
function withTimeout(p,ms){return Promise.race([p,new Promise((_,no)=>setTimeout(()=>no(new Error('vision model timed out')),ms))])}
async function florenceRun(T,model,proc,tok,f,task){const u=URL.createObjectURL(f);
 try{const img=await T.RawImage.fromURL(u);const ti=tok(proc.construct_prompts(task));const vi=await proc(img);
  const ids=await model.generate({...ti,...vi,max_new_tokens:task==='<OCR>'?120:60});
  const out=tok.batch_decode(ids,{skip_special_tokens:false})[0];const r=proc.post_process_generation(out,task,img.size);
  return String(r[task]||'').replace(/<\/?s>|<pad>/g,'').trim()}finally{URL.revokeObjectURL(u)}}


// Meaningful short names from messy OCR text: fix near-miss spellings using a 20k English word list.
let dictP;const dict=()=>dictP||(dictP=fetch('words.txt').then(r=>r.text()).then(t=>{const a=t.split(/\s+/).filter(w=>w.length>=3);return {set:new Set(a),rank:new Map(a.map((w,i)=>[w,i])),byLen:a.reduce((m,w)=>((m[w.length]=m[w.length]||[]).push(w),m),{})}}).catch(()=>null));
function ed1(a,b){if(Math.abs(a.length-b.length)>1)return false;let i=0,j=0,d=0;while(i<a.length&&j<b.length){if(a[i]===b[j]){i++;j++;continue}if(++d>1)return false;if(a.length>b.length)i++;else if(b.length>a.length)j++;else{i++;j++}}return d+(a.length-i)+(b.length-j)<=1}
const SKIPW=new Set(['the','and','for','with','you','are','not','but','all','can','was','www','com','inc','llc','ltd']);
function bestWord(tok,D){let best=null;const L=tok.length;
 for(let len=Math.min(L,14);len>=3;len--)for(let s=0;s+len<=L;s++){const sub=tok.slice(s,len+s);
  if(D.set.has(sub)&&!SKIPW.has(sub)){const sc=len*10+8-(D.rank.get(sub)>15000?3:0);if(!best||sc>best.sc)best={w:sub,sc}}
  if(len>=4)for(const n of [len-1,len,len+1])for(const w of (D.byLen[n]||[]))if(!SKIPW.has(w)&&ed1(sub,w)){const sc=Math.min(w.length,len)*10-6-(D.rank.get(w)>15000?3:0);if(!best||sc>best.sc)best={w,sc}}}
 return best&&best.w.length>=Math.min(4,L)?best.w:null}
async function smartNames(raw){const D=await dict();const toks=(raw.toLowerCase().match(/[a-z]{3,}/g)||[]);if(!toks.length)return [];
 const cap=w=>w[0].toUpperCase()+w.slice(1);
 if(!D){const t=toks.map(x=>x.replace(/^(.)\1/,'$1'));return [...new Set(t.map(cap))].slice(0,3)}
 const words=toks.map(t=>D.set.has(t)&&!SKIPW.has(t)?t:(bestWord(t,D)||(D.set.has(t.replace(/^(.)\1/,'$1'))?t.replace(/^(.)\1/,'$1'):null))).filter(Boolean);
 if(!words.length)return [];
 const c={};words.forEach((w,i)=>{c[w]=c[w]||{n:0,i};c[w].n++});const order=Object.keys(c).sort((a,b)=>c[b].n-c[a].n||c[a].i-c[b].i);
 const out=order.slice(0,3).map(cap);const first=cap(words[0]);if(!out.includes(first))out.push(first);
 if(order.length>1)out.push(cap(words[0])+'-'+cap(order.find(w=>w!==words[0])));
 return [...new Set(out)]}


// Rename all: one folder prompt (inside the click), then rename every picked file to its suggested name.
async function renameAll(){const cards=[...document.querySelectorAll('#list .card')].filter(c=>c._go&&!c._done);
 const live=cards.filter(c=>c._handle&&!c._unsure);if(!cards.length){alert('Nothing left to rename.');return}
 if(!live.length){alert('Only unsure or "Choose files" items are left. Rename those one at a time. These files were added with "Choose files", so they can only be saved as copies one at a time. Use "Pick files to rename in place" or drag them in to rename all at once.');return}
 if(!dirs.length&&window.showDirectoryPicker){try{dirs.push(await showDirectoryPicker({id:'fn',mode:'readwrite',startIn:live[0]._handle}))}catch(e){return}}
 window.bulk=true;let ok=0;const bad=[];setStat('Renaming '+live.length+' file(s)...');
 for(const c of live){c._err=null;await c._go();if(c._done)ok++;else bad.push(c.querySelector('h3').textContent+(c._err?' ('+c._err+')':''))}
 window.bulk=false;setStat('');
 alert('Renamed '+ok+' of '+live.length+' file(s).'+(bad.length?'\n\nNot renamed:\n'+bad.join('\n'):'')+(cards.length>live.length?'\n\n'+(cards.length-live.length)+' file(s) added with "Choose files" were skipped.':''))}
$('renAll').onclick=renameAll;
// Short names from an image description: keep the main subject, drop colors, filler and backgrounds.
function captionNames(c){const cap=w=>w[0].toUpperCase()+w.slice(1);
 let s=' '+c.toLowerCase().replace(/[.,]/g,' ')+' ';
 const kind=(s.match(/\b(logo|icon|illustration|drawing|cartoon|painting|sketch|diagram|chart|screenshot|poster|sign|photo)\b/)||[])[1];
 s=s.replace(/\b(on|against|with|in front of)\s+(a|an|the)?\s*[\w\s-]*?background\b/g,' ')
  .replace(/\b(a|an|the|of|and|with|on|in|at|to|is|are|that|this|there|it|its|some|very|close|up|view|image|picture|photo|logo|icon|illustration|drawing|cartoon|painting|sketch|graphic|symbol|vector|design|style|small|large|big|little|simple|flat)\b/g,' ')
  .replace(/\b(white|black|blue|red|green|yellow|orange|purple|pink|brown|gray|grey|silver|gold|golden|dark|light|bright|colorful|colored)\b/g,' ')
  .replace(/\b(stack|pile|group|bunch|couple|pair|set|row|lot|number|collection|close-up)\b/g,' ')
  .replace(/\b(sitting|standing|lying|holding|looking|wearing|next|top|front|side)\b/g,' ');
 const w=s.split(/\s+/).filter(x=>x.length>=3);if(!w.length)return [];
 const main=cap(w[0]),two=w.slice(0,2).map(cap).join('-'),out=[main];
 if(kind&&kind!=='photo')out.push(main+'-'+cap(kind));if(w.length>1)out.push(two);
 return [...new Set(out)]}
// Logo recognition on device with CLIP zero-shot (about 150 MB, downloaded once).
const BRANDS=['Windows','Microsoft','Microsoft Office','Microsoft Word','Microsoft Excel','Microsoft PowerPoint','Outlook','OneDrive','Teams','Xbox','Edge','Apple','Google','Google Chrome','Gmail','Google Drive','YouTube','Android','Amazon','Amazon Prime','Netflix','Hulu','Disney+','Spotify','Facebook','Instagram','WhatsApp','Messenger','Twitter','X','LinkedIn','TikTok','Snapchat','Pinterest','Reddit','Discord','Slack','Zoom','Skype','Telegram','Dropbox','Adobe','Adobe Acrobat','Photoshop','Firefox','Opera','Safari','GitHub','Python','JavaScript','Java','Linux','Ubuntu','Docker','AWS','Visual Studio Code','Intel','AMD','Nvidia','Samsung','Sony','PlayStation','Nintendo','Steam','Tesla','BMW','Mercedes-Benz','Toyota','Honda','Ford','Nike','Adidas','Starbucks','McDonalds','Coca-Cola','Pepsi','Visa','Mastercard','PayPal','Venmo','American Express','Chase','Bank of America','Wells Fargo','T-Mobile','Verizon','AT&T','Uber','Lyft','Airbnb','eBay','Walmart','Target','Costco','IKEA','Shell','Perplexity','OpenAI','ChatGPT','Claude','Notion','Trello','Jira','Salesforce','Zoho','Figma','Canva','Wikipedia','Bluetooth','Wi-Fi','USB'];
let clipP;function clipLoad(){return clipP||(clipP=(async()=>{const T=await import('https://cdn.jsdelivr.net/npm/@huggingface/transformers@3.1.2');
 return T.pipeline('zero-shot-image-classification','Xenova/clip-vit-base-patch32',{progress_callback:p=>{if(p.status==='progress'&&p.total)setStat('Downloading logo recognizer (one time): '+Math.round(p.loaded/1048576)+' of '+Math.round(p.total/1048576)+' MB')}})})().catch(e=>{clipP=null;throw e}))}
let lastGuess='';
async function logoMatch(f){const clf=await clipLoad();const u=URL.createObjectURL(f);
 try{const labels=BRANDS.map(b=>'the '+b+' logo');
  const r=await withTimeout(clf(u,labels,{hypothesis_template:'{}'}),60000);
  const sc=r.map(x=>({b:x.label.replace(/^the /,'').replace(/ logo$/,''),s:x.score})).sort((a,b)=>b.s-a.s);
  lastGuess=sc.slice(0,3).map(x=>x.b+' '+Math.round(x.s*100)+'%').join(', ');console.log('Logo guesses',lastGuess);
  const [a,b]=sc;return a&&a.s>=0.75?a.b:''}finally{URL.revokeObjectURL(u)}}
// Multi-word titles ("First Savingscredit Card"): split glued words and keep the whole phrase.
async function phrase(raw){const D=await dict();if(!D)return '';const out=[];
 for(const w of (raw.toLowerCase().match(/[a-z0-9&']+/g)||[])){if(D.set.has(w)||w.length<3){out.push(w);continue}
  let split=null;for(let i=3;i<=w.length-3;i++){const a=w.slice(0,i),b=w.slice(i);if(D.set.has(a)&&D.set.has(b)){const sc=D.rank.get(a)+D.rank.get(b);if(!split||sc<split.sc)split={a,b,sc}}}
  if(!split)return '';out.push(split.a,split.b)}
 return out.length>=2&&out.length<=6&&new Set(out).size===out.length?out.map(w=>w[0].toUpperCase()+w.slice(1)).join(' '):''}

let autoEp=false; // auto-detected Ollama is used for images only
// AI vision naming for images. On this PC, Ollama is detected and used automatically.
const ollamaReady=(async()=>{if(S.ep||!/^(127\.0\.0\.1|localhost)$/.test(location.hostname))return;
 try{const j=await(await fetch('http://localhost:11434/api/tags',{signal:AbortSignal.timeout(4000)})).json();
  if(j.models?.some(m=>m.name.startsWith('qwen2.5vl'))){S.ep='http://localhost:11434/v1/chat/completions';S.mdl='qwen2.5vl:3b';autoEp=true}}catch{}})();
async function aiImage(f){setStat('AI is looking at '+f.name+' (on this PC this can take a few minutes)...');
 const bmp=await createImageBitmap(await toPng(f));const k=Math.min(1,Math.sqrt(589824/(bmp.width*bmp.height)));const c=document.createElement('canvas');c.width=Math.round(bmp.width*k);c.height=Math.round(bmp.height*k);
 const g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);g.drawImage(bmp,0,0,c.width,c.height);
 const res=await fetch(S.ep,{method:'POST',headers:Object.assign({'Content-Type':'application/json'},S.key?{Authorization:'Bearer '+S.key}:{}),
  body:JSON.stringify({model:S.mdl||'gpt-4o-mini',temperature:0,response_format:{type:'json_object'},messages:[
   {role:'system',content:"You name image files. Look at BOTH the picture and the words in it. Reply with JSON only, keys: \"text\" (the exact words written in the image, or \"\"), \"picture_name\" (1-5 words naming what the picture, symbol or logo shows, ignoring the words; name a known brand logo, e.g. Spotify Logo), \"text_name\" (1-5 words naming it from the written words only, or \"\"), \"name\" (best name using both), \"org\" (brand or company, or \"\"), \"summary\" (a sentence describing the image)."},
   {role:'user',content:[{type:'text',text:'Name this image.'},{type:'image_url',image_url:{url:c.toDataURL('image/png')}}]}]})});
 if(!res.ok)throw new Error('request '+res.status);const a=JSON.parse((await res.json()).choices[0].message.content);if(!a.name&&!a.text_name&&!a.picture_name)throw new Error('no name returned');return a}

// Same suggested name more than once: add the main foreground color, then dimensions, then a number.
async function traits(f){try{const b=await createImageBitmap(await toPng(f));const orig=await createImageBitmap(f).catch(()=>b);
  const color=foregroundColor(b);
  return {size:orig.width+'x'+orig.height,color}}catch{return {size:Math.max(1,Math.round(f.size/1024))+'KB',color:''}}}
function colorName(r,g,b){const mx=Math.max(r,g,b),mn=Math.min(r,g,b),d=mx-mn;if(mx<50)return 'Black';if(d<30)return mn>215?'White':'Gray';
 let h=mx===r?((g-b)/d+6)%6:mx===g?(b-r)/d+2:(r-g)/d+4;h*=60;return h<15||h>=345?'Red':h<45?'Orange':h<70?'Yellow':h<165?'Green':h<200?'Teal':h<255?'Blue':h<290?'Purple':'Pink'}
function uniqueNames(items){const E=n=>(n.match(/\.[^.]+$/)||[''])[0],stem=n=>n.slice(0,n.length-E(n).length);
 for(const keys of [['color'],['size'],['color','size']]){const out=items.map(x=>[stem(x.base),...keys.map(k=>x[k]).filter(Boolean)].join('_')+E(x.base));
  if(new Set(out.map(n=>n.toLowerCase())).size===out.length)return out}
 return items.map((x,i)=>[stem(x.base),x.color,x.size,i+1].filter(Boolean).join('_')+E(x.base))}
async function dedupe(){const groups={};
 for(const c of document.querySelectorAll('#list .card')){const nm=c.querySelector('.nm');if(!nm||!c._file||c._done)continue;
  if(c._auto===undefined){c._base=c._auto=nm.value}if(nm.value!==c._auto)continue;(groups[c._base.toLowerCase()]=groups[c._base.toLowerCase()]||[]).push(c)}
 for(const g of Object.values(groups)){if(g.length<2)continue;
  const items=[];for(const c of g){c._traits=c._traits||await traits(c._file);items.push({base:c._base,...c._traits})}
  uniqueNames(items).forEach((n,i)=>{g[i]._auto=g[i].querySelector('.nm').value=n})}}

// Tags above the name are clickable: add the tag to the name, click again to remove it.
document.addEventListener('click',e=>{const tag=e.target.closest('.kv span');if(!tag)return;const nm=tag.closest('.card').querySelector('.nm');
 const ext=(nm.value.match(/\.[^.]+$/)||[''])[0];let parts=nm.value.slice(0,nm.value.length-ext.length).split('_').filter(Boolean);const t=clean(tag.textContent);if(!t)return;
 const has=parts.some(p=>p.toLowerCase()===t.toLowerCase());parts=has?parts.filter(p=>p.toLowerCase()!==t.toLowerCase()):[...parts,t];if(parts.length)nm.value=parts.join('_')+ext});
new MutationObserver(()=>document.querySelectorAll('.kv span:not([title])').forEach(s=>{s.title='Click to add to or remove from the name';s.style.cursor='pointer'})).observe(document.getElementById('list'),{childList:true,subtree:true});
// Main color of the subject: the background (the color around the edges) and transparent pixels are ignored.
function foregroundColor(bmp){const N=96,c=document.createElement('canvas');c.width=c.height=N;const g=c.getContext('2d',{willReadFrequently:true});g.drawImage(bmp,0,0,N,N);const p=g.getImageData(0,0,N,N).data;
 const edge={};for(let y=0;y<N;y++)for(let x=0;x<N;x++){if(x>1&&x<N-2&&y>1&&y<N-2)continue;const i=(y*N+x)*4;const k=[p[i],p[i+1],p[i+2]].map(v=>v>>4).join();(edge[k]=edge[k]||[0,p[i],p[i+1],p[i+2]])[0]++}
 const bg=Object.values(edge).sort((a,b)=>b[0]-a[0])[0];const n={},all={};
 for(let i=0;i<p.length;i+=4){const k=colorName(p[i],p[i+1],p[i+2]);all[k]=(all[k]||0)+1;
  if(Math.hypot(p[i]-bg[1],p[i+1]-bg[2],p[i+2]-bg[3])>90)n[k]=(n[k]||0)+1}
 const top=o=>(Object.entries(o).sort((a,b)=>b[1]-a[1])[0]||[''])[0];return top(n)||top(all)}

// Hide the drop area once files are listed; dragging files onto the page brings it back.
(()=>{const drop=$('drop'),list=$('list');const add=document.createElement('button');add.textContent='+ Add files';add.onclick=()=>$('pick').click();$('renAll').before(add);
 const sync=()=>{const has=list.children.length>0;drop.style.display=has?'none':'';add.style.display=has?'':'none'};
 new MutationObserver(sync).observe(list,{childList:true});sync();
 document.addEventListener('dragenter',e=>{if(e.dataTransfer?.types.includes('Files'))drop.style.display=''});
 document.addEventListener('dragover',e=>e.preventDefault());document.addEventListener('drop',e=>{e.preventDefault();sync()});
 document.addEventListener('dragleave',e=>{if(!e.relatedTarget)sync()})})();