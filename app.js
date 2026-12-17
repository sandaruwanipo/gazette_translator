'use strict';
const $=id=>document.getElementById(id), W='http://schemas.openxmlformats.org/wordprocessingml/2006/main', XML='http://www.w3.org/XML/1998/namespace';
const LABELS=GazetteStyle.labels;
let state=null,current=0,loading=false,controller=null,busy=false,checking=false,restoreSig='',logoUrls=[];
let catalog=new Map(),activeRange=null;
const GEMINI_BASE='https://generativelanguage.googleapis.com/v1beta/';
const DEFAULT_MODEL='gemini-3.8-flash';
const parser=new DOMParser(),serializer=new XMLSerializer();
const file=$('file');
const version='1.3';
function loadMessage(text,kind='info'){
 const el=$('loadStatus');el.textContent=text;el.hidden=!text;el.className='load-status '+kind;
}
async function sourceDigest(bytes){
 if(globalThis.crypto?.subtle){const digest=await crypto.subtle.digest('SHA-256',bytes);return [...new Uint8Array(digest)].map(b=>b.toString(16).padStart(2,'0')).join('')}
 let h=2166136261;for(const b of new Uint8Array(bytes))h=Math.imul(h^b,16777619);return (h>>>0).toString(16);
}
function node(tag,text,cls){const el=document.createElement(tag);if(text!==undefined)el.textContent=text;if(cls)el.className=cls;return el}
function report(text,err=false){$('notice').textContent=text;$('notice').classList.toggle('error',err)}
function parseXml(text){const doc=parser.parseFromString(text,'application/xml');if(doc.getElementsByTagName('parsererror').length)throw Error('Invalid Word XML');return doc}
function own(p,x){let a=x.parentNode;while(a&&a!==p){if(a.namespaceURI===W&&a.localName==='p')return false;a=a.parentNode}return a===p}
function elements(p,k){return [...p.getElementsByTagNameNS(W,k)].filter(x=>own(p,x))}
function getText(p){let out='';for(let e of [...p.getElementsByTagNameNS(W,'*')]){if(!own(p,e))continue;if(e.localName==='t')out+=e.textContent;else if(e.localName==='tab')out+='\t';else if(e.localName==='br'&&!['page','column'].includes(e.getAttributeNS(W,'type')))out+='\n'}return out.trim()}
function parseFields(text){
 const patterns=[/\(\s*1\s*\)\s*Mark\s*No\.?\s*:/ig,/\(\s*2\s*\)\s*Date\s+of\s+Receipt\s*:/ig,/\(\s*3\s*\)\s*Priority\s+claimed\s*:/ig,/\(\s*4\s*\)\s*Name\s+and\s+address\s+of\s+the\s+applicant\s*:/ig,/\(\s*5\s*\)\s*Address\s+for\s+service\s+in\s+the\s+island\s*:/ig,/\(\s*6\s*\)\s*Class\s*:/ig,/\(\s*7\s*\)\s*Goods\s+or\s+services\s*:/ig,/\(\s*8\s*\)\s*Representation\s+of\s+the\s+mark\s*:/ig];
 let matches=[],offset=0;for(let re of patterns){re.lastIndex=offset;let m=re.exec(text);if(!m)return null;matches.push(m);offset=re.lastIndex}
 if(text.slice(0,matches[0].index).trim())return null;
 return matches.map((m,i)=>text.slice(m.index+m[0].length,matches[i+1]?.index??text.length).trim().replace(/;\s*$/,'').trim())
}
function unit(text,label,record,kind='body'){let id='u'+(state.units.length+1),t=text.trim(),fixed=GazetteStyle.preset(t,kind);let u={id,text:t,label,record,kind,si:fixed[0],ta:fixed[1]};state.units.push(u);return u}
function isLocked(i,t){return [0,1,5].includes(i)||!t||((i===2||i===7)&&/^[-–—]+$/.test(t))}
function init(entries,name,sourceInfo=null){
 const xml=entries.get('word/document.xml');if(!xml)throw Error('Word document main content could not be located.');
 const doc=parseXml(Zip.decode(xml));const paras=[...doc.getElementsByTagNameNS(W,'p')];
 state={name,entries,units:[],records:[],paragraphs:[],sourceInfo};current=0;activeRange=null;
 let r=null;
 for(let [index,p] of paras.entries()){
   let text=getText(p);if(!text)continue;
   let fields=parseFields(text);
   if(fields){r={number:fields[0],date:fields[1],classNo:fields[5],units:[],reviewed:false,fields,skipped:false,graphics:0};state.records.push(r);let spec={index,r,fields:fields.map((t,i)=>isLocked(i,t)?{locked:true,text:t}:unit(t,LABELS.en[i],r,i===6?'goods':i===3||i===4?'identity':i===2?'priority':'body'))};r.units.push(...spec.fields.filter(x=>!x.locked));state.paragraphs.push(spec);}
   else {
     if(!r){r={number:'Other text',date:'—',classNo:'—',units:[],reviewed:false,fields:null,graphics:0};state.records.push(r)}
     // Handle malformed notice headings explicitly rather than silently losing them.
     if(/^\(\s*1\s*\)\s*Mark/i.test(text)){r={number:text.match(/Mark\s*No\.?\s*:\s*(\d+)/i)?.[1]||'Unparsed notice',date:'—',classNo:'—',units:[],reviewed:false,fields:null,skipped:true,graphics:0};state.records.push(r)}
     let kind=/(registration of this mark|restricted to the colo|associated marks|mark is accepted)/i.test(text)?'legal':/^\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]+[,]?\s+\d{4}/.test(text)?'date':'body';
     let u=unit(text,kind==='legal'?'Conditions / remarks':kind==='date'?'Certification date':'Official text',r,kind);r.units.push(u);state.paragraphs.push({index,r,u});
   }
 }
 if(!state.records.length)throw Error('No editable text detected. Use the original editable Word document, not a scanned document.');
 const actual=state.records.filter(r=>r.fields||r.skipped).length;
 if(!actual)throw Error('No NIPO eight-field trademark notices detected. Check that this is the prepared English gazette document.');
 // Each paragraph is processed individually, but image counts are tracked from the original XML.
 let active=null;const idxMap=new Map(state.paragraphs.map(x=>[x.index,x.r])),rels=new Map();
 const relBytes=entries.get('word/_rels/document.xml.rels');
 if(relBytes){let rd=parseXml(Zip.decode(relBytes));for(let e of rd.getElementsByTagNameNS('*','Relationship')){if(e.getAttribute('TargetMode')==='External')continue;let t=e.getAttribute('Target');if(t)rels.set(e.getAttribute('Id'),t.startsWith('/')?t.slice(1):'word/'+t.replace(/^\.\//,''))}}
 for(let [i,p] of paras.entries()){if(idxMap.has(i))active=idxMap.get(i);if(active){active.graphics+=elements(p,'drawing').length+elements(p,'pict').length;active.logoPaths??=[];for(let e of [...p.getElementsByTagNameNS('*','blip'),...p.getElementsByTagNameNS('*','imagedata')]){let id=e.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','embed')||e.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id');let path=rels.get(id);if(path&&entries.has(path)&&!active.logoPaths.includes(path))active.logoPaths.push(path)}}}
 if(sourceInfo?.engine==='browser-legacy'){
 let actualNotices=state.records.filter(r=>r.fields||r.skipped);
 if(actualNotices.length!==sourceInfo.marks.length||actualNotices.some((r,i)=>r.number!==sourceInfo.marks[i].number||r.graphics!==sourceInfo.marks[i].images))throw Error('Imported record or image correspondence did not match the original legacy document. Review the source before proceeding.');
 }
 restoreSig=sourceInfo
 ?state.name+'|legacy|'+sourceInfo.digest+'|'+hash(JSON.stringify(state.records.map(r=>[r.number,r.date,r.classNo,r.units.map(u=>[u.label,u.text])])))
 :state.name+'|'+state.records.map(r=>r.number).join(',')+'|'+state.units.length+'|'+hash(Zip.decode(xml))+'|'+hash([...entries].filter(([k])=>k.startsWith('word/media/')).map(([k,v])=>k+':'+Array.from(v).reduce((h,x)=>Math.imul(h^x,16777619)>>>0,2166136261)).join(';'));
 // Reuse draft translations of exactly repeated text during import, never on fuzzy matching.
 $('filename').textContent=name;$('docmeta').textContent=actual+' trademark notices · '+state.units.length+' editable translation fields'+(sourceInfo?' · Processed via '+friendlyEngine(sourceInfo.engine):'');
 $('batchStart').replaceChildren(...state.records.map((r,i)=>{let o=node('option',(i+1)+'. '+r.number);o.value=i;return o}));
 $('batchSize').value='5';$('empty').hidden=true;$('work').hidden=false;$('step1').classList.add('done');$('step1').classList.remove('active');$('step2').classList.add('active');
 $('search').value='';resetConfirm();renderAll();report(sourceInfo?'Legacy Word document imported directly. Click Translate all notices to generate Sinhala and Tamil drafts.':'Document imported. Click Translate all notices to begin.');
}
function hash(text){let n=2166136261;for(let i=0;i<text.length;i++){n^=text.charCodeAt(i);n=Math.imul(n,16777619)}return(n>>>0).toString(16)}
function numTokens(t){return (t.match(/[0-9]+(?:[.,/:-][0-9]+)*/g)||[]).sort()}
function quoted(t){return [...t.matchAll(/“([^”]+)”|"([^"]+)"/g)].map(m=>(m[1]??m[2]).trim()).filter(Boolean)}
function issue(u,lang){let t=u[lang].trim();if(!t)return 'Translation required';
 if(JSON.stringify(numTokens(u.text))!==JSON.stringify(numTokens(t)))return 'Number mismatch — compare with English.';
 if(u.kind==='legal'&&quoted(u.text).some(s=>!t.includes(s)))return 'Quoted trademark wording changed or missing.';
 if(/[a-z]{3}/i.test(u.text)&&!(lang==='si'?/[\u0D80-\u0DFF]/: /[\u0B80-\u0BFF]/).test(t))return 'Check language — translated script not detected.';
 return ''}
function ready(r,lang){return r.units.every(u=>!issue(u,lang))}
function readyAll(r){return ready(r,'si')&&ready(r,'ta')}
function resetConfirm(){$('checkedNumbers').checked=false;$('checkedText').checked=false}
function refreshSummary(){if(!state)return;let total=state.units.length;for(let lang of ['si','ta']){$(lang+'Count').textContent=state.units.filter(u=>!issue(u,lang)).length+'/'+total}
 $('count').textContent=state.records.length;$('reviewCount').textContent=state.records.filter(r=>r.reviewed).length+'/'+state.records.length;
 let complete=state.records.every(readyAll),confirmed=$('checkedNumbers').checked&&$('checkedText').checked;
 $('exportSi').disabled=!(complete&&confirmed&&!busy);$('exportTa').disabled=!(complete&&confirmed&&!busy);$('step3').classList.toggle('active',complete);$('step2').classList.toggle('done',complete);
 $('exportStatus').textContent=complete?(confirmed?'Ready to download drafts for manual publication verification.':'Acknowledge the two verification reminders to download drafts.'):'Complete both languages and resolve all basic numeric, script and quoted-word warnings before downloading.';
 const fields=state.units.length*2,done=state.units.reduce((n,u)=>n+(!issue(u,'si')?1:0)+(!issue(u,'ta')?1:0),0);
 $('translationProgress').max=fields||1;$('translationProgress').value=done;
 $('translationProgressText').textContent=done+' / '+fields+' language fields passed basic checks · '+state.records.filter(readyAll).length+'/'+state.records.length+' notices complete';
 $('translate').disabled=busy||loading||checking||complete;$('translateBatch').disabled=busy||loading||checking||!batchUnits().length;
 $('markReview').textContent=state.records[current].reviewed?'Reviewed ✓':'Mark reviewed';$('markReview').disabled=busy||!readyAll(state.records[current]);
}
function renderList(){let q=$('search').value.trim().toLowerCase();$('records').replaceChildren(...state.records.map((r,i)=>{if(!r.number.toLowerCase().includes(q))return null;let b=node('button',undefined,'record-btn'+(i===current?' active':''));let txt=node('div');txt.append(node('div',r.number),node('small',r.classNo==='—'?'Other text':'Class '+r.classNo));let s=node('span',undefined,'status'+(r.reviewed?' reviewed':readyAll(r)?' complete':''));b.append(txt,s);b.onclick=()=>{current=i;renderRecord();renderList();refreshSummary()};return b}).filter(Boolean))}
function renderRecord(){let r=state.records[current];$('recordTitle').textContent='Notice '+r.number;$('recordMeta').textContent='Record '+(current+1)+' of '+state.records.length+' · '+r.graphics+' original graphic object(s)'+(r.skipped?' · Unparsed structure; extra review required':'');
 let fixed=$('fixed');fixed.replaceChildren();for(let [label,value] of [['Mark number',r.number],['Receipt date',r.date],['Nice class',r.classNo],...(r.fields&&isLocked(2,r.fields[2])?[['Priority claim',r.fields[2]||'—']]:[])]){let d=node('div');d.append(node('small',label),node('b',value));fixed.append(d)}
 $('fields').replaceChildren();
 for(let url of logoUrls)URL.revokeObjectURL(url);logoUrls=[];
 if(r.graphics){let panel=node('div',undefined,'logo-preview');panel.append(node('b','Original mark artwork'));let imgs=node('div',undefined,'logo-images');let displayed=0;for(let path of r.logoPaths||[]){let ext=path.split('.').pop().toLowerCase(),mime={png:'image/png',jpeg:'image/jpeg',jpg:'image/jpeg',gif:'image/gif',bmp:'image/bmp',webp:'image/webp'}[ext];if(!mime)continue;let url=URL.createObjectURL(new Blob([state.entries.get(path)],{type:mime}));logoUrls.push(url);let img=node('img');img.src=url;img.alt='Original trademark graphic';imgs.append(img);displayed++}if(displayed)panel.append(imgs);panel.append(node('p',displayed?'Artwork preview only. Check all graphics in the source and exported Word documents.':'The original graphic is retained in Word but its file type cannot be previewed here. Open the source and exported Word files to verify.','helper'));$('fields').append(panel)}
 if(!r.graphics&&state.sourceInfo?.engine==='browser-legacy'){
  let blank=node('div',undefined,'logo-preview');
  blank.append(node('b','No embedded image in the source notice'),node('p','Verify whether this is an intentional word mark or whether the source is missing its artwork. No image has been invented.','helper'));
  $('fields').append(blank);
 }
 for(let u of r.units){let f=node('div',undefined,'field'),title=node('div',undefined,'field-title'),status=node('span',undefined,'field-status'),source=node('div',u.text,'source-text'),pair=node('div',undefined,'edit-pair');title.append(node('span',u.label),status);f.append(title,source,pair);
 const update=()=>{let a=issue(u,'si'),b=issue(u,'ta');status.textContent=!a&&!b?'Basic checks passed':'Review needed';status.classList.toggle('good',!a&&!b);};
 for(let [lang,label] of [['si','සිංහල · Sinhala'],['ta','தமிழ் · Tamil']]){let l=node('label'),b=node('b',label),t=node('textarea'),error=node('span',issue(u,lang),'field-error');t.value=u[lang];t.lang=lang==='si'?'si':'ta';t.disabled=busy;t.placeholder='Enter or edit '+(lang==='si'?'Sinhala':'Tamil')+' translation';t.rows=Math.min(8,Math.max(3,Math.ceil(u.text.length/100)));t.addEventListener('input',()=>{u[lang]=t.value;r.reviewed=false;resetConfirm();error.textContent=issue(u,lang);update();refreshSummary();renderList()});l.append(b,t,error);pair.append(l)}
 update();$('fields').append(f);
 }
 $('prev').disabled=current===0;$('next').disabled=current===state.records.length-1;
}
function batchUnits(){let start=Number($('batchStart').value),size=Number($('batchSize').value),end=Math.min(state.records.length,start+size);return state.records.slice(start,end).flatMap(r=>r.units.filter(u=>issue(u,'si')||issue(u,'ta')))}
function updateBatch(){if(!state)return;let start=Number($('batchStart').value),end=Math.min(state.records.length,start+Number($('batchSize').value));$('batchInfo').textContent='Records '+(start+1)+'–'+end+' · '+batchUnits().length+' unfinished fields';$('translateBatch').disabled=busy||loading||checking||!batchUnits().length}
function renderAll(){renderRecord();renderList();refreshSummary();updateBatch()}
function requestFields(units){return units.map(u=>({id:u.id,field:u.label,category:u.kind,english:u.text,...(u.kind==='goods'&&u.record.classNo!=='—'?{contextClass:u.record.classNo}:{}),...(issue(u,'si')&&u.si?{sinhalaWarning:issue(u,'si')}:{}),...(issue(u,'ta')&&u.ta?{tamilWarning:issue(u,'ta')}:{})}))}
function cleanJson(value){let s=value.trim().replace(/^\x60\x60\x60(?:json)?\s*/i,'').replace(/\s*\x60\x60\x60$/,'');return JSON.parse(s)}
function applyResponse(value,allowed){
 const data=typeof value==='string'?cleanJson(value):value;
 if(!data||!Array.isArray(data.translations))throw Error('Gemini returned no translation array.');
 const map=new Map(state.units.map(u=>[u.id,u])),seen=new Set(),valid=[];
 for(let item of data.translations){
  if(!item||typeof item.id!=='string'||!allowed.has(item.id)||seen.has(item.id)||!map.has(item.id))throw Error('Unexpected or duplicate translation ID. No values from this request were applied.');
  if(typeof item.si!=='string'||!item.si.trim()||typeof item.ta!=='string'||!item.ta.trim())throw Error('Gemini returned an empty language value for '+item.id+'. No values from this request were applied.');
  seen.add(item.id);valid.push(item);
 }
 if(seen.size!==allowed.size)throw Error('Gemini omitted '+(allowed.size-seen.size)+' expected field(s). No values from this request were applied. Retry unfinished fields.');
 for(let item of valid){
  let u=map.get(item.id),changed=false;
  for(let lang of ['si','ta'])if(!u[lang]||issue(u,lang)){u[lang]=item[lang].trim();changed=true}
  if(changed)u.record.reviewed=false;
  for(let peer of state.units)if(peer.id!==u.id&&peer.text===u.text&&peer.kind===u.kind&&peer.label===u.label){
   for(let lang of ['si','ta'])if((!peer[lang]||issue(peer,lang))&&!issue(u,lang)){peer[lang]=u[lang];peer.record.reviewed=false}
  }
 }
 resetConfirm();renderAll();return valid.length;
}
function friendlyEngine(engine){return engine==='browser-legacy'?'direct browser import':engine}
function formatLabel(kind){return kind==='ole'?'legacy binary Word (.doc)':kind==='rtf'?'RTF document':kind==='zip'?'Word ZIP container (.docx)':'unknown file format'}
$('englishCopy').onclick=()=>{
 if(state?.sourceInfo?.engine==='browser-legacy')download(Zip.write(state.entries),state.name.replace(/\.docx?$/i,'')+'_English_Working_Copy.docx')
};
async function loadFile(f){
 if(!f)return;
 if(busy||loading||checking){loadMessage('Wait for the current operation to finish before replacing the document.','error');file.value='';return}
 if(state&&!confirm('Replace the current document and its unsaved translations?')){file.value='';return}
 if(!/\.docx?$/i.test(f.name)){loadMessage('Choose a Microsoft Word .doc or .docx file.','error');file.value='';return}
 if(f.size>30*1024*1024){loadMessage('File exceeds the 30 MB limit. Split the file into smaller documents.','error');file.value='';return}
 loading=true;$('pick').disabled=true;$('replace').disabled=true;$('work').inert=true;
 const previous=state,previousCurrent=current,previousRange=activeRange,previousSignature=restoreSig;
 let detected='unknown',stage='reading source';
 try{
  loadMessage('Reading '+f.name+'…');
  const source=await f.arrayBuffer();
  detected=Zip.detect(source);
  let entries,sourceInfo=null;
  if(detected==='ole'){
   stage='reading NIPO legacy Word text and artwork';
   loadMessage('Reading the original Word document directly in your browser…');
   // Yield once so progress is visible before parsing the file.
   await new Promise(resolve=>setTimeout(resolve,0));
   const {entries:generated,parsed}=LegacyDoc.convert(source,Zip);
   entries=generated;
   const digest=await sourceDigest(source);
   sourceInfo={digest,engine:'browser-legacy',marks:parsed.marks.map(m=>({number:m.number,images:m.images})),media:parsed.images.length};
  }else if(detected==='zip'){
   stage='reading Word package';
   entries=await Zip.read(source);
  }else if(detected==='rtf'){
   throw Error('This is an RTF document, not the binary Word format used in the tested NIPO Gazette files. Open it in Word and save a genuine .docx copy.');
  }else throw Error('The file contents are not a recognized Word document.');
  stage='reading and validating trademark notice structure';
  init(entries,f.name,sourceInfo);
  $('englishCopy').hidden=!sourceInfo;
  if(sourceInfo){
   const missing=sourceInfo.marks.filter(m=>!m.images);
   const msg='Imported directly in your browser: '+sourceInfo.marks.length+' trademark notices and '+sourceInfo.media+' original embedded image(s).'+
     (missing.length?' '+missing.length+' notice(s) have no embedded image in the source ('+missing.map(m=>m.number).join(', ')+'). Verify these marks manually.':'')+
     ' The Word draft layout is reconstructed; verify all images and pagination before publication.';
   loadMessage(msg,missing.length?'info':'success');
  }else loadMessage('Document imported directly in your browser.','success');
 }catch(e){
  state=previous;current=previousCurrent;activeRange=previousRange;restoreSig=previousSignature;
  loadMessage('Could not import '+f.name+' — '+stage+'. Detected: '+formatLabel(detected)+'. '+e.message,'error');
 }finally{loading=false;$('pick').disabled=false;$('replace').disabled=false;$('work').inert=false;file.value='';if(state)refreshSummary()}
}
function replaceText(p,value,lang){let ts=elements(p,'t');if(!ts.length)throw Error('Cannot replace paragraph with no text');let first=ts[0];first.textContent=value;first.setAttributeNS(XML,'xml:space','preserve');for(let t of ts.slice(1))t.textContent='';
 // Preserve page and column breaks, remove only line-breaks and tabs from old text.
 for(let el of [...elements(p,'br'),...elements(p,'tab')])if(!['page','column'].includes(el.getAttributeNS(W,'type')))el.remove();
 let run=first.parentNode;if(run.localName==='r'){let rp=[...run.children].find(x=>x.namespaceURI===W&&x.localName==='rPr');if(!rp){rp=p.ownerDocument.createElementNS(W,'w:rPr');run.insertBefore(rp,run.firstChild)}let fonts=[...rp.children].find(x=>x.namespaceURI===W&&x.localName==='rFonts');if(!fonts){fonts=p.ownerDocument.createElementNS(W,'w:rFonts');rp.insertBefore(fonts,rp.firstChild)}for(let attr of ['ascii','hAnsi','eastAsia','cs'])fonts.setAttributeNS(W,'w:'+attr,'Nirmala UI');for(let a of ['asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme'])fonts.removeAttributeNS(W,a);let l=[...rp.children].find(x=>x.namespaceURI===W&&x.localName==='lang');if(!l){l=p.ownerDocument.createElementNS(W,'w:lang');rp.append(l)}l.setAttributeNS(W,'w:val',lang==='si'?'si-LK':'ta-LK')}
}
function download(blob,name){let url=URL.createObjectURL(blob),a=node('a');a.href=url;a.download=name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),15000)}
function translateRebuiltHeaderFooter(out,lang){
 if(state.sourceInfo?.engine!=='browser-legacy')return;
 const names=lang==='si'?['ශ්‍රී ලංකාවේ ජාතික බුද්ධිමය දේපළ කාර්යාලය','පිටුව','සිංහල','ලකුණු']:['இலங்கை தேசிய புலமைச் சொத்து அலுவலகம்','பக்கம்','தமிழ்','சின்னங்கள்'];
 for(let key of ['word/header1.xml','word/footer1.xml']){
  if(!out.has(key))continue;
  const doc=parseXml(Zip.decode(out.get(key)));
  for(let t of [...doc.getElementsByTagNameNS(W,'t')]){
   if(key.includes('footer')){
    t.textContent=t.textContent.replace('National Intellectual Property Office of Sri Lanka    Page ',names[0]+'    '+names[1]+' ').replace(/^ of $/,' / ');
   }else t.textContent=t.textContent.replace(/English/gi,names[2]).replace(/Marks/gi,names[3]);
  }
  out.set(key,Zip.encode(serializer.serializeToString(doc)));
 }
}
function exportDoc(lang){try{
 if($('exportSi').disabled||$('exportTa').disabled)throw Error('Complete all checks before exporting.');
 let doc=parseXml(Zip.decode(state.entries.get('word/document.xml'))),paras=[...doc.getElementsByTagNameNS(W,'p')];
 const translated=new Map(state.paragraphs.map(spec=>[spec.index,spec.fields?spec.fields.map((f,i)=>'('+(i+1)+') '+LABELS[lang][i]+': '+(f.locked?f.text:f[lang].trim())).join('; '):spec.u[lang].trim()]));
 if(lang==='si'){
  const byIndex=new Map(state.paragraphs.map(x=>[x.index,x]));
  for(let spec of state.paragraphs){
   if(spec.u?.text!=='National Intellectual Property Office of Sri Lanka,')continue;
   const city=byIndex.get(spec.index+1),date=byIndex.get(spec.index+2);
   if(city?.r===spec.r&&date?.r===spec.r&&/^Colombo[.,]$/.test(city.u?.text||'')&&date.u?.kind==='date'){
    translated.set(spec.index,date.u.si.trim());translated.set(city.index,spec.u.si.trim());translated.set(date.index,city.u.si.trim());
   }
  }
 }
 for(let [index,value] of translated)replaceText(paras[index],value,lang);
 let out=new Map(state.entries);out.set('word/document.xml',Zip.encode(serializer.serializeToString(doc)));translateRebuiltHeaderFooter(out,lang);let basename=state.name.replace(/\.docx?$/i,'');download(Zip.write(out),basename+(lang==='si'?'_Sinhala':'_Tamil')+'_Draft.docx');report('Word draft generated. Open it in Word and verify the final page layout and every original trademark logo before publication.');
 }catch(e){report('Export failed: '+e.message,true)}}
function setKeyStatus(message,kind=''){let el=$('keyStatus');el.textContent=message;el.className='helper '+kind}
function sanitizeMessage(msg,key){let s=String(msg||'Unknown error');return (key?s.split(key).join('[redacted]'):s).slice(0,450)}
function allowedModel(name){return /^gemini-[0-9][0-9.]*-(?:flash(?:-lite)?|pro)(?:-[0-9]{3,4})?$/.test(name)}
async function geminiFetch(path,key,options={}){
 if(!key)throw Error('Paste your Gemini API key.');
 let r;
 try{r=await fetch(GEMINI_BASE+path,{...options,headers:{'Content-Type':'application/json','x-goog-api-key':key},cache:'no-store',credentials:'omit',referrerPolicy:'no-referrer'})}
 catch(e){if(e.name==='AbortError')throw e;throw Error('Network request failed. Check your internet connection and browser access to Gemini.')}
 let data;try{data=await r.json()}catch{throw Error('Gemini returned an unreadable response (HTTP '+r.status+').')}
 if(!r.ok){let message=sanitizeMessage(data?.error?.message,key);
  if(r.status===429)throw Error('Gemini quota or rate limit reached (429). Check your AI Studio quota and resume later. '+message);
  if(r.status===401||r.status===403)throw Error('Gemini key, permission, region or billing access failed ('+r.status+'). Check AI Studio and key restrictions. '+message);
  if(r.status===404)throw Error('The selected model is not available. Use Check connection to refresh available models.');
  throw Error('Gemini HTTP '+r.status+': '+message);
 }
 return data;
}
function syncControls(){
 $('checkKey').disabled=checking||busy;$('clearKey').disabled=checking||busy;$('apiKey').disabled=checking||busy;$('model').disabled=checking||busy;
 $('consent').disabled=busy;$('stop').disabled=!busy;$('replace').disabled=busy||checking||loading;$('pick').disabled=busy||checking||loading;
 $('restore').disabled=busy||loading;$('batchStart').disabled=busy;$('batchSize').disabled=busy;
 if(state)refreshSummary();
}
function resetKey(){
 catalog=new Map();$('model').replaceChildren(new Option('Gemini 3.8 Flash',DEFAULT_MODEL));setKeyStatus('Key not connected. Check connection to list available models.');syncControls()
}
async function checkConnection(){
 if(checking||busy)return;let key=$('apiKey').value.trim();if(!key){setKeyStatus('Paste a Gemini API key first.','error');return}
 checking=true;syncControls();setKeyStatus('Checking Gemini model access…');
 try{
  let all=[],pageToken='';for(let i=0;i<10;i++){
   const res=await geminiFetch('models?pageSize=100'+(pageToken?'&pageToken='+encodeURIComponent(pageToken):''),key,{method:'GET',signal:AbortSignal.timeout(20000)});
   all.push(...(Array.isArray(res.models)?res.models:[]));pageToken=res.nextPageToken||'';if(!pageToken)break;
  }
  const available=all.filter(m=>m.supportedGenerationMethods?.includes('generateContent')&&allowedModel((m.name||'').replace(/^models\//,'')));
  if(!available.length)throw Error('No supported stable Gemini Flash or Pro text model was listed for this key.');
  catalog=new Map(available.map(m=>[m.name.replace(/^models\//,''),m]));const prior=$('model').value;
  $('model').replaceChildren(...[...catalog].map(([id,m])=>new Option((m.displayName||id)+' ('+id+')',id)));
  if(catalog.has(prior))$('model').value=prior;
  else if(catalog.has(DEFAULT_MODEL))$('model').value=DEFAULT_MODEL;
  else {const opt=new Option('Select an available model','',true,true);opt.disabled=true;$('model').prepend(opt);$('model').value='';}
  setKeyStatus('Key accepted for model listing. '+catalog.size+' compatible model(s). Free quota and actual generation access are confirmed only by a translation request.','good')
 }catch(e){catalog=new Map();setKeyStatus('Connection not confirmed: '+sanitizeMessage(e.message,key),'error')}
 finally{checking=false;syncControls()}
}
function uniquePending(units){
 const seen=new Set();return units.filter(u=>{if(!issue(u,'si')&&!issue(u,'ta'))return false;const k=JSON.stringify([u.kind,u.label,u.text]);if(seen.has(k))return false;seen.add(k);return true})
}
function chunkFields(units){let chunks=[],group=[],chars=0;for(let u of units){
 if(group.length&&(group.length>=16||chars+u.text.length>5000)){chunks.push(group);group=[];chars=0}
 group.push(u);chars+=u.text.length
 }if(group.length)chunks.push(group);return chunks}
function responseSchema(){return {type:'object',properties:{translations:{type:'array',items:{type:'object',properties:{id:{type:'string'},si:{type:'string'},ta:{type:'string'}},required:['id','si','ta']}}},required:['translations']}}
async function translateChunk(units,key,model,signal){
 const max=catalog.get(model)?.outputTokenLimit;
 const payload={systemInstruction:{parts:[{text:GazetteStyle.instructions}]},contents:[{role:'user',parts:[{text:JSON.stringify({fields:requestFields(units)})}]}],
 generationConfig:{responseMimeType:'application/json',responseJsonSchema:responseSchema(),maxOutputTokens:Math.min(24576,Number(max)||24576)}};
 const res=await geminiFetch('models/'+encodeURIComponent(model)+':generateContent',key,{method:'POST',body:JSON.stringify(payload),signal});
 const c=res.candidates?.[0];
 if(!c||c.finishReason!=='STOP'){if(c?.finishReason==='MAX_TOKENS')throw Error('Gemini reached the response length limit. Translate a smaller range or select another available model.');throw Error('Gemini did not complete the response ('+(c?.finishReason||res.promptFeedback?.blockReason||'no candidate')+'). Prior completed fields are retained.')}
 const value=(c.content?.parts||[]).filter(p=>typeof p.text==='string'&&!p.thought).map(p=>p.text).join('');
 if(!value)throw Error('Gemini did not return translation text.');
 if(signal.aborted)throw new DOMException('Translation stopped','AbortError');
 return applyResponse(value,new Set(units.map(u=>u.id)));
}
async function apiTranslate(range=false){
 if(busy||loading||checking||!state)return;
 const key=$('apiKey').value.trim(),model=$('model').value;
 if(!key||!model||!allowedModel(model)||!$('consent').checked){report('Paste a Gemini key, select a model and acknowledge the authorization and usage notice above.',true);$('geminiSettings').scrollIntoView({behavior:'smooth'});return}
 const target=range?batchUnits():state.units;
 let queue=uniquePending(target);if(!queue.length){report('All selected fields have completed basic checks.');return}
 if(!confirm('Send '+queue.length+' unique unfinished field(s) to Gemini using '+model+'? The service may charge for usage depending on your account. Only proceed with authorized data.'))return;
 busy=true;activeRange=range?'selected range':'whole document';controller=new AbortController();resetConfirm();syncControls();renderRecord();
 let chunks=chunkFields(queue),completed=0,requests=0;
 try{
  for(let i=0;i<chunks.length;i++){
   let slice=chunks[i].filter(u=>issue(u,'si')||issue(u,'ta'));if(!slice.length)continue;
   if(controller.signal.aborted)throw new DOMException('Translation stopped','AbortError');
   report('Gemini translating '+activeRange+' — request '+(i+1)+' of '+chunks.length+' ('+slice.length+' fields)…');
   const signal=AbortSignal.any([controller.signal,AbortSignal.timeout(180000)]);
   try{completed+=await translateChunk(slice,key,model,signal);requests++}
   catch(e){if(controller.signal.aborted)throw new DOMException('Translation stopped','AbortError');if(signal.aborted)throw Error('Gemini request timed out. Resume unfinished fields.');throw e}
  }
  let remaining=target.filter(u=>issue(u,'si')||issue(u,'ta')).length;
  report(remaining?'Gemini finished '+completed+' unique fields in '+requests+' requests. '+remaining+' selected fields still need review or correction. Correct flagged values or retry unfinished fields.':'Translation complete. Review the two languages and acknowledge the verification reminders to download the Word drafts.',!!remaining)
 }catch(e){report(e.name==='AbortError'?'Translation stopped. Completed translations remain available.':'Translation paused: '+sanitizeMessage(e.message,key)+' Completed translations remain available. Click Translate all notices to resume.',true)}
 finally{busy=false;controller=null;activeRange=null;syncControls();renderAll()}
}
$('pick').onclick=()=>$('file').click();$('replace').onclick=()=>file.click();file.onchange=()=>loadFile(file.files[0]);let drop=document.querySelector('.upload');drop.ondragover=e=>{e.preventDefault();drop.classList.add('drag')};drop.ondragleave=()=>drop.classList.remove('drag');drop.ondrop=e=>{e.preventDefault();drop.classList.remove('drag');loadFile(e.dataTransfer.files[0])};
$('apiKey').oninput=resetKey;$('clearKey').onclick=()=>{$('apiKey').value='';resetKey()};$('checkKey').onclick=checkConnection;
$('batchStart').onchange=updateBatch;$('batchSize').onchange=updateBatch;$('search').oninput=renderList;
$('prev').onclick=()=>{if(current>0){current--;renderAll()}};$('next').onclick=()=>{if(current<state.records.length-1){current++;renderAll()}};
$('markReview').onclick=()=>{let r=state.records[current];if(!readyAll(r))return;if(!r.reviewed&&!confirm('Confirm you manually checked this notice against the English source, including all text, numbers and original logos?'))return;r.reviewed=!r.reviewed;resetConfirm();renderAll()};
$('checkedNumbers').onchange=refreshSummary;$('checkedText').onchange=refreshSummary;
$('translate').onclick=()=>apiTranslate(false);$('translateBatch').onclick=()=>apiTranslate(true);$('stop').onclick=()=>controller?.abort();
$('exportSi').onclick=()=>exportDoc('si');$('exportTa').onclick=()=>exportDoc('ta');
$('saveProgress').onclick=()=>download(new Blob([JSON.stringify({version:1,signature:restoreSig,translations:state.units.map(({id,si,ta})=>({id,si,ta})),reviewed:state.records.map(r=>r.reviewed)},null,2)],{type:'application/json'}),state.name.replace(/\.docx?$/i,'')+'_review.json');
$('restore').onchange=async()=>{try{if(busy||loading)throw Error('Stop translation before restoring progress.');let f=$('restore').files[0];if(!f)return;let p=JSON.parse(await f.text());if(p.signature!==restoreSig)throw Error('Progress file does not belong to this exact source document.');for(let u of state.units){let a=p.translations.find(x=>x.id===u.id);if(a){u.si=typeof a.si==='string'?a.si:'';u.ta=typeof a.ta==='string'?a.ta:''}}state.records.forEach((r,i)=>r.reviewed=!!p.reviewed?.[i]&&readyAll(r));resetConfirm();renderAll();report('Review progress restored. Reconfirm manual publication checks before export.')}catch(e){report('Could not restore: '+e.message,true)}finally{$('restore').value=''}};
