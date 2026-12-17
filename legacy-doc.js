/*
 * NIPO system-generated Word 97-2003 document reader.
 * CFB / MS-DOC FIB, CLX piece table, PlcBteChpx/ChpxFkp, inline
 * PICFAndOfficeArtData (JPEG/PNG). See Microsoft's Open Specifications.
 * No macros are executed, no external files or network are accessed.
 * Reconstructs an editable OOXML working document; does not claim to
 * reproduce every Word layout/formatting feature.
 */
const LegacyDoc = (() => {
'use strict';
const MAX=30*1024*1024, END=0xfffffffe, FREE=0xffffffff, LIMIT=0xfffffffa;
const U=(b)=>new DataView(b.buffer,b.byteOffset,b.byteLength);
const need=(b,o,n,what='Word data')=>{if(!Number.isInteger(o)||!Number.isInteger(n)||o<0||n<0||o+n>b.length)throw Error('Incomplete or invalid '+what+'.')};
function u16(b,o){need(b,o,2);return U(b).getUint16(o,true)}
function i16(b,o){need(b,o,2);return U(b).getInt16(o,true)}
function u32(b,o){need(b,o,4);return U(b).getUint32(o,true)}
function bytes(b,o,n,what){need(b,o,n,what);return b.subarray(o,o+n)}
function concat(parts){let size=parts.reduce((a,b)=>a+b.length,0),out=new Uint8Array(size),o=0;for(let p of parts){out.set(p,o);o+=p.length}return out}
const utf16=new TextDecoder('utf-16le',{ignoreBOM:true}),ansi=new TextDecoder('windows-1252',{ignoreBOM:true});
function compound(input){
 const b=input instanceof Uint8Array?input:new Uint8Array(input);
 if(b.length>MAX||b.length<512)throw Error('Legacy file is empty, truncated, or exceeds 30 MB.');
 if(![0xd0,0xcf,0x11,0xe0,0xa1,0xb1,0x1a,0xe1].every((v,i)=>b[i]===v))throw Error('Not a binary Word compound document.');
 const major=u16(b,26),shift=u16(b,30),miniShift=u16(b,32);
 if(u16(b,28)!==0xfffe||!((major===3&&shift===9)||(major===4&&shift===12))||miniShift!==6)throw Error('Unsupported compound file format.');
 const ss=1<<shift,ms=64,sectors=Math.floor(b.length/ss)-1;
 const sector=id=>{if(id<0||id>=sectors)throw Error('Compound file sector outside document.');return bytes(b,(id+1)*ss,ss,'compound file sector')};
 const fatCount=u32(b,44),dirStart=u32(b,48),miniCutoff=u32(b,56),miniStart=u32(b,60),miniCount=u32(b,64),difStart=u32(b,68),difCount=u32(b,72);
 if(fatCount>sectors||difCount>sectors||miniCount>sectors||miniCutoff!==4096)throw Error('Invalid compound file allocation table.');
 const dif=[];
 for(let i=0;i<109;i++){let n=u32(b,76+i*4);if(n<LIMIT)dif.push(n)}
 let di=difStart,ds=new Set();
 for(let i=0;i<difCount;i++){if(di>=sectors||ds.has(di))throw Error('Invalid extended allocation table.');ds.add(di);let chunk=sector(di);for(let j=0;j<ss-4;j+=4){let id=u32(chunk,j);if(id<LIMIT)dif.push(id)}di=u32(chunk,ss-4)}
 if(dif.length<fatCount)throw Error('Incomplete compound file allocation table.');
 const fat=[];
 for(let id of dif.slice(0,fatCount)){let chunk=sector(id);for(let j=0;j<ss;j+=4)fat.push(u32(chunk,j))}
 function readChain(start,table,reader,limit=MAX+4096){
  let index=start,pieces=[],seen=new Set(),length=0;
  while(index!==END){
   if(index>=LIMIT||index>=table.length||seen.has(index))throw Error('Invalid or cyclic Word stream.');
   seen.add(index);let piece=reader(index);length+=piece.length;
   if(length>limit)throw Error('Word stream exceeds processing limit.');
   pieces.push(piece);index=table[index];
  }
  return concat(pieces)
 }
 const dirs=readChain(dirStart,fat,sector),entries=[];
 for(let o=0;o+128<=dirs.length;o+=128){
  const entry=dirs.subarray(o,o+128),nl=u16(entry,64),type=entry[66];
  if(!type||nl<2||nl>64||nl%2)continue;
  const name=utf16.decode(entry.subarray(0,nl-2)),start=u32(entry,116),low=u32(entry,120),high=major===4?u32(entry,124):0;
  const size=low+high*4294967296;
  if(size>MAX&&[2,5].includes(type))throw Error('Word stream is too large.');
  entries.push({name,type,start,size})
 }
 const root=entries.find(x=>x.type===5);
 if(!root)throw Error('Compound file root is missing.');
 const miniRaw=root.size?readChain(root.start,fat,sector).subarray(0,root.size):new Uint8Array();
 const miniFatRaw=miniCount?readChain(miniStart,fat,sector,miniCount*ss):new Uint8Array(),miniFat=[];
 for(let i=0;i+4<=miniFatRaw.length;i+=4)miniFat.push(u32(miniFatRaw,i));
 function stream(name,required=true){
  const entry=entries.find(x=>x.type===2&&x.name===name);
  if(!entry){if(required)throw Error('Word stream '+name+' was not found.');return null}
  if(!entry.size)return new Uint8Array();
  const raw=entry.size<miniCutoff?readChain(entry.start,miniFat,id=>bytes(miniRaw,id*ms,ms,'mini stream')):readChain(entry.start,fat,sector);
  if(raw.length<entry.size)throw Error('Incomplete Word stream '+name+'.');
  return raw.subarray(0,entry.size);
 }
 return {stream,entries}
}
function fibAndText(storage){
 const word=storage.stream('WordDocument');
 if(u16(word,0)!==0xa5ec||u16(word,2)<0xc1)throw Error('Unsupported Word binary version (Word 97 or newer required).');
 const flags=u16(word,10);
 if(flags&0x0100||flags&0x8000)throw Error('This Word document is encrypted or password-protected.');
 const table=storage.stream(flags&0x0200?'1Table':'0Table');
 let offset=32;const csw=u16(word,offset);offset+=2+csw*2;
 const cslw=u16(word,offset);offset+=2;
 if(cslw<11)throw Error('Main Word story length is unavailable.');
 const mainLength=u32(word,offset+3*4),headerLength=u32(word,offset+5*4);
 if(!mainLength||mainLength>MAX/2||headerLength>MAX/2)throw Error('Invalid Word text length.');
 offset+=cslw*4;const pairCount=u16(word,offset);offset+=2;
 if(pairCount<34)throw Error('Word piece table is unavailable.');
 function pair(i){if(i>=pairCount)return [0,0];return [u32(word,offset+i*8),u32(word,offset+i*8+4)]}
 const [clxOffset,clxLength]=pair(33);let clx=bytes(table,clxOffset,clxLength,'Word piece table');
 let p=0;
 while(p<clx.length&&clx[p]===1){const n=u16(clx,p+1);p+=3+n}
 if(clx[p]!==2)throw Error('Word piece table is malformed.');
 const nbytes=u32(clx,p+1);p+=5;
 if(nbytes<4||(nbytes-4)%12!==0)throw Error('Invalid Word piece count.');
 need(clx,p,nbytes,'Word piece table');
 const count=(nbytes-4)/12,pieces=[],textParts=[];
 if(count<1||count>50000)throw Error('Unsupported Word piece table size.');
 const storyEnd=mainLength+headerLength;
 let position=0;
 for(let i=0;i<count;i++){
  const cpStart=u32(clx,p+i*4),cpEnd=u32(clx,p+(i+1)*4);
  if(cpStart!==position||cpEnd<cpStart)throw Error('Word piece positions are inconsistent.');
  position=cpEnd;
  const pcd=p+(count+1)*4+i*8,rawFC=u32(clx,pcd+2),compressed=!!(rawFC&0x40000000);
  const fc=(rawFC&0x3fffffff)/(compressed?2:1),width=compressed?1:2;
  const stop=Math.min(cpEnd,storyEnd);
  if(stop>cpStart){
   const data=bytes(word,fc,(stop-cpStart)*width,'Word main text');
   let text=(compressed?ansi:utf16).decode(data);
   if(text.length!==stop-cpStart)throw Error('Word text decoding did not preserve character positions.');
   textParts.push(text);pieces.push({start:cpStart,end:stop,fc,width});
  }
 }
 const allText=textParts.join('');
 if(allText.length<mainLength)throw Error('Main document text was truncated.');
 // The NIPO templates have no footnote story: their header story begins
 // after the main story. If another story exists, don't guess header data.
 const footnoteLength=u32(word,offset-2-cslw*4+4*4);
 const header=footnoteLength===0?allText.slice(mainLength,mainLength+headerLength):'';
 function cpToFC(cp){
  const piece=pieces.find(x=>cp>=x.start&&cp<x.end);
  if(!piece)throw Error('Picture character is outside Word text.');
  return piece.fc+(cp-piece.start)*piece.width;
 }
 const [chpxOffset,chpxLength]=pair(12);
 const chpx=chpxLength?bytes(table,chpxOffset,chpxLength,'Word character formatting'):null;
 return {text:allText.slice(0,mainLength),header,word,cpToFC,chpx,pair}
}
function pictureLocation(story,cp){
 const target=story.cpToFC(cp),plc=story.chpx;
 if(!plc||plc.length<4||(plc.length-4)%8)throw Error('Picture location formatting is missing.');
 const n=(plc.length-4)/8;
 let found=null;
 for(let i=0;i<n;i++){
  if(target<u32(plc,i*4)||target>=u32(plc,(i+1)*4))continue;
  const pn=u32(plc,(n+1)*4+i*4)&0x003fffff,fkp=bytes(story.word,pn*512,512,'picture formatting page'),count=fkp[511];
  if(count<1||4*(count+1)+count>511)throw Error('Invalid picture formatting table.');
  for(let j=0;j<count;j++){
   if(target<u32(fkp,j*4)||target>=u32(fkp,(j+1)*4))continue;
   const pos=fkp[4*(count+1)+j]*2;
   if(pos===0)break;
   const len=fkp[pos];found=bytes(fkp,pos+1,len,'picture character properties');break;
  }
  break
 }
 if(!found)throw Error('No character properties for the embedded picture.');
 // SPRM operand-size field, parsed rather than scanning for JPEG signatures.
 let o=0,loc=null;
 while(o+2<=found.length){
  const sprm=u16(found,o),spra=sprm>>>13;o+=2;
  if(sprm===0x6a03){loc=u32(found,o);o+=4;continue}
  const fixed=[1,1,2,4,2,2,-1,3][spra];
  if(fixed>=0){o+=fixed;continue}
  if(o>=found.length)break;
  const len=found[o];o+=1+len;
 }
 if(loc===null)throw Error('Embedded image has no valid picture location.');
 return loc;
}
function readImage(data,location,cp){
 const total=u32(data,location),headerSize=u16(data,location+4);
 if(headerSize!==68||total<76||total>MAX)throw Error('Unsupported inline picture header.');
 const pic=bytes(data,location,total,'embedded picture');
 let start=headerSize;
 // MM_SHAPEFILE contains an optional ANSI name, but never access that path.
 if(u16(pic,6)===0x0066)start+=1+pic[start];
 const w=u16(pic,28),h=u16(pic,30),mx=u16(pic,32)||1000,my=u16(pic,34)||1000;
 if(!w||!h)throw Error('Embedded picture has invalid dimensions.');
 const crops=[i16(pic,36),i16(pic,38),i16(pic,40),i16(pic,42)];
 if(crops.some(Boolean))throw Error('This source includes cropped legacy artwork. Import a genuine .docx to preserve its crop accurately.');
 function recordAt(o,end){
  need(pic,o,8,'OfficeArt record');const version=u16(pic,o),type=u16(pic,o+2),size=u32(pic,o+4),body=o+8;
  if(body+size>end)throw Error('Incomplete embedded OfficeArt record.');
  return {version,type,size,body,end:body+size};
 }
 let image=null;
 const jpegTypes=new Set([0xf01d,0xf02a]),pngTypes=new Set([0xf01e]);
 function readBlip(o,end){
  const r=recordAt(o,end);const kind=jpegTypes.has(r.type)?'jpeg':pngTypes.has(r.type)?'png':null;
  if(!kind)return false;
  // Single-UID or double-UID bitmap blips have 17 or 33 bytes before pixels.
  for(let skip of [17,33]){
   if(r.body+skip>=r.end)continue;
   let img=pic.subarray(r.body+skip,r.end);
   const valid=kind==='jpeg'?img.length>4&&img[0]===255&&img[1]===216&&img[img.length-2]===255&&img[img.length-1]===217:
    img.length>12&&[137,80,78,71,13,10,26,10].every((v,i)=>img[i]===v);
   if(valid){if(image)throw Error('More than one image in a single legacy drawing.');image={cp,kind,bytes:img.slice(),widthTwips:Math.round(w*mx/1000),heightTwips:Math.round(h*my/1000)};return true}
  }
  throw Error('Embedded '+kind.toUpperCase()+' picture is damaged or unsupported.');
 }
 let o=start;
 while(o+8<=pic.length){
  const r=recordAt(o,pic.length);
  if(r.type===0xf007){
   if(r.size<36)throw Error('Embedded blip storage is incomplete.');
   const nameLength=pic[r.body+33],blip=r.body+36+nameLength;
   if(blip+8<=r.end)readBlip(blip,r.end);
  }else if(jpegTypes.has(r.type)||pngTypes.has(r.type))readBlip(o,r.end);
  o=r.end
 }
 if(!image)throw Error('Legacy mark artwork uses an unsupported image format or external link. No image has been guessed or omitted.');
 return image;
}
function inspect(input){
 const storage=compound(input),story=fibAndText(storage);
 const images=[],data=storage.stream('Data',false);
 for(let cp=0;cp<story.text.length;cp++){
  const code=story.text.charCodeAt(cp);
  if(code===1){
   if(!data)throw Error('The Word document has a picture marker but no embedded image data.');
   const location=pictureLocation(story,cp);images.push(readImage(data,location,cp));
  }else if(code<32&&![9,11,12,13].includes(code)){
   throw Error('Unsupported legacy document control (U+'+code.toString(16).padStart(4,'0')+'). This browser reader is intended for standard NIPO Gazette exports.');
  }
 }
 const marks=[...story.text.matchAll(/\(\s*1\s*\)\s*Mark\s*No\.?\s*:\s*([^;\s]+)/gi)].map(m=>({number:m[1],cp:m.index}));
 if(!marks.length)throw Error('No NIPO trademark notices were found in the main Word story.');
 // Associate pictures by their exact source character position, not by index.
 for(let m of marks)m.images=images.filter(i=>i.cp>=m.cp&&i.cp<(marks[marks.indexOf(m)+1]?.cp??story.text.length)).length;
 if(images.some(i=>i.cp<marks[0].cp))throw Error('Artwork outside a trademark notice requires manual import.');
 const headerLine=story.header.split(/\r/).map(s=>s.trim()).find(s=>/^L\s*\d+\s+English\s*\(\d+\s+Marks\)$/i.test(s))||'';
 return {text:story.text,images,marks,header:headerLine,sourceBytes:input.byteLength}
}
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main',
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships',
REL='http://schemas.openxmlformats.org/package/2006/relationships',
CT='http://schemas.openxmlformats.org/package/2006/content-types',
WP='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
A='http://schemas.openxmlformats.org/drawingml/2006/main',
PIC='http://schemas.openxmlformats.org/drawingml/2006/picture';
const xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const esc=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c]));
const runText=t=>'<w:r><w:t xml:space="preserve">'+esc(t)+'</w:t></w:r>';
function packageFrom(parsed,zip){
 const entries=new Map(),put=(name,content)=>entries.set(name,typeof content==='string'?zip.encode(content):content);
 const relationship=(id,type,target)=>'<Relationship Id="'+id+'" Type="'+R+'/'+type+'" Target="'+esc(target)+'"/>';
 const rels=[relationship('rStyles','styles','styles.xml'),relationship('rFooter','footer','footer1.xml')];
 if(parsed.header)rels.push(relationship('rHeader','header','header1.xml'));
 const picByCP=new Map(parsed.images.map((image,i)=>[image.cp,{...image,id:i+1}]));
 let body=[],runs=[],text='',containsPic=false,paraEmpty=true;
 function flushText(){if(text){runs.push(runText(text));text='';paraEmpty=false}}
 function paragraph(){
  flushText();
  const jc=containsPic?'center':paraEmpty?'left':'both';
  const size=paraEmpty?'100':'0';
  body.push('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="'+jc+'"/>'+(paraEmpty?'<w:rPr><w:sz w:val="10"/></w:rPr>':'')+'</w:pPr>'+runs.join('')+'</w:p>');
  runs=[];containsPic=false;paraEmpty=true
 }
 const actual=parsed.images.length;
 for(let cp=0;cp<parsed.text.length;cp++){
  const code=parsed.text.charCodeAt(cp);
  if(code===13){paragraph();continue}
  if(code===12){if(runs.length||text)paragraph();continue} // continuous sections separate notices, not new pages
  if(code===11||code===9){flushText();runs.push(code===11?'<w:r><w:br/></w:r>':'<w:r><w:tab/></w:r>');paraEmpty=false;continue}
  if(code===1){
   flushText();const image=picByCP.get(cp);if(!image)throw Error('A picture marker was not recovered.');
   const id=image.id,ext=image.kind==='jpeg'?'jpeg':'png',rid='rImg'+id,name='mark-'+id+'.'+ext;
   put('word/media/'+name,image.bytes);
   rels.push(relationship(rid,'image','media/'+name));
   let cx=Math.max(1,image.widthTwips)*635,cy=Math.max(1,image.heightTwips)*635;
   const limit=6000000,scale=Math.min(1,limit/Math.max(cx,cy));cx=Math.round(cx*scale);cy=Math.round(cy*scale);
   runs.push('<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="'+cx+'" cy="'+cy+'"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="'+id+'" name="Original mark '+id+'"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="'+PIC+'"><pic:pic><pic:nvPicPr><pic:cNvPr id="'+id+'" name="'+name+'"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="'+rid+'"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="'+cx+'" cy="'+cy+'"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>');
   containsPic=true;paraEmpty=false;continue
  }
  text+=parsed.text[cp]
 }
 if(runs.length||text)paragraph();
 const ns=' xmlns:w="'+W+'" xmlns:r="'+R+'" xmlns:wp="'+WP+'" xmlns:a="'+A+'" xmlns:pic="'+PIC+'"';
 const sect='<w:sectPr>'+(parsed.header?'<w:headerReference w:type="default" r:id="rHeader"/>':'')+'<w:footerReference w:type="default" r:id="rFooter"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1080" w:bottom="1440" w:left="1080" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="1"/></w:sectPr>';
 put('word/document.xml',xml+'<w:document'+ns+'><w:body>'+body.join('')+sect+'</w:body></w:document>');
 put('word/styles.xml',xml+'<w:styles xmlns:w="'+W+'"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Nirmala UI"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>');
 put('word/footer1.xml',xml+'<w:ftr xmlns:w="'+W+'"><w:p><w:pPr><w:jc w:val="center"/></w:pPr>'+runText('National Intellectual Property Office of Sri Lanka    Page ')+'<w:fldSimple w:instr=" PAGE ">'+runText('1')+'</w:fldSimple>'+runText(' of ')+'<w:fldSimple w:instr=" NUMPAGES ">'+runText('1')+'</w:fldSimple></w:p></w:ftr>');
 if(parsed.header)put('word/header1.xml',xml+'<w:hdr xmlns:w="'+W+'"><w:p><w:pPr><w:jc w:val="right"/></w:pPr>'+runText(parsed.header)+'</w:p></w:hdr>');
 put('word/_rels/document.xml.rels',xml+'<Relationships xmlns="'+REL+'">'+rels.join('')+'</Relationships>');
 put('_rels/.rels',xml+'<Relationships xmlns="'+REL+'">'+relationship('rId1','officeDocument','word/document.xml')+'</Relationships>');
 put('[Content_Types].xml',xml+'<Types xmlns="'+CT+'"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'+(parsed.header?'<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>':'')+'</Types>');
 return entries;
}
function convert(input,zip){const parsed=inspect(input);return {entries:packageFrom(parsed,zip),parsed};}
return {inspect,convert};
})();
if(typeof module!=='undefined')module.exports=LegacyDoc;
