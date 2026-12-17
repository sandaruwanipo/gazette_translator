/* Minimal ZIP reader/writer for Office Open XML. Supports stored/deflated entries and UTF-8 names. */
const Zip = (() => {
const te=new TextEncoder(),td=new TextDecoder(), u16=(d,o)=>d.getUint16(o,true),u32=(d,o)=>d.getUint32(o,true);
const table=Uint32Array.from({length:256},(_,n)=>{let c=n;for(let i=0;i<8;i++)c=c&1?0xedb88320^(c>>>1):c>>>1;return c>>>0});
function crc(b){let c=0xffffffff;for(const v of b)c=table[(c^v)&255]^(c>>>8);return(c^0xffffffff)>>>0}
function detect(source){
 const b=source instanceof Uint8Array?source:new Uint8Array(source);
 if(b.length>=8&&[0xd0,0xcf,0x11,0xe0,0xa1,0xb1,0x1a,0xe1].every((v,i)=>b[i]===v))return 'ole';
 if(b.length>=4&&b[0]===0x50&&b[1]===0x4b&&b[2]===3&&b[3]===4)return 'zip';
 const prefix=td.decode(b.slice(0,64)).replace(/^\uFEFF/,'').trimStart();
 if(prefix.startsWith('{\\rtf'))return 'rtf';
 return 'unknown';
}
function endDirectory(b,d){
 // Office/ZIP writers sometimes leave bytes after the END record. Prefer a
 // standard exact-end record, then accept a structurally verified directory
 // followed by padding. Do not interpret a signature alone as a directory.
 let padded=null;
 for(let i=b.length-22;i>=0;i--){
  if(b[i]!==0x50||u32(d,i)!==0x06054b50)continue;
  const end=i+22+u16(d,i+20);
  if(end>b.length||u16(d,i+4)!==0||u16(d,i+6)!==0)continue;
  const count=u16(d,i+10),size=u32(d,i+12),offset=u32(d,i+16);
  if(count===65535||offset===0xffffffff||size===0xffffffff||count===0||offset+size>i||offset+46>b.length||u32(d,offset)!==0x02014b50)continue;
  const candidate={i,count,size,offset};
  if(end===b.length)return candidate;
  if(!padded)padded=candidate;
 }
 if(padded)return padded;
 throw Error('ZIP end-directory is missing or invalid. The file may be damaged, incomplete, encrypted, or not a Word ZIP package.');
}
async function read(source){
 const b=source instanceof Uint8Array?source:new Uint8Array(source),d=new DataView(b.buffer,b.byteOffset,b.byteLength);
 if(detect(b)!=='zip')throw Error('File contents are not a .docx ZIP container.');
 const {count,size:directorySize,offset}=endDirectory(b,d);
 let o=offset,total=0,entries=new Map();
 for(let i=0;i<count;i++){
  if(o+46>offset+directorySize||u32(d,o)!==0x02014b50)throw Error('Invalid ZIP directory.');
  let flag=u16(d,o+8),method=u16(d,o+10),expected=u32(d,o+16),size=u32(d,o+20),rawSize=u32(d,o+24),n=u16(d,o+28),x=u16(d,o+30),c=u16(d,o+32),p=u32(d,o+42);
  if(o+46+n+x+c>offset+directorySize)throw Error('Truncated ZIP directory entry.');
  let name=td.decode(b.slice(o+46,o+46+n));o+=46+n+x+c;
  if(entries.has(name))throw Error('Duplicate ZIP entry: '+name);
  if(flag&1||p+30>b.length||u32(d,p)!==0x04034b50)throw Error('Encrypted or invalid Word document.');
  let s=p+30+u16(d,p+26)+u16(d,p+28);
  if(s+size>b.length||rawSize>100*1024*1024||(total+=rawSize)>180*1024*1024)throw Error('Document exceeds processing limits.');
  let compressed=b.slice(s,s+size),data;
  if(method===0)data=compressed;
  else if(method===8){
   const stream=new Blob([compressed]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
   data=new Uint8Array(await new Response(stream).arrayBuffer())
  }else throw Error('Unsupported ZIP compression method: '+method);
  if(data.length!==rawSize||crc(data)!==expected)throw Error('Damaged entry: '+name);
  entries.set(name,data);
 }
 if(!entries.has('[Content_Types].xml')||!entries.has('word/document.xml'))throw Error('The ZIP file does not contain an editable Word document.');
 return entries;
}
function buffer(n){let b=new Uint8Array(n),d=new DataView(b.buffer);return {b,w16:(o,v)=>d.setUint16(o,v,true),w32:(o,v)=>d.setUint32(o,v,true)}}
function write(entries){let local=[],central=[],offset=0,cs=0;for(let [name,data] of entries){if(typeof data==='string')data=te.encode(data);let n=te.encode(name),sum=crc(data);let h=buffer(30);h.w32(0,0x04034b50);h.w16(4,20);h.w16(6,2048);h.w32(14,sum);h.w32(18,data.length);h.w32(22,data.length);h.w16(26,n.length);local.push(h.b,n,data);let c=buffer(46);c.w32(0,0x02014b50);c.w16(4,20);c.w16(6,20);c.w16(8,2048);c.w32(16,sum);c.w32(20,data.length);c.w32(24,data.length);c.w16(28,n.length);c.w32(42,offset);central.push(c.b,n);cs+=46+n.length;offset+=30+n.length+data.length}let end=buffer(22);end.w32(0,0x06054b50);end.w16(8,entries.size);end.w16(10,entries.size);end.w32(12,cs);end.w32(16,offset);return new Blob([...local,...central,end.b],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'})}
return {read,write,detect,decode:b=>td.decode(b),encode:s=>te.encode(s)}
})();
if(typeof module!=='undefined')module.exports=Zip;
