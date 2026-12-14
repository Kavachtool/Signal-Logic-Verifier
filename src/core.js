const norm=v=>String(v??'').trim().toUpperCase();
/* ---------- XLSX reader (zip + XML), no libraries ---------- */
async function inflateRaw(u8){const s=new Blob([u8]).stream().pipeThrough(new DecompressionStream('deflate-raw'));return new Uint8Array(await new Response(s).arrayBuffer())}
async function unzip(buf){
  const d=new DataView(buf),u=new Uint8Array(buf),td=new TextDecoder();let e=-1;
  for(let i=u.length-22;i>=Math.max(0,u.length-65557);i--)if(d.getUint32(i,true)===0x06054b50){e=i;break}
  if(e<0)throw Error('This does not look like an .xlsx file. Old .xls files are not supported: save it as .xlsx or .csv.');
  const n=d.getUint16(e+10,true);let p=d.getUint32(e+16,true);const files={};
  for(let k=0;k<n;k++){
    const method=d.getUint16(p+10,true),csize=d.getUint32(p+20,true),nl=d.getUint16(p+28,true),xl=d.getUint16(p+30,true),cl=d.getUint16(p+32,true),off=d.getUint32(p+42,true);
    files[td.decode(u.subarray(p+46,p+46+nl)).replace(/^\/+/,'')]={method,csize,off};p+=46+nl+xl+cl}
  return async name=>{const f=files[name.replace(/^\/+/,'')];if(!f)return null;
    const start=f.off+30+d.getUint16(f.off+26,true)+d.getUint16(f.off+28,true),raw=u.subarray(start,start+f.csize);
    return td.decode(f.method===0?raw:await inflateRaw(raw))}
}
const tags=(node,name)=>Array.from(node.getElementsByTagNameNS('*',name));
const xml=s=>new DOMParser().parseFromString(s,'application/xml');
function colIdx(ref){let n=0;for(const ch of ref.replace(/\d+/g,''))n=n*26+ch.charCodeAt(0)-64;return n-1}
async function readXlsx(buf){
  const get=await unzip(buf);
  const wb=xml(await get('xl/workbook.xml')||'');const relsTxt=await get('xl/_rels/workbook.xml.rels');
  const rels={};if(relsTxt)for(const r of tags(xml(relsTxt),'Relationship'))rels[r.getAttribute('Id')]=r.getAttribute('Target');
  const ssTxt=await get('xl/sharedStrings.xml');
  const ss=ssTxt?tags(xml(ssTxt),'si').map(si=>tags(si,'t').filter(t=>t.parentNode.localName!=='rPh').map(t=>t.textContent).join('')):[];
  const sheets=[];
  for(const sh of tags(wb,'sheet')){
    const rid=Array.from(sh.attributes).find(a=>a.localName==='id'&&a.prefix)?.value;
    let target=rels[rid]||'';if(!target)continue;
    target=target.startsWith('/')?target.slice(1):'xl/'+target.replace(/^\.\//,'');
    const txt=await get(target);if(!txt)continue;
    const rows=[];
    for(const row of tags(xml(txt),'row')){
      const r=[];let auto=0;
      for(const c of tags(row,'c')){
        const ref=c.getAttribute('r');const ci=ref?colIdx(ref):auto;auto=ci+1;
        const t=c.getAttribute('t'),v=tags(c,'v')[0]?.textContent;let val='';
        if(t==='s')val=ss[+v]??'';else if(t==='inlineStr')val=tags(c,'t').map(x=>x.textContent).join('');
        else if(t==='b')val=v==='1'?'TRUE':'FALSE';else if(t==='str'||t==='e')val=v??'';
        else if(v!=null&&v!=='')val=Number(v);
        r[ci]=val}
      const ri=row.getAttribute('r');rows[ri?+ri-1:rows.length]=Array.from(r,x=>x??'')}
    sheets.push({name:sh.getAttribute('name'),rows:Array.from(rows,x=>x||[])})}
  return sheets}
function parseCSV(t){
  t=t.replace(/^﻿/,'');const first=t.split(/\r?\n/)[0];
  const dl=[',',';','\t'].map(c=>[c,first.split(c).length]).sort((a,b)=>b[1]-a[1])[0][0];
  const rows=[];let row=[],f='',q=false;
  for(let i=0;i<t.length;i++){const c=t[i];
    if(q){if(c==='"'){if(t[i+1]==='"'){f+='"';i++}else q=false}else f+=c}
    else if(c==='"')q=true;else if(c===dl){row.push(f);f=''}
    else if(c==='\n'||c==='\r'){if(c==='\r'&&t[i+1]==='\n')i++;row.push(f);rows.push(row);row=[];f=''}
    else f+=c}
  if(f!==''||row.length){row.push(f);rows.push(row)}
  return rows}
/* ---------- table helpers ---------- */
function headerRow(rows){
  const cnt=r=>(r||[]).filter(x=>String(x).trim()!=='').length;
  const max=Math.max(0,...rows.slice(0,30).map(cnt));
  for(let i=0;i<Math.min(30,rows.length);i++)if(cnt(rows[i])>=Math.max(2,Math.ceil(max*0.6)))return i;
  return 0}
const ROLES={
  logic:[['trigger',/trigger|movement|move/i],['from',/from|start|entry|source|^signal$/i],['to',/(^|\W)to(\W|$)|dest|exit|^end/i],['cond',/cond|require|interlock|check|rule/i],['id',/logic|route|id|name|no\.?$/i]],
  events:[['image',/^is ?image$|^image$|true ?value/i],['seq',/^seq/i],['station',/^(station|stn|station code|stn code)$/i],['date',/^date$/i],['time',/time|date|stamp/i],['state',/state|status|value|aspect|event|indication|condition|position/i],['element',/element|signal|device|object|tag|point|name|asset|equip|track|item|gear/i]]};
function autoMap(kind,headers){
  const m={};
  headers.forEach((h,i)=>{h=String(h).trim();if(!h)return;
    for(const [role,re] of ROLES[kind]){
      if(role==='cond'){if(re.test(h)){(m.cond=m.cond||[]).push(i);return}}
      else if(m[role]==null&&re.test(h)){m[role]=i;return}}});
  return m}
/* ---------- conditions ---------- */
function timeKey(v,dayFirst=true){
  if(typeof v==='number')return v<1?Math.round(v*864e5):Math.round((v-25569)*864e5);
  const s=String(v??'').trim();if(!s)return NaN;
  if(/^\d+(\.\d+)?$/.test(s))return timeKey(Number(s));
  const hms=(H,M,S,F,ap)=>{H=+H;if(ap){ap=ap.toUpperCase();if(ap==='PM'&&H<12)H+=12;if(ap==='AM'&&H===12)H=0}return((H*60+ +M)*60+ +(S||0))*1000+(F?Math.round(+('0.'+F)*1000):0)};
  const T='(\\d{1,2}):(\\d{2})(?::(\\d{2})(?:[.,:](\\d+))?)?\\s*(AM|PM)?';
  let m=s.match(new RegExp('^(\\d{4})[-/.](\\d{1,2})[-/.](\\d{1,2})(?:[ T,]+'+T+')?','i'));
  if(m)return Date.UTC(+m[1],m[2]-1,+m[3])+(m[4]?hms(m[4],m[5],m[6],m[7],m[8]):0);
  m=s.match(new RegExp('^(\\d{1,2})[-/.](\\d{1,2})[-/.](\\d{2,4})(?:[ T,]+'+T+')?','i'));
  if(m){let y=+m[3];if(y<100)y+=2000;const a=+m[1],b=+m[2];const [dd,mm]=dayFirst?[a,b]:[b,a];return Date.UTC(y,mm-1,dd)+(m[4]?hms(m[4],m[5],m[6],m[7],m[8]):0)}
  m=s.match(new RegExp('^'+T+'$','i'));if(m)return hms(m[1],m[2],m[3],m[4],m[5]);
  const p=Date.parse(s);return isNaN(p)?NaN:p}
function fmtTime(k){if(isNaN(k))return '';const d=new Date(k),z=n=>String(n).padStart(2,'0');
  const t=`${z(d.getUTCHours())}:${z(d.getUTCMinutes())}:${z(d.getUTCSeconds())}${d.getUTCMilliseconds()?'.'+String(d.getUTCMilliseconds()).padStart(3,'0'):''}`;
  return k<864e5?t:`${d.getUTCFullYear()}-${z(d.getUTCMonth()+1)}-${z(d.getUTCDate())} ${t}`}
function buildEvents(rows,map,dayFirst){
  const h=headerRow(rows),ev=[];let bad=0;
  for(let i=h+1;i<rows.length;i++){const r=rows[i]||[];const el=norm(r[map.element]);if(!el)continue;
    let raw=r[map.time];if(map.date!=null&&map.date!==map.time&&String(r[map.date]??'').trim()!==''){const d=r[map.date];if(typeof d==='number'&&typeof raw==='number')raw=Math.floor(d)+(raw%1);else raw=`${typeof d==='number'?fmtTime(timeKey(Math.floor(d))).slice(0,10):String(d).trim()} ${typeof raw==='number'?fmtTime(timeKey(raw%1)):String(raw??'').trim()}`}
    const key=timeKey(raw,dayFirst);if(isNaN(key))bad++;
    ev.push({key,time:typeof raw==='number'?fmtTime(key)||String(raw??''):String(raw).trim(),el,st:norm(r[map.state]),row:i+1,stn:map.station!=null?norm(r[map.station]):'',img:map.image!=null&&/^(TRUE|1|YES|Y)$/.test(norm(r[map.image])),seq:map.seq!=null?String(r[map.seq]??''):''})}
  ev.sort((a,b)=>(isNaN(a.key)||isNaN(b.key)?0:a.key-b.key)||a.row-b.row);
  // overlapping log files repeat the same rows: keep one of each (same time, relay, state, sequence number and image flag)
  {const seen=new Set();let w=0;for(const e of ev){const k=e.key+'|'+e.el+'|'+e.st+'|'+e.seq+'|'+e.img;if(seen.has(k))continue;seen.add(k);ev[w++]=e}ev.length=w}
  return {events:ev,badTimes:bad}}
