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
function parseCond(s){
  s=String(s).trim();if(!s)return null;
  const m=s.match(/^(.+?)\s*(!=|<>|=|:)\s*(.+)$/);
  if(!m)return {bad:true,text:s};
  return {el:norm(m[1]),neg:m[2]!=='='&&m[2]!==':',vals:new Set(m[3].split('/').map(norm)),text:`${m[1].trim()} ${m[2]==='='||m[2]===':'?'=':'≠'} ${m[3].trim()}`}}
const splitConds=t=>String(t??'').split(/[;,\n|]+|\s+AND\s+/i).map(parseCond).filter(Boolean);
function buildLogics(rows,map){
  const h=headerRow(rows),out=[],warn=[];
  for(let i=h+1;i<rows.length;i++){const r=rows[i]||[];
    const from=norm(r[map.from]);if(!from)continue;
    const to=map.to!=null?norm(r[map.to]):'';
    const conds=[];for(const ci of map.cond||[])for(const c of splitConds(r[ci])){if(c.bad)warn.push(`Row ${i+1}: "${c.text}" has no "=" so it was skipped`);else conds.push(c)}
    let trigger=null;if(map.trigger!=null&&String(r[map.trigger]??'').trim()){trigger=parseCond(r[map.trigger]);if(trigger?.bad){warn.push(`Row ${i+1}: trigger "${trigger.text}" has no "="`);trigger=null}}
    const id=map.id!=null&&String(r[map.id]??'').trim()?String(r[map.id]).trim():(to?`${from} → ${to}`:from);
    out.push({id,from,to,conds,trigger,row:i+1})}
  return {logics:out,warn}}
/* ---------- time ---------- */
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
/* ---------- verification engine ---------- */
function verify(logics,events,moveWords,clearWords=[]){
  const MW=new Set(moveWords.map(norm).filter(Boolean)),CW=new Set(clearWords.map(norm).filter(Boolean));
  const state=new Map(),byEl=new Map(),trig=new Map(),bySig=new Map(),known=new Set();
  const add=(m,k,v)=>{if(!m.has(k))m.set(k,[]);m.get(k).push(v)};
  logics.forEach((L,li)=>{Object.assign(L,{ok:L.conds.map(()=>false),unmet:L.conds.length,sets:0,met:0,clears:0,moves:0,viol:0});
    L.conds.forEach((c,ci)=>add(byEl,c.el,[li,ci]));known.add(L.from);
    if(L.trigger)add(trig,L.trigger.el,li);else add(bySig,L.from,li)});
  const viol=[],moves=[];
  const unmetList=L=>L.conds.filter((c,i)=>!L.ok[i]).map(c=>({c,was:state.has(c.el)?state.get(c.el):null}));
  const check=(e,cands,how,type)=>{
    const mv=type==='Movement',ok=cands.find(li=>logics[li].unmet===0);
    if(ok!=null){const L=logics[ok];if(mv){L.moves++;moves.push({e,li:ok,ok:true})}else{L.clears++;L.sets++}return}
    const best=cands.reduce((a,b)=>logics[b].unmet<logics[a].unmet?b:a);const L=logics[best];
    if(mv){L.moves++;moves.push({e,li:best,ok:false})}else L.clears++;
    L.viol++;
    viol.push({type,time:e.time,key:e.key,row:e.row,signal:L.from,logic:L.id,to:L.to,how,others:cands.length-1,unmet:unmetList(L)})};
  for(const e of events){
    for(const li of trig.get(e.el)||[])if(logics[li].trigger.vals.has(e.st)!==logics[li].trigger.neg)check(e,[li],`${e.el} ${e.st}`,'Movement');
    if(CW.has(e.st)&&state.get(e.el)!==e.st){const c=logics.map((L,i)=>L.from===e.el?i:-1).filter(i=>i>=0);if(c.length)check(e,c,`${e.el} ${e.st}`,'Signal cleared')}
    if(MW.has(e.st)){const c=bySig.get(e.el);
      if(c)check(e,c,`${e.el} ${e.st}`,'Movement');
      else if(!known.has(e.el)&&!trig.has(e.el))viol.push({type:'No logic defined',time:e.time,key:e.key,row:e.row,signal:e.el,logic:'',to:'',how:`${e.el} ${e.st}`,others:0,unmet:[],nologic:true})}
    if(state.get(e.el)===e.st)continue;state.set(e.el,e.st);
    for(const [li,ci] of byEl.get(e.el)||[]){const L=logics[li],c=L.conds[ci];
      const now=c.vals.has(e.st)!==c.neg;
      if(now!==L.ok[ci]){L.ok[ci]=now;L.unmet+=now?-1:1;if(L.unmet===0)L.met++}}}
  return {viol,moves}}
