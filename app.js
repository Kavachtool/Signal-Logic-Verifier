{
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
// Excel's built-in colour palette (index 8 onward) and a rough colour class for a font colour index
const PAL=(()=>{const h='000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF800000008000000080808000800080008080C0C0C0808080'+'9999FF993366FFFFCC CCFFFF660066FF80800066CC CCCCFF000080FF00FFFFFF0000FFFF800080800000008080 0000FF00CCFFCCFFFFCCFFCCFFFF99 99CCFFFF99CCCC99FFFFCC993366FF33CCCC99CC00FFCC00FF9900FF6600666699969696003366339966003300333300993300993366333399333333'.replace(/\s/g,'');const a=[];for(let i=0;i<8;i++)a.push(null);for(let k=0;k<56;k++){const x=h.slice(k*6,k*6+6);a.push([parseInt(x.slice(0,2),16),parseInt(x.slice(2,4),16),parseInt(x.slice(4,6),16)])}for(let i=0;i<8;i++)a[i]=a[8+i];return a})();
function colOf(pal,icv){const c=pal[icv];if(!c)return '';const [r,g,b]=c;if(r>150&&g<110&&b<110)return 'red';if(g>=100&&g>r+40&&g>b+20)return 'green';return ''}
/* ---------- old Excel .xls (BIFF8) reader, no libraries ---------- */
function readCFB(buf){
  const d=new DataView(buf),u=new Uint8Array(buf);
  if(d.getUint32(0,true)!==0xE011CFD0)throw Error('Not an Excel .xls file');
  const ss=1<<d.getUint16(30,true),mss=1<<d.getUint16(32,true),off=s=>(s+1)*ss;
  const difat=[];for(let i=0;i<109;i++){const v=d.getInt32(76+i*4,true);if(v>=0)difat.push(v)}
  let ds=d.getInt32(68,true),dn=d.getUint32(72,true);
  while(ds>=0&&dn--){for(let i=0;i<ss/4-1;i++){const v=d.getInt32(off(ds)+i*4,true);if(v>=0)difat.push(v)}ds=d.getInt32(off(ds)+ss-4,true)}
  const fat=new Int32Array(difat.length*ss/4);difat.forEach((s,k)=>{for(let i=0;i<ss/4;i++)fat[k*ss/4+i]=d.getInt32(off(s)+i*4,true)});
  const chain=(s,tbl)=>{const out=[];const seen=new Set();while(s>=0&&!seen.has(s)&&s<tbl.length){seen.add(s);out.push(s);s=tbl[s]}return out};
  const readBig=(s,size)=>{const c=chain(s,fat),o=new Uint8Array(c.length*ss);c.forEach((x,i)=>o.set(u.subarray(off(x),off(x)+ss),i*ss));return o.subarray(0,size)};
  const dirB=readBig(d.getInt32(48,true),1e9),dv=new DataView(dirB.buffer,dirB.byteOffset,dirB.byteLength),ents=[];
  for(let p=0;p+128<=dirB.length;p+=128){const nl=dv.getUint16(p+64,true);let name='';for(let i=0;i<Math.max(0,nl-2);i+=2)name+=String.fromCharCode(dv.getUint16(p+i,true));
    ents.push({name,type:dirB[p+66],start:dv.getInt32(p+116,true),size:dv.getUint32(p+120,true)})}
  const root=ents[0],cut=d.getUint32(56,true);let mini=null,mfat=null;
  const get=name=>{const e=ents.find(x=>x.name.toLowerCase()===name.toLowerCase()&&x.type===2);if(!e)return null;
    if(e.size>=cut)return readBig(e.start,e.size);
    if(!mini){mini=readBig(root.start,root.size);const mf=readBig(d.getInt32(60,true),d.getUint32(64,true)*ss);const mv=new DataView(mf.buffer,mf.byteOffset,mf.byteLength);mfat=new Int32Array(mf.length/4);for(let i=0;i<mfat.length;i++)mfat[i]=mv.getInt32(i*4,true)}
    const c=chain(e.start,mfat),o=new Uint8Array(c.length*mss);c.forEach((x,i)=>o.set(mini.subarray(x*mss,x*mss+mss),i*mss));return o.subarray(0,e.size)};
  return get}
function readXls(buf){
  const get=readCFB(buf),wb=get('Workbook')||get('Book');if(!wb)throw Error('No workbook found inside this .xls file');
  const dv=new DataView(wb.buffer,wb.byteOffset,wb.byteLength);
  const recs=[];for(let p=0;p+4<=wb.length;){const t=dv.getUint16(p,true),l=dv.getUint16(p+2,true);recs.push({t,p:p+4,l});p+=4+l}
  const dec1=new TextDecoder('windows-1252'),dec2=new TextDecoder('utf-16le');
  const str=(p,cch,hi)=>hi?dec2.decode(wb.subarray(p,p+cch*2)):dec1.decode(wb.subarray(p,p+cch));
  const rk=v=>{let n;if(v&2)n=v>>2;else{const b=new DataView(new ArrayBuffer(8));b.setUint32(4,v&0xFFFFFFFC,true);n=b.getFloat64(0,true)}return v&1?n/100:n};
  const sheets=[],sst=[],fonts=[],xfs=[],pal=PAL.slice();let cur=null,pendStr=null;
  for(let i=0;i<recs.length;i++){const {t,p,l}=recs[i];
    if(t===0x0031)fonts.push(dv.getUint16(p+4,true));
    else if(t===0x00E0)xfs.push(dv.getUint16(p,true));
    else if(t===0x0092){const n=dv.getUint16(p,true);for(let k=0;k<n;k++)pal[8+k]=[wb[p+2+k*4],wb[p+3+k*4],wb[p+4+k*4]]}
    else if(t===0x0085){const cch=wb[p+6],hi=wb[p+7]&1;sheets.push({pos:dv.getUint32(p,true),name:str(p+8,cch,hi),rows:[]})}
    else if(t===0x00FC){ // SST with CONTINUE
      const segs=[[p,p+l]];while(recs[i+1]&&recs[i+1].t===0x003C){i++;segs.push([recs[i].p,recs[i].p+recs[i].l])}
      let si=0,q=p+8;const need=()=>{if(q>=segs[si][1]&&si<segs.length-1){si++;q=segs[si][0]}};
      const u8=()=>{need();return wb[q++]},u16=()=>u8()|(u8()<<8),u32=()=>(u16()|(u16()<<16))>>>0;
      const n=dv.getUint32(p+4,true);
      for(let k=0;k<n&&si<segs.length;k++){let cch=u16(),fl=u8(),runs=fl&8?u16():0,ext=fl&4?u32():0,s='';
        while(cch>0){need();const hi=fl&1,avail=Math.floor((segs[si][1]-q)/(hi?2:1)),take=Math.min(cch,avail);s+=str(q,take,hi);q+=take*(hi?2:1);cch-=take;if(cch>0){si++;q=segs[si][0];fl=wb[q++]}}
        const rr=[];for(let j=0;j<runs;j++)rr.push([u16(),u16()]);for(let j=0;j<ext;j++)u8();sst.push(rr.length?Object.assign(new String(s),{runs:rr}):s)}}
    else if(t===0x0809){cur=sheets.find(s=>s.pos===p-4)||null}
    else if(cur){const r=()=>dv.getUint16(p,true),c=()=>dv.getUint16(p+2,true),set=(R,C,v)=>{(cur.rows[R]||(cur.rows[R]=[]))[C]=v};
      if(t===0x00FD){const R=r(),C=c(),v=sst[dv.getUint32(p+6,true)]??'',xf=dv.getUint16(p+4,true);set(R,C,String(v));
        // keep a copy without the text written in green (TOC note: old values green, new changes red)
        const col=f=>colOf(pal,fonts[f>=4?f-1:f]),base=col(xfs[xf]);if(base==='green'||v.runs){let out='',fc=base,ri=0;const str2=String(v);for(let k=0;k<str2.length;k++){while(v.runs&&ri<v.runs.length&&v.runs[ri][0]<=k){fc=col(v.runs[ri][1]);ri++}out+=fc==='green'&&/[A-Za-z0-9-]/.test(str2[k])?' ':str2[k]}
          if(out.replace(/\s+/g,' ')!==str2.replace(/\s+/g,' '))(cur.cur||(cur.cur={}))[R+','+C]=out}}
      else if(t===0x0203)set(r(),c(),dv.getFloat64(p+6,true));
      else if(t===0x027E)set(r(),c(),rk(dv.getUint32(p+6,true)));
      else if(t===0x00BD){const R=r();let C=c();for(let q=p+4;q+6<=p+l-2;q+=6)set(R,C++,rk(dv.getUint32(q+2,true)))}
      else if(t===0x0204){const cch=dv.getUint16(p+6,true);set(r(),c(),str(p+9,cch,wb[p+8]&1))}
      else if(t===0x0205)set(r(),c(),wb[p+7]?'#ERR':wb[p+6]?'TRUE':'FALSE');
      else if(t===0x0006){const R=r(),C=c();if(dv.getUint16(p+12,true)===0xFFFF){const k=wb[p+6];if(k===0)pendStr=[R,C];else if(k===1)set(R,C,wb[p+8]?'TRUE':'FALSE')}else set(R,C,dv.getFloat64(p+6,true))}
      else if(t===0x0207&&pendStr){const cch=dv.getUint16(p,true);set(pendStr[0],pendStr[1],str(p+3,cch,wb[p+2]&1));pendStr=null}
      else if(t===0x000A)cur=null}}
  return sheets.map(s=>({name:s.name,rows:Array.from(s.rows,r=>Array.from(r||[],x=>x??'')),cur:s.cur||null}))}
/* ---------- Kavach control table + IXL relay log ---------- */
function findControlTable(sheets){
  for(let i=0;i<sheets.length;i++){const rows=sheets[i].rows;
    for(let r=0;r<Math.min(10,rows.length);r++){const t=(rows[r]||[]).map(x=>String(x).toLowerCase());
      if(t.some(x=>x.includes('entry signal'))&&t.some(x=>x.includes('exit signal'))&&t.some(x=>x.includes('points')))return {si:i,h:r}}}
  return null}
// TINs (Kavach track identification numbers): "N-20 N-21" is one stretch named in both directions; overlap may list alternatives "[N-41] or [N-41, N-60 W 131R]"
const tinList=s=>String(s??'').replace(/(N-\d+)\s+(\d+)\b/g,'$1$2').replace(/\bW\s*[\d\/ ,]+[NR]\b[\d\/ ,NR]*/g,' ').split(/[,\n.;]+/).map(x=>(x.match(/N-?\d+/gi)||[]).map(y=>y.toUpperCase().replace(/^N(?=\d)/,'N-')).join(' ')).filter(Boolean);
function tinCells(route,ovl){const tins=[...new Set(tinList(route))];const groups=String(ovl??'').split(/\]\s*(?:,|\bor\b)?\s*\[|\s+or\s+/i).map(g=>tinList(g.replace(/[\[\]]/g,''))).filter(g=>g.length);
  const tinOv=groups.length?[...new Set(groups[0].filter(t=>groups.every(g=>g.includes(t))))].filter(t=>!tins.includes(t)):[];return {tins,tinOv,tinOvAlt:groups.length>1}}
const items=s=>String(s??'').split(/[,\n]+/).map(x=>x.trim()).filter(Boolean);
function parseControlTable(rows,h,curTxt){
  const H=(rows[h]||[]).map(x=>String(x).replace(/\s+/g,' ').trim().toLowerCase());
  const col=re=>H.findIndex(x=>re.test(x));
  const c={sno:col(/^s\.? ?no/),entry:col(/entry signal$/),exit:col(/exit signal$/),type:col(/signal type/),line:col(/line/),ea:col(/aspect of entry/),xa:col(/aspects? of exit/),pts:col(/points/),trk:col(/track ckt up in route/),ovl:col(/track ckt up in overlap/),tin:H.findIndex(x=>/^tins?\b.*free/.test(x)&&!/overlap/.test(x)),tino:H.findIndex(x=>/^tins?\b.*overlap/.test(x))};
  const sub=(rows[h+1]||[]).map(x=>String(x).toLowerCase());
  const hasSub=sub.some(x=>x.includes('normal')||x.includes('reverse'));
  const pr=c.pts>=0&&sub[c.pts+1]?.includes('reverse')?c.pts+1:-1;
  const routes=[];let cur=null,lastEA='';
  for(let r=h+(hasSub?2:1);r<rows.length;r++){const R=rows[r]||[];const g=i=>i>=0?String(R[i]??'').trim():'',gc=i=>i>=0&&curTxt&&curTxt[r+","+i]!=null?curTxt[r+","+i].trim():g(i);
    if(g(c.sno)){cur={sno:g(c.sno),entry:norm(g(c.entry)),exit:norm(g(c.exit)),type:g(c.type).replace(/\s+/g,' '),line:g(c.line).replace(/\s+/g,' '),
      pn:items(g(c.pts)).filter(x=>x!=='-'),pr:items(g(pr)).filter(x=>x!=='-'),tracks:items(g(c.trk)).filter(x=>x!=='-'),overlap:items(g(c.ovl)).filter(x=>x!=='-'),...tinCells(gc(c.tin),gc(c.tino)),aspects:[],row:r+1};
      routes.push(cur);lastEA=''}
    if(cur){const ea=g(c.ea)||lastEA,xa=g(c.xa);lastEA=ea;if(ea||xa)cur.aspects.push([ea.replace(/\s+/g,' '),xa])}}
  const out=routes.filter(x=>x.entry&&x.exit);
  out.colsMissing=Object.entries({'Entry Signal':c.entry,'Exit Signal':c.exit,'Requires Points':c.pts,'Requires Track Ckt Up in Route':c.trk,'Aspect of Entry Signal':c.ea}).filter(([k,v])=>v<0).map(([k])=>k);
  return out}
const NAMING_DEFAULT={signal:'{s} | {s}Z | *_{s} | *_{s}Z',red:'{s}RECR',callon:'{s}HECR | {s}UECR',route:'{entry}_*_{exit}_RSR | {entry}_{exit}_RSR',pointN:'{p}NWKR',pointR:'{p}RWKR',track:'{t}TPR | {t}PR | *_{t}TPR | *_{t}PR',lc:'{lc}LXPR | LC{lc}LXPR'};
const reEsc=x=>x.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');
function makeResolver(R,naming){
  const list=[...R],cache=new Map();
  // first pattern (in the order written) that matches a relay in the log wins; exact names before wildcards
  const find=(pats,vars)=>{const key=pats+'\u0001'+JSON.stringify(vars);if(cache.has(key))return cache.get(key);let out=null;
    for(const raw of String(pats).split('|').map(x=>x.trim()).filter(Boolean)){
      let pat=raw;for(const [k,v] of Object.entries(vars))pat=pat.split('{'+k+'}').join('\u0002'+k+'\u0003');
      const src='^'+reEsc(pat).replace(/\\\*/g,'.*').replace(/\u0002(\w+)\u0003/g,(m,k)=>reEsc(vars[k]))+'$';
      if(!raw.includes('*')){const exact=src.slice(1,-1).replace(/\\(.)/g,'$1');if(R.has(exact)){out=exact;break}continue}
      const re=new RegExp(src);const hit=list.filter(x=>re.test(x)).sort((a,b)=>a.length-b.length)[0];if(hit){out=hit;break}}
    cache.set(key,out);return out};
  const sigIds=name=>{const pm=String(name).match(/\(\s*([A-Z]+\d+[A-Z]*)\s*\)/i);const n=norm(pm?pm[1]:String(name).replace(/\(.*?\)/g,'')).replace(/\s+/g,'');const ids=[];
    for(const raw of naming.signal.split('|').map(x=>x.trim()).filter(Boolean)){const pat=raw.split('{s}').join(n);
      if(!pat.includes('*')){ids.push(pat);continue}
      const re=new RegExp('^'+reEsc(pat).replace(/\\\*/g,'[A-Z0-9_]*')+'(RECR|_)');for(const x of list){const m=x.match(re);if(m)ids.push(x.slice(0,x.length-x.slice(m[0].length-m[1].length).length))}}
    return [...new Set(ids)]};
  const signal=name=>{for(const id of sigIds(name))if(find(naming.red,{s:id}))return id;return norm(name).replace(/\s+/g,'')};
  return {find,signal,sigIds}}
function routeConds(rt,R,naming,res){
  naming=naming||NAMING_DEFAULT;res=res||makeResolver(R,naming);
  const conds=[],one=(pats,vars)=>res.find(pats,vars);let _tr=null;const trkRelays=()=>_tr||(_tr=[...R].filter(x=>/\//.test(x)&&/(PR|AXT\d?)$/.test(x)));
  // a TOC cell may hold a name ("UMT2"), alternatives ("A_80T or B_80T"), a shared A/B name ("11A/B_ACPR") or the relay itself ("UP ACPR")
  const variants=x=>{const u=norm(x).replace(/\/\/+/g,'/'),out=[u.replace(/\s+/g,''),u.replace(/\s+/g,'_'),u.replace(/\s+SET$/,'').replace(/[\s-]+/g,'_'),u.replace(/T[\s\/]+(A?AXT)/,'$1').replace(/\s+/g,'')];const m=u.replace(/\s+/g,'').match(/^(.*?)([A-Z0-9])\/([A-Z0-9])(_.*|)$/);if(m)out.push(m[1]+m[2]+m[4],m[1]+m[3]+m[4]);return [...new Set(out)]};
  const alt=(pats,key,name)=>{const names=String(name).replace(/[()]/g,'').split(/\s+or\s+/i).filter(x=>x.trim());
    const els=[];for(const nm of names)for(const v of variants(nm)){const hit=one(pats,{[key]:v})||(R.has(v)?v:null);if(hit&&!els.includes(hit))els.push(hit)}
    // last resort for tracks: a relay whose "/"-separated parts contain every part of the TOC name, e.g. 06T -> 06T/06AT/06AXTPR
    if(!els.length&&key==='t'){for(const nm of names){const parts=norm(nm).replace(/\s+/g,'').split('/').filter(Boolean);if(!parts.length)continue;
      const hit=trkRelays().find(r=>{const comp=r.replace(/^.*_(?=[^_]*\/)/,'').replace(/T?PR$/,'').split('/');return parts.every(p=>comp.includes(p)||comp.includes(p.replace(/T$/,'')))});if(hit)els.push(hit)}}
    // the relay name expected from the naming rule, shown when it is not in the log
    const pat=String(pats).split('|').map(x=>x.trim()).find(x=>x&&!x.includes('*'))||String(pats).split('|')[0].trim(),want=pat.split('{'+key+'}').join(variants(names[0]||'')[0]||'');
    return {el:els[0]||null,alts:els,want}};
  for(const p of rt.pn)conds.push({kind:'point',...alt(naming.pointN,'p',p),need:'PICKUP',text:`Point ${p} normal`});
  for(const p of rt.pr)conds.push({kind:'point',...alt(naming.pointR,'p',p),need:'PICKUP',text:`Point ${p} reverse`});
  for(const t of [...rt.tracks,...rt.overlap.map(x=>x+'\u0000')]){
    const ov=t.endsWith('\u0000'),s=t.replace('\u0000','');let m;
    if(m=s.match(/^LC\s*([\w-]+)\s*closed$/i))conds.push({kind:'lc',...alt(naming.lc,'lc',m[1]),need:'PICKUP',text:`LC ${m[1]} closed`});
    else if(m=s.match(/^(.+?)\s+occupied$/i))conds.push({kind:'track',...alt(naming.track,'t',m[1]),need:'DROP',text:`Track ${m[1]} occupied`});
    else conds.push({kind:'track',...alt(naming.track,'t',s),need:'PICKUP',text:`Track ${s} clear${ov?' (overlap)':''}`,ov})}
  for(const t of rt.tins||[])conds.push({kind:'tin',tin:t,el:null,alts:[],need:'PICKUP',text:`TIN ${t} free`,want:`TIN ${t}`});
  for(const t of rt.tinOv||[])conds.push({kind:'tin',tin:t,el:null,alts:[],need:'PICKUP',text:`TIN ${t} free (overlap)`,want:`TIN ${t}`,ov:true});
  // a combined relay can't be both "clear" and "occupied" for one route: keep the occupied check, skip the clear one
  for(const c of conds)if(c.kind==='track'&&c.need==='PICKUP'&&c.el&&conds.some(d=>d.kind==='track'&&d.need==='DROP'&&d.el===c.el)){c.el=null;c.alts=[];c.text+=' (same relay as the occupied track)'}
  // calling-on signals (C3) share the main signal's route relay (S1_C1_S9_RSR)
  const entries=[res.signal(rt.entry)];if(/^C\d/.test(rt.entry)||/calling/i.test(rt.type))entries.push(res.signal(rt.entry.replace(/^C/,'S')));
  let rsr=null;for(const en of entries){for(const ex of res.sigIds(rt.exit)){rsr=one(naming.route,{entry:en,exit:ex});if(rsr)break}if(rsr)break}
  if(rsr)conds.push({kind:'route',el:rsr,alts:[rsr],need:'PICKUP',text:`Route relay ${rsr} up`});
  if(entries.length>1){const main=rt.entry.replace(/^C/,'S'),r=one(naming.red,{s:entries[1]});conds.push({kind:'signal',el:r,alts:r?[r]:[],need:'PICKUP',text:`Main signal ${main} at red`,want:String(naming.red).split('|')[0].trim().split('{s}').join(entries[1])})}
  return conds}
const ASPECT_RELAYS=[['DECPR_INT','Green'],['HHECPR_INT','Double yellow'],['HECPR_INT','Yellow'],['UECPR_INT','Route indicator']];
function verifyKavach(routes,events,opt){
  const naming={...NAMING_DEFAULT,...(opt.naming||{})};
  const ST=s=>/^(PICK ?UP|PICKED ?UP|UP|ON|1|HIGH|ENERGI[SZ]ED)$/.test(s)?'PICKUP':/^(DROP|DROPPED|DOWN|OFF|0|LOW|DE-?ENERGI[SZ]ED)$/.test(s)?'DROP':s;
  events=events.map(e=>({...e,st:ST(e.st)}));
  // several days in one run: times carry their date
  const multiDay=events.length>1&&String(events[0].time).slice(0,10)!==String(events.at(-1).time).slice(0,10),hms=t=>multiDay?String(t):String(t).slice(-8);
  const R=new Set(events.map(e=>e.el)),first=new Map();
  for(const e of events)if(!first.has(e.el))first.set(e.el,e.img?'IMG:'+e.st:e.st);
  const state=new Map();for(const [el,st] of first)state.set(el,st.startsWith('IMG:')?st.slice(4):st==='PICKUP'?'DROP':st==='DROP'?'PICKUP':undefined);
  const add=(m,k,v)=>{if(!m.has(k))m.set(k,[]);m.get(k).push(v)};
  const byClr=new Map(),byEntryTrk=new Map(),byTrk=new Map(),missing=new Map(),noSignal=[];const manual=opt.manual||{},manualUsed=new Map(),statics=new Map(),real=new Set(events.filter(e=>!e.img).map(e=>e.el));
  const res=makeResolver(R,naming);
  routes.forEach((L,li)=>{
    L.conds=routeConds(L,R,naming,res);L.sig=res.signal(L.entry);
    Object.assign(L,{sets:0,setsUnv:0,clears:0,moves:0,movesUnv:0,partial:0,viol:0,pending:null,active:null,redAt:null});
    L.callon=/^C\d/.test(L.entry)||/calling/i.test(L.type);
    // relays the user typed in by hand for conditions the naming rules could not resolve
    L.conds=L.conds.filter(c=>{const m=manual[c.text];if(!m||!m.need)return true;add(manualUsed,c.text,`${L.entry}→${L.exit}`);
      if(m.need==='IGNORE')return false;if(m.relay&&R.has(m.relay)){c.el=m.relay;c.alts=[m.relay];c.need=m.need;c.manual=true}else c.manualBad=true;return true});
    // a relay seen only in true-value (image) rows never operated in this log: its fixed state can't be trusted as a condition, so it is skipped and listed
    for(const c of L.conds)if(c.el&&!c.manual&&!c.alts.some(a=>real.has(a))){c.staticRel=c.el;c.el=null;add(statics,c.text,`${L.entry}→${L.exit}`)}
    for(const c of L.conds)if(!c.el&&!c.staticRel)add(missing,c.text,`${L.entry}→${L.exit}`);
    // a TIN has no relay of its own: it counts only once you give its track relay; unmapped TINs are listed, not checked, so they don't mark routes unverified
    L.tinOpen=L.conds.filter(c=>c.kind==='tin'&&!c.el).map(c=>c.tin);L.conds=L.conds.filter(c=>c.kind!=='tin'||(c.el&&!L.conds.some((d,j)=>d!==c&&d.el===c.el&&d.need===c.need&&(d.kind!=='tin'||j<L.conds.indexOf(c)))));
    if(L.inferred){L.conds=L.conds.filter(c=>c.kind!=='route');if(!L.tracks.length)L.conds.push({kind:'track',el:null,alts:[],need:'PICKUP',text:'Route tracks (not known without TOC)',want:'route tracks unknown'})}
    L.skipped=L.conds.filter(c=>!c.el);
    // main signals clear when their red relay drops; calling-on signals have no red, they clear when their lamp relay picks up
    L.clr=res.find(L.callon?naming.callon:naming.red,{s:L.sig});L.offSt=L.callon?'PICKUP':'DROP';
    if(L.clr)add(byClr,L.clr,li);else noSignal.push(L);
    L.trk=L.conds.filter(c=>c.kind==='track'&&c.need==='PICKUP'&&!c.ov&&c.el&&/PR$|AXT/.test(c.el)).map(c=>c.el)});
  // a calling-on route runs over its main route's tracks
  routes.forEach(L=>{if(L.callon&&!L.trk.length){const m=routes.find(x=>!x.callon&&x.exit===L.exit&&x.entry===L.entry.replace(/^C/,'S'));if(m)L.trk=m.trk.slice()}});
  routes.forEach((L,li)=>{if(L.trk[0])add(byEntryTrk,L.trk[0],li);for(const t of L.trk)add(byTrk,t,li)});
  const byRsr=new Map();routes.forEach((L,li)=>{L.timeline=[];L.rsr=(L.conds.find(c=>c.kind==='route')||{}).el||(L.inferred&&R.has(L.line)?L.line:undefined);if(L.rsr)add(byRsr,L.rsr,li)});
  const lastChg=new Map();
  // approach (berth) tracks of a signal = last track of the routes that end at it; used to tell a train's direction on one-track routes
  const sigKey=n=>norm(String(n).replace(/\(.*?\)/g,'')).replace(/\s+/g,'');
  const berth=new Map();routes.forEach(L=>{if(L.trk.length)add(berth,sigKey(L.exit),L.trk.at(-1))});
  const lastUp=new Map();
  const off=L=>!!L.clr&&state.get(L.clr)===L.offSt;
  const unmet=L=>L.conds.filter(c=>c.el&&!c.alts.some(a=>state.get(a)===c.need)).map(c=>({c,was:state.get(c.el)??null}));
  // every condition with its value at that moment (true values), for the problem rows
  // the signal itself comes first; the route relay (…RSR) is only a result, so it is shown apart and never counted as a cause
  const snap=L=>[...(L.clr?[{t:'signal',el:L.clr,need:L.offSt,st:state.get(L.clr)??null,ok:state.get(L.clr)===L.offSt,sig:true}]:[]),...L.conds.filter(c=>c.el).map(c=>{const hit=c.alts.find(a=>state.get(a)===c.need);return {t:c.text,el:hit||c.el,need:c.need,st:state.get(hit||c.el)??null,ok:!!hit,result:c.kind==='route',tin:c.tin}})];
  const skippedTxt=L=>L.skipped.map(c=>({c,was:c.staticRel?'only in true values (never operated)':'not in log'}));
  const aspect=E=>ASPECT_RELAYS.filter(([s])=>state.get(E+s)==='PICKUP').map(x=>x[1]).join(' + ');
  const viol=[],flick=[],queue=[],massN=new Map(),settle=opt.settle*1000,pendMax=opt.pendMin*60000,actMax=opt.actMin*60000;
  const rsrUp=L=>L.conds.some(c=>c.kind==='route'&&state.get(c.el)==='PICKUP')?1:0;
  const doClear=q=>{
    const ev=q.cands.map(li=>({li,u:unmet(routes[li])}));
    ev.sort((a,b)=>a.u.length-b.u.length||rsrUp(routes[b.li])-rsrUp(routes[a.li]));
    const best=ev[0],L=routes[best.li];L.clears++;L.pending=q.e.key;q.li=best.li;
    const how=L.callon?`${L.clr} PickUp (calling-on off)`:`${L.clr} Drop (signal off)${aspect(L.sig)?', showing '+aspect(L.sig):''}`;
    if(!best.u.length){L.timeline.push({key:q.e.key,time:q.e.time,ev:'Logic set',info:`${L.clr} ${L.callon?'PickUp':'Drop'}: every input correct`});L.sets++;(L.setLog||(L.setLog=[])).push(q.e.key);if(L.skipped.length)L.setsUnv++;return}
    L.timeline.push({key:q.e.key,time:q.e.time,ev:'Signal off, logic NOT set',info:best.u.filter(u=>u.c.kind!=='route').map(u=>`${u.c.el} ${u.was==='DROP'?'Drop':u.was==='PICKUP'?'PickUp':u.was}`).join(', ')||'route relay down'});
    L.viol++;viol.push({type:'Signal cleared',time:q.e.time,key:q.e.key,row:q.e.row,signal:L.entry,logic:`${L.entry} → ${L.exit}`,sno:L.sno,how,others:q.cands.length-1,vals:snap(L),unmet:[...best.u,...skippedTxt(L)],note:massN.get(q.e.key)>=4?`${massN.get(q.e.key)} signals went off in the same second: possibly a power, lamp or logger event rather than real route setting`:''})};
  const trkN=new Map();for(const e of events){if(e.img)continue;if(byClr.has(e.el)&&byClr.get(e.el).some(li=>routes[li].offSt===e.st))massN.set(e.key,(massN.get(e.key)||0)+1);if(e.st==='DROP'&&byEntryTrk.has(e.el))trkN.set(e.key,(trkN.get(e.key)||0)+1)}
  const trackers=[];
  const finish=(tr,c,end)=>{trackers.splice(trackers.indexOf(tr),1);const L=routes[c.li],path=L.trk.join(' → '),e=tr.e;
    const base={time:e.time,key:e.key,row:e.row,signal:L.entry,logic:`${L.entry} → ${L.exit}`,sno:L.sno,others:tr.cands.length-1,how:L.trk.length>1&&end?`Train ran ${path}, ${hms(e.time)} to ${hms(end.time)}`:`${e.el} Drop (train entered route)`};
    if(!end){L.partial++;flick.push({...base,type:'Incomplete movement',how:`${e.el} Drop but the train did not reach ${L.trk.at(-1)}`,others:0,unmet:[],note:'Train stopped short of the exit signal.'});return}
    L.moves++;
    if(!L.clr){L.movesUnv++;flick.push({...base,type:'Not verified',unmet:[{c:{text:`${L.callon?'Calling-on':'Signal'} ${L.entry} relay`},was:'not in log'},...skippedTxt(L)],note:'Signal has no relay in the log.'});return}
    if(!c.ok&&c.dir==='unknown'){L.movesUnv++;flick.push({...base,type:'Not verified',vals:c.vals,unmet:[{c:{text:`Signal ${L.entry} cleared for this route`,el:L.clr,need:L.offSt,sig:true},was:'not cleared'},...c.u,...skippedTxt(L)],note:'One-track route, train direction unknown.'});return}
    if(c.ok){if(L.skipped.length){L.movesUnv++;flick.push({...base,type:'Not fully verified',unmet:skippedTxt(L),note:'Route was set; these conditions are not in the log.'})}return}
    L.viol++;L.timeline.push({key:e.key,time:e.time,ev:'Train moved, logic NOT set',info:base.how});
    viol.push({...base,type:'Movement',vals:c.vals,unmet:[{c:{text:`${L.callon?'Calling-on':'Signal'} ${L.entry} cleared for this route`,el:L.clr,need:L.offSt,sig:true},was:'not cleared'},...c.u,...skippedTxt(L)],
      note:(c.alsoNV&&c.alsoNV.length?`It may instead have been a move on ${c.alsoNV.join(', ')}, whose signal is not in the log. `:'')+(e.key-events[0].key<300000?'Within the first 5 minutes of the log, so earlier signal clearing may not be in the file.':(trkN.get(e.key)>=2?`${trkN.get(e.key)} routes' first tracks dropped in the same second: check for a power or logger event.`:''))})};
  // a track further along the route moves the train on (a skipped track is tolerated); reaching the last track before the exit signal completes it
  // when several routes fit: a route that was set wins, then the closest route whose signal is in the log; a route whose signal is not in the log is only mentioned
  const advance=(tr,e)=>{for(const c of tr.cands){const t=routes[c.li].trk,k=t.indexOf(e.el,c.idx);if(e!==tr.e&&k>=c.idx)c.idx=k+1}
    const done=tr.cands.filter(c=>c.idx>=routes[c.li].trk.length).sort((a,b)=>b.ok-a.ok||(routes[b.li].clr?1:0)-(routes[a.li].clr?1:0)||a.u.length-b.u.length);if(done.length){done[0].alsoNV=done.slice(1).filter(c=>!routes[c.li].clr).map(c=>`${routes[c.li].entry} → ${routes[c.li].exit}`);finish(tr,done[0],e)}};
  const imgFix=new Map(); // relay -> {at, prevReal}: state that was only learned from a true-value (image) row
  for(let i=0;i<events.length;i++){const e=events[i];
    if(e.img){if(state.get(e.el)!==e.st){imgFix.set(e.el,{at:e.key,from:lastChg.get(e.el)});state.set(e.el,e.st)}continue}
    for(const tr of trackers.slice())if(e.key-tr.e.key>actMax||tr.cands.every(c=>routes[c.li].trk.every(t=>state.get(t)==='PICKUP'))&&e.key>tr.e.key)finish(tr,tr.cands[0],null);
    while(queue.length&&!(e.key<=queue[0].e.key+settle))doClear(queue.shift());
    const prev=state.get(e.el);
    if(byClr.has(e.el)){const c=byClr.get(e.el).filter(li=>routes[li].offSt===e.st);if(c.length)queue.push({e,cands:c})} // a repeated change means the logger missed one, so still count it
    if(e.st==='DROP'&&byTrk.has(e.el)&&prev!=='DROP')for(const tr of trackers.slice())advance(tr,e);
    if(e.st==='DROP'&&byEntryTrk.has(e.el)){
        const inUse=(byTrk.get(e.el)||[]).some(li=>routes[li].active!=null);
        // a train already inside the route's other tracks is coming from the far end, not entering here
        const cands=byEntryTrk.get(e.el).filter(li=>routes[li].trk.slice(1).every(t=>state.get(t)!=='DROP'||events.slice(Math.max(0,i-60),i).some(x=>x.key===e.key&&x.el===t)));
        if(!inUse&&cands.length){
          for(const li of cands){const L=routes[li];if(L.pending!=null&&!off(L)&&L.redAt!=null&&e.key-L.redAt>pendMax)L.pending=null}
          const same=cands.flatMap(li=>routes[li].trk.slice(1).filter(t=>events.slice(Math.max(0,i-60),i+60).some(x=>x!==e&&x.key===e.key&&x.el===t&&x.st==="DROP")));
          if(same.length){const L=routes[cands[0]];flick.push({type:'Track failure?',time:e.time,key:e.key,row:e.row,signal:L.entry,logic:`${L.entry} → ${L.exit}`,sno:L.sno,how:`${e.el} Drop together with ${[...new Set(same)].join(', ')}`,others:0,unmet:[],note:'Several tracks dropped in the same second.'})}
          else{ // start following the train from the entry signal towards the exit signal
            const tr={e,i,cands:cands.map(li=>{const L=routes[li],o=off(L),ok=!!L.clr&&(L.pending!=null||o);
              let dir='seq';if(L.trk.length===1){const b=(berth.get(sigKey(L.entry))||[]).filter(t=>t!==e.el);dir=!b.length?'unknown':b.some(t=>state.get(t)==='DROP'||(lastUp.get(t)!=null&&e.key-lastUp.get(t)<=120000))?'ok':'wrong'}
              return {li,ok,off:o,dir,idx:1,vals:snap(L),u:ok||!L.clr?[]:unmet(L).filter(x=>x.c.el!==e.el)}})};
            tr.cands=tr.cands.filter(c=>c.dir!=='wrong'); // approach track of the entry signal was clear: the train came from the other end
            if(!tr.cands.length)continue;
            if(tr.cands.some(c=>c.ok))tr.cands=tr.cands.filter(c=>c.ok); // a route that was set explains the train
            for(const c of tr.cands){const L=routes[c.li];if(c.ok&&!c.off)L.pending=null;L.active=e.key}
            trackers.push(tr);advance(tr,e)}}}
    if(byClr.has(e.el))for(const li of byClr.get(e.el)){const L=routes[li];if(e.st!==L.offSt)L.redAt=e.key}
    if(prev!==e.st&&byRsr.has(e.el))for(const li of byRsr.get(e.el)){const L=routes[li];
      if(e.st==='PICKUP'){L.rsrUpAt=e.key;L.timeline.push({key:e.key,time:e.time,ev:'Route relay up',info:e.el})}
      else{const bad=L.conds.filter(c=>c.el&&c.kind!=='route'&&!c.alts.some(a=>state.get(a)===c.need));
        const recent=bad.map(c=>({c,k:Math.max(...c.alts.map(a=>lastChg.get(a)??-Infinity))})).sort((a,b)=>b.k-a.k);
        const byTrain=bad.length&&bad.every(c=>c.kind==='track')&&(L.active!=null||bad.some(c=>L.trk.includes(c.el)));
        const sigRed=L.clr&&state.get(L.clr)!==L.offSt;
        const info=bad.length?recent.map(x=>`${x.c.el} ${x.c.need==='PICKUP'?'Drop':'PickUp'}${imgFix.has(x.c.el)&&imgFix.get(x.c.el).at>(isFinite(x.k)?x.k:-Infinity)?' (only seen in true value at '+hms(fmtTime(imgFix.get(x.c.el).at))+', real change not logged)':isFinite(x.k)?' at '+hms(fmtTime(x.k)):''}`).join('; ')+(byTrain?' — train occupied the route, normal release':''):`no input failed${sigRed?'; signal was already back at red':''} — route released normally (train passed or route cancelled)`;
        const already=bad.length&&L.rsrUpAt!=null&&recent.every(x=>x.k<L.rsrUpAt);
        (L.downLog||(L.downLog=[])).push(e.key);L.timeline.push({key:e.key,time:e.time,ev:byTrain||!bad.length?'Route relay down (normal)':already?'Route relay down: input was already wrong when the route was set':'Route relay down: INPUT FAILED',info})}}
    if(prev!==e.st)lastChg.set(e.el,e.key);
    if(prev!==e.st){
      state.set(e.el,e.st);if(e.st==='PICKUP')lastUp.set(e.el,e.key);
      if(e.st==='PICKUP'&&byTrk.has(e.el))for(const li of byTrk.get(e.el)){const L=routes[li];if(L.active!=null&&L.trk.every(t=>state.get(t)==='PICKUP'))L.active=null}}
    for(const li of byTrk.get(e.el)||[]){const L=routes[li];if(L.active!=null&&e.key-L.active>actMax)L.active=null}}
  while(queue.length)doClear(queue.shift());
  for(const tr of trackers.slice())finish(tr,tr.cands[0],null);
  // ---- why: for each failing input relay, when it went wrong and when it came back; a repeated state in the log means a change was not logged
  const hist=new Map(),himg=new Map();for(const e of events){const m=e.img?himg:hist;if(!m.has(e.el))m.set(e.el,[]);m.get(e.el).push(e)}
  const fmt=k=>hms(fmtTime(k)),dur=ms=>ms<60000?Math.round(ms/1000)+' s':ms<3600000?Math.round(ms/60000)+' min':(ms/3600000).toFixed(1)+' h';
  const gaps=[];
  for(const v of viol){const L=routes.find(x=>`${x.entry} → ${x.exit}`===v.logic&&x.sno===v.sno);if(!L)continue;
    const prevSet=(L.setLog||[]).filter(k=>k<v.key).pop(),nextSet=(L.setLog||[]).find(k=>k>v.key);
    v.lastSet=prevSet!=null?fmtTime(prevSet):null;v.setAgain=nextSet!=null?fmtTime(nextSet):null;
    let gap=0,inputs=0;
    for(const u of v.unmet){const c=u.c;if(!c.el||u.was==='not in log'||u.was==='not cleared')continue;
      if(c.kind==='route'){u.secondary=true;continue}
      inputs++;const h=hist.get(c.el)||[];let since=null,back=null,rep=null;
      for(const x of h){if(x.key<=v.key){since=x.st!==c.need?(since??x.key):null;continue}if(x.st===c.need)back=x.key;else rep=x.key;break}
      // true-value (image) rows repeat the last known state; they tell the state, but the reason uses the real change time
      let imgAt=null;{const lastReal=h.filter(x=>x.key<=v.key).pop();if(since==null){const im=(himg.get(c.el)||[]).find(x=>x.key<=v.key&&x.st!==c.need&&(!lastReal||x.key>lastReal.key));if(im)imgAt=im.key}}
      if(since==null&&imgAt==null){const lastReal=h.filter(x=>x.key<=v.key).pop();if(!lastReal){const im=(himg.get(c.el)||[]).find(x=>x.key<=v.key);if(im)imgAt=im.key}}
      u.imgAt=imgAt!=null?fmt(imgAt):null;
      const repeat=rep!=null;u.since=since!=null?fmt(since):null;u.sinceK=since;u.back=back!=null?fmt(back):null;u.repeat=repeat;
      u.timing=`${since!=null?'wrong since '+fmt(since):imgAt!=null?`true value at ${fmt(imgAt)} shows it wrong; the real change time is not in the log`:'wrong since before the log starts'}, `+(back!=null?`back at ${fmt(back)} (${dur(back-v.key)} later)`:repeat?`its next log entry at ${fmt(rep)} repeats the same state, so a change was probably not logged`:'not back before the log ends');
      if(repeat)gap++}
    // the route relay only drops because an input failed: list inputs first, route relay last
    v.unmet.sort((a,b)=>(a.secondary?1:0)-(b.secondary?1:0));
    // when the logic stopped being set: the route relay drop after the last set, else the first input that went wrong
    const down=(L.downLog||[]).filter(k=>k<=v.key&&(prevSet==null||k>=prevSet)).pop(),wrong=v.unmet.filter(u=>!u.secondary&&u.sinceK!=null).map(u=>u.sinceK);
    const ns=down??(wrong.length?Math.min(...wrong):null);v.notSet=ns!=null?fmtTime(ns):null;
    if(inputs&&gap===inputs){v.type='Relay log gap';for(const t of L.timeline)if(t.key===v.key&&/NOT set/.test(t.ev)){t.ev=t.ev.replace('logic NOT set','relay log gap (not a fault)');t.info+=' — a change of this relay is missing from the log'}v.note=(v.note?v.note+' ':'')+'A relay change is missing from the log.';L.viol--;gaps.push(v)}}
  for(const g of gaps){viol.splice(viol.indexOf(g),1);flick.push(g)}
  // other rows: use the route relay (…RSR) to tell whether the route was set at the time
  // when each wrong relay last changed to the wrong state, and when it came back: for every row and its true values
  {const tim=(el,need,key)=>{const h=hist.get(el)||[];let since=null,back=null;for(const x of h){if(x.key<=key){since=x.st!==need?(since??x.key):null;continue}if(x.st===need){back=x.key;break}}return {since:since!=null?fmt(since):null,back:back!=null?fmt(back):null}};
    for(const v of [...viol,...flick]){for(const u of v.unmet||[]){const c=u.c;if(!c.el||u.since!==undefined||u.was==='not in log'||String(u.was||'').startsWith('only'))continue;const t=tim(c.el,c.need,v.key);u.since=t.since;u.back=t.back}
      for(const x of v.vals||[])if(!x.ok){const t=tim(x.el,x.need,v.key);x.since=t.since;x.back=t.back}}}
  for(const v of flick){if(v.lastSet!==undefined||v.type==='Track failure?')continue;const L=routes.find(x=>`${x.entry} → ${x.exit}`===v.logic&&x.sno===v.sno);const rsr=L&&L.conds.find(c=>c.kind==='route')?.el;if(!rsr)continue;
    const h=hist.get(rsr)||[];let lastUp=null,lastDn=null,next=null;for(const x of h){if(x.key<=v.key){if(x.st==='PICKUP')lastUp=x.key;else lastDn=x.key;continue}if(x.st==='PICKUP'){next=x.key;break}}
    const up=lastUp!=null&&(lastDn==null||lastUp>lastDn);v.rsr=rsr;if(up)v.rsrUp=fmtTime(lastUp);else{v.rsrDn=lastDn!=null?fmtTime(lastDn):null;v.rsrNext=next!=null?fmtTime(next):null}}
  for(const v of flick)for(const u of v.unmet||[])if(u.c.kind==='route')u.secondary=true;
  // ---- relays the TOC expects that did not operate in this log: signal aspects, points, tracks, LC gates
  const ops=new Map();{const lastSt=new Map();for(const e of events){if(e.img)continue;const o=ops.get(e.el)||{n:0,up:0,dn:0};if(lastSt.get(e.el)!==e.st)o.n++;if(e.st==='PICKUP')o.up++;else if(e.st==='DROP')o.dn++;lastSt.set(e.el,e.st);ops.set(e.el,o)}}
  const idle=[],seen=new Set(),push=(group,item,relay,why)=>{const k=group+'|'+item+'|'+relay;if(seen.has(k))return;seen.add(k);idle.push({group,item,relay,why})};
  const ASP=[[/double\s*yellow/i,'HHECR','Double yellow'],[/green/i,'DECR','Green'],[/yellow/i,'HECR','Yellow'],[/pos|route\s*ind|junction/i,'UECR','Route indicator']];
  const sigAsp=new Map();for(const L of routes){const sg=L.sig;if(!sigAsp.has(sg))sigAsp.set(sg,{name:L.entry,set:new Set()});for(const a of L.aspects||[]){const t=String(a[0]||'');for(const [re,suf,lab] of ASP)if(re.test(t)){sigAsp.get(sg).set.add(suf+'|'+lab);if(suf==='HHECR'||suf==='HECR')break}}}
  for(const [sg,{name,set}] of sigAsp){if(/^C\d/.test(name))continue;const red=res.find(naming.red,{s:sg});
    if(!red&&!/^C\d/.test(name))push('Signal aspects',name,sg+'RECR','signal not in the log');
    else if(red&&!(ops.get(red)?.dn))push('Signal aspects',`${name} (off / cleared)`,red,'red relay never dropped: signal never cleared');
    for(const x of set){const [suf,lab]=x.split('|'),rel=sg+suf,o=ops.get(rel);if(!o)push('Signal aspects',`${name} ${lab}`,rel,'not in the log: aspect never shown');else if(!o.up)push('Signal aspects',`${name} ${lab}`,rel,'never picked up: aspect never shown')}}
  const pts=new Set();for(const L of routes)for(const p of [...L.pn,...L.pr])pts.add(p);
  for(const p of pts){const n=res.find(naming.pointN,{p:norm(p).replace(/\s+/g,'')}),r=res.find(naming.pointR,{p:norm(p).replace(/\s+/g,'')}),on=n&&ops.get(n),or=r&&ops.get(r);
    if(!n&&!r)push('Points',`Point ${p}`,naming.pointN.split('|')[0].trim().replace('{p}',p),'not in the log: point never operated');
    else if(!((on&&on.dn&&on.up)||(or&&or.up&&or.dn)||(on&&on.dn)||(or&&or.up)))push('Points',`Point ${p}`,n||r,'never moved to reverse');
    else if(!((on&&on.up)||(or&&or.dn)))push('Points',`Point ${p}`,n||r,'never moved to normal')}
  for(const L of routes)for(const c of L.conds){if(!c.el)continue;const o=ops.get(c.el);
    if(c.kind==='track'&&!(o&&o.dn))push('Track circuits',c.text.replace(/ (clear|occupied)( \(overlap\))?$/,''),c.el,'never dropped: track never occupied');
    if(c.kind==='lc'&&!(o&&o.dn&&o.up))push('LC gates',c.text.replace(/ closed$/,''),c.el,o&&o.up?'never opened':'never closed')}
  for(const L of routes)for(const c of L.conds)if(c.staticRel)push(c.kind==='point'?'Points':c.kind==='lc'?'LC gates':c.kind==='route'?'Route relays':c.kind==='signal'?'Signal aspects':'Track circuits',c.staticRel,c.staticRel,'only in true values, never operated');
  // ---- signal blank: every lamp (aspect) relay of a signal dropped at once for more than a few seconds
  const blanks=[],BLK=(opt.blankSec||5)*1000;{const SUF=['RECR','HECR','HHECR','DECR'],sigs=new Map();
    if(opt.inferred){for(const x of real){const m=x.match(/^([A-Z]+\d+[A-Z]?)RECR$/);if(!m||/^C\d/.test(m[1])||sigs.has(m[1]))continue;const rel=[x,...['HECR','HHECR','DECR'].map(y=>m[1]+y).filter(y=>real.has(y))];if(rel.length>1)sigs.set(m[1],{name:m[1],rel})}}
    else for(const [sg,{name,set}] of sigAsp){if(/^C\d/.test(name))continue;const need=[sg+'RECR',...[...set].map(x=>x.split('|')[0]).filter(x=>x!=='UECR').map(x=>sg+x)];if(need.length<2||!need.every(x=>real.has(x)))continue;sigs.set(sg,{name,rel:need})} // only signals whose every TOC aspect relay is in the log can be judged blank
    const of=new Map();for(const [sg,o] of sigs)for(const x of o.rel)of.set(x,sg);
    const st=new Map();for(const x of of.keys())st.set(x,first.get(x)&&first.get(x).startsWith('IMG:')?first.get(x).slice(4):first.get(x)==='PICKUP'?'DROP':'PICKUP');
    const open=new Map(),down=sg=>sigs.get(sg).rel.every(x=>st.get(x)==='DROP');
    for(const e of events){const sg=of.get(e.el);if(!sg)continue;st.set(e.el,e.st);if(e.img)continue;
      if(down(sg)){if(!open.has(sg))open.set(sg,e)}else if(open.has(sg)){const a=open.get(sg);open.delete(sg);if(e.key-a.key>BLK)blanks.push({signal:sigs.get(sg).name,sig:sg,from:a.time,to:e.time,ms:e.key-a.key,row:a.row,key:a.key,rel:sigs.get(sg).rel,ended:e.el+' '+(e.st==='PICKUP'?'PickUp':'Drop')})}}
    const endE=events.at(-1);for(const [sg,a] of open)if(endE&&endE.key-a.key>BLK)blanks.push({signal:sigs.get(sg).name,sig:sg,from:a.time,to:null,ms:endE.key-a.key,row:a.row,key:a.key,rel:sigs.get(sg).rel,ended:'still blank at log end'});
    // point blank: both detection relays (NWKR and RWKR) dropped for longer than a normal throw
    const PBK=(opt.pointBlankSec||30)*1000,pts=new Map();if(opt.inferred)for(const x of real){const m=x.match(/^(.+)NWKR$/);if(m&&real.has(m[1]+'RWKR'))pts.set(m[1],[x,m[1]+'RWKR'])}for(const L of routes)for(const c of L.conds)if(c.kind==='point'&&c.el){const base=c.el.replace(/[NR]WKR$/,'');if(!pts.has(base)){const n=base+'NWKR',r=base+'RWKR';if(real.has(n)&&real.has(r))pts.set(base,[n,r])}}
    const pOf=new Map();for(const [bs,rl] of pts)for(const x of rl)pOf.set(x,bs);const ps=new Map();for(const x of pOf.keys())ps.set(x,first.get(x)&&first.get(x).startsWith('IMG:')?first.get(x).slice(4):first.get(x)==='PICKUP'?'DROP':'PICKUP');
    const pOpen=new Map();for(const e of events){const bs=pOf.get(e.el);if(!bs)continue;ps.set(e.el,e.st);if(e.img)continue;const both=pts.get(bs).every(x=>ps.get(x)==='DROP');
      if(both){if(!pOpen.has(bs))pOpen.set(bs,e)}else if(pOpen.has(bs)){const a=pOpen.get(bs);pOpen.delete(bs);if(e.key-a.key>PBK)blanks.push({kind:'point',signal:pts.get(bs).join(' / '),sig:bs,from:a.time,to:e.time,ms:e.key-a.key,row:a.row,key:a.key,rel:pts.get(bs),ended:e.el+' PickUp'})}}
    for(const [bs,a] of pOpen)if(endE&&endE.key-a.key>PBK)blanks.push({kind:'point',signal:pts.get(bs).join(' / '),sig:bs,from:a.time,to:null,ms:endE.key-a.key,row:a.row,key:a.key,rel:pts.get(bs),ended:'still no detection at log end'});
    blanks.sort((a,b)=>a.key-b.key);const same=new Map();for(const b of blanks)if(b.kind!=='point')same.set(b.key,(same.get(b.key)||0)+1);for(const b of blanks)b.together=b.kind==='point'?1:same.get(b.key);for(const b of blanks)if(!b.kind)b.kind='signal'}
  // ---- why each route was not set, as shares of its faults (relay names)
  for(const L of routes){const c=new Map();let n=0;for(const v of viol){if(v.logic!==`${L.entry} → ${L.exit}`||v.sno!==L.sno)continue;n++;const seen=new Set();
      for(const u of v.unmet){if(u.secondary||!u.c.el||u.was==='not in log')continue;const k=u.c.el;if(seen.has(k))continue;seen.add(k);c.set(k,(c.get(k)||0)+1)}}
    const tot=[...c.values()].reduce((a,b)=>a+b,0);L.why=tot?[...c].sort((a,b)=>b[1]-a[1]).map(([k,x])=>({el:k,n:x,pct:Math.round(x/tot*100)})):[];L.faults=n}
  // TIN suggestions: track relays that drop while the routes needing that TIN are set (route relay up), and rarely on other routes
  const tinSug=new Map();{const want=new Set(routes.flatMap(L=>[...(L.tinOpen||[]),...L.conds.filter(c=>c.kind==='tin').map(c=>c.tin)]));
    if(want.size){const isT=x=>/T[\/A-Z0-9]*PR$/.test(x)&&!/RSR|WKR|ECR/.test(x),win=new Map(),open=new Map();
      // only tracks that were clear when the route set and then dropped under the train: the berth track behind the signal is already occupied, so it is not counted
      const ts=new Map();for(const e of events){if(isT(e.el)){const was=ts.get(e.el);ts.set(e.el,e.st);if(e.img||e.st!=='DROP'||was!=='PICKUP')continue;for(const w of open.values())if(!w.busy.has(e.el))w.add(e.el);continue}if(e.img)continue;
        if(byRsr.has(e.el)){if(e.st==='PICKUP'&&!open.has(e.el)){const w=new Set();w.busy=new Set([...ts].filter(([,v])=>v==='DROP').map(([x])=>x));open.set(e.el,w)}else if(e.st==='DROP'&&open.has(e.el)){const w=open.get(e.el);open.delete(e.el);if(w.size)add(win,e.el,w)}}}
      const occ=new Map();for(const L of routes){const ws=L.rsr&&win.get(L.rsr);if(!ws||occ.has(L))continue;const n=new Map();for(const w of ws)for(const x of w)n.set(x,(n.get(x)||0)+1);occ.set(L,new Set([...n].filter(([,k])=>k>=ws.length/2).map(([x])=>x)))}
      const used=[...occ.keys()],has=(L,t)=>(L.tins||[]).includes(t);
      for(const t of want){const In=used.filter(L=>has(L,t)),Out=used.filter(L=>!has(L,t));if(!In.length)continue;const n=new Map();for(const L of In)for(const x of occ.get(L))n.set(x,(n.get(x)||0)+1);
        tinSug.set(`TIN ${t}`,[...n].map(([x,k])=>[x,k/In.length-(Out.length?Out.filter(L=>occ.get(L).has(x)).length/Out.length:0)]).filter(([,v])=>v>=0.5).sort((a,b)=>b[1]-a[1]).slice(0,3).map(([x,v])=>[x,Math.round(v*100),In.length]))}}}
  return {viol,flick,missing,manualUsed,statics,noSignal,idle,blanks,tinSug,relays:R.size,relayList:[...R]}}

/* ---------- no TOC: routes taken from the route relays (…RSR) in the log ----------
   entry and exit come from the relay name (S1_C1_S9_RSR: S1 to S9); the route's track circuits are the
   proving relays that a train dropped while the route relay was up, in the order the train dropped them */
function inferRoutes(events){
  const ST=s=>/^(PICK ?UP|PICKED ?UP|UP|ON|1)$/.test(s)?'PICKUP':/^(DROP|DROPPED|DOWN|OFF|0)$/.test(s)?'DROP':s;
  const isRsr=x=>/^[A-Z]+\d+[A-Z]?(_[A-Z0-9]+)*_RSR$/.test(x),isTrk=x=>/(T|AXT\d*)(\/[A-Z0-9]*)*PR$|TPR$/.test(x)&&!/(ECPR|WKR|LXPR|RSR|JSLR|NJPR|_INT)$/.test(x);
  const R=new Map();for(const e of events){if(e.img||!isRsr(e.el)||R.has(e.el))continue;const p=e.el.replace(/_RSR$/,'').split('_');if(p.length<2||/^A[IO]P\d/.test(p[0]))continue;R.set(e.el,{entry:p[0],exit:p[p.length-1],runs:[],open:null})}
  const trks=[...new Set(events.filter(e=>isTrk(e.el)).map(e=>e.el))];
  // tracks named after the entry signal (A370 -> A370T, A370AT) are its route tracks when the log has them
  const named=en=>{const n=en.replace(/Z$/,'');return trks.filter(t=>new RegExp('(^|_)'+n+'[A-C]?A?T[\\/A-Z0-9]*PR$').test(t)).sort()};
  const st=new Map(),byRed=new Map();for(const [rel,r] of R){const red=r.entry+'RECR';(byRed.get(red)||byRed.set(red,[]).get(red)).push(r)}
  for(const e of events){if(e.img)continue;const s2=ST(e.st);st.set(e.el,s2);const r=R.get(e.el);
    if(r){if(s2==='PICKUP')r.up=true;else if(s2==='DROP')r.up=false;continue}
    // signal off while its route relay is up: follow the next train (the route relay may drop as the train enters)
    if(byRed.has(e.el)&&s2==='DROP')for(const x of byRed.get(e.el))if(x.up){if(x.open&&x.open.seen.length)x.runs.push(x.open.seen);x.open={armed:e.key,seen:[]}}
    if(s2==='DROP'&&isTrk(e.el))for(const x of R.values()){const o=x.open;if(!o||o.seen.includes(e.el))continue;
      // one train: the first track after the signal went off, then each next track while the previous one is still occupied
      if(!o.seen.length){if(e.key-o.armed<10*60000)o.seen.push(e.el);else x.open=null;continue}
      if(st.get(o.seen[o.seen.length-1])==='DROP'&&e.key-o.armed<15*60000)o.seen.push(e.el);else{x.runs.push(o.seen);x.open=null}}}
  for(const x of R.values())if(x.open&&x.open.seen.length)x.runs.push(x.open.seen);
  // basic logic: route tracks = tracks named after the entry signal; overlap = first track named after the exit signal
  const out=[];let n=0;for(const [rel,r] of R){const byLen=a=>a.sort((x,y)=>x.length-y.length||x.localeCompare(y)),tracks=byLen(named(r.entry)),ov=byLen(named(r.exit)).filter(t=>new RegExp('(^|_)'+r.exit.replace(/Z$/,'')+'T[\\/A-Z0-9]*PR$').test(t)).slice(0,1);
    out.push({sno:String(++n),entry:r.entry,exit:r.exit,type:/^C\d/.test(r.entry)?'Calling-On Signal':'From route relay',line:rel,pn:[],pr:[],tracks,overlap:ov,aspects:[],row:0,inferred:true})}
  out.colsMissing=[];out.inferred=true;return out}
const GAS=typeof google!=='undefined'&&google.script&&google.script.run?true:false;
const $=s=>document.querySelector(s);
const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const S={logic:null,events:null};
const LABELS={logic:{id:'Logic ID',from:'From signal *',to:'To signal',trigger:'Movement trigger',cond:'Condition columns *'},events:{date:'Date (if separate)',time:'Time *',element:'Element / relay *',state:'State / status *'}};
async function readFile(file){
  const buf=await file.arrayBuffer(),b=new Uint8Array(buf,0,Math.min(8,buf.byteLength));
  if(b[0]===0x50&&b[1]===0x4B)return readXlsx(buf);
  if(b[0]===0xD0&&b[1]===0xCF)return readXls(buf);
  return [{name:'CSV',rows:parseCSV(new TextDecoder().decode(buf))}]}
function setTable(kind,name,sheets,parts){
  let si=Math.max(0,sheets.findIndex(s=>s.rows.length>1));
  const ct=kind==='logic'?findControlTable(sheets):null;if(ct)si=ct.si;
  S[kind]={name,sheets,si,map:null,parts};const ev=kind==='events'&&!(S.logic&&S.logic.sheets);S._norun=ev;pickSheet(kind,si);S._norun=false;if(ev){autoTocs();drawTocs();pickStation()}}
function pickSheet(kind,si){
  const T=S[kind];T.si=si;const rows=T.sheets[si].rows;T.headers=(rows[headerRow(rows)]||[]).map(String);
  T.map=autoMap(kind,T.headers);
  if(kind==='logic'){const ct=findControlTable([T.sheets[si]]);T.kavach=ct?{h:ct.h,routes:parseControlTable(rows,ct.h,T.sheets[si].cur)}:null}
  const sel=$('#s-'+kind);sel.classList.toggle('hidden',T.sheets.length<2);
  sel.innerHTML=T.sheets.map((s,i)=>`<option value="${i}"${i===si?' selected':''}>${esc(s.name)}</option>`).join('');
  $('#st-'+kind).innerHTML=T.kavach?`<b>${esc(T.name)}</b> · Kavach control table, ${T.kavach.routes.length} routes in sheet "${esc(T.sheets[si].name)}"${T.kavach.routes.colsMissing.length?`<span class="err" style="display:block">Columns not found in this TOC: ${T.kavach.routes.colsMissing.map(esc).join(', ')}. Those checks are skipped.</span>`:''}`:`<b>${esc(T.name)}</b> · ${rows.length-headerRow(rows)-1} rows`;
  document.body.classList.toggle('kv',!!S.logic?.kavach);
  renderMap(kind);if(!S._norun)run()}
function renderMap(kind){
  const T=S[kind],box=$('#map-'+kind);if(!T){box.innerHTML='';return}
  if(T.kavach){box.innerHTML=`<h3 style="margin-top:14px;font-size:18px">Logic sheet</h3><p class="note" style="margin:4px 0 0">Read as a Kavach control table: entry and exit signal, points normal and reverse, track circuits in route and overlap, LC gates and aspects.</p>`;return}
  const opts=v=>`<option value="">(none)</option>`+T.headers.map((h,i)=>`<option value="${i}"${v===i?' selected':''}>${esc(h||'Column '+(i+1))}</option>`).join('');
  box.innerHTML=`<h3 style="margin-top:14px;font-size:18px">${kind==='logic'?'Logic sheet':'Event data'}</h3><div class="map">`+
    Object.entries(LABELS[kind]).map(([r,l])=>r==='cond'
      ?`<div><label>${l}</label><div class="chips">${T.headers.map((h,i)=>h?`<label><input type="checkbox" data-k="${kind}" data-r="cond" value="${i}"${(T.map.cond||[]).includes(i)?' checked':''}>${esc(h)}</label>`:'').join('')}</div></div>`
      :`<div><label for="m-${kind}-${r}">${l}</label><select id="m-${kind}-${r}" data-k="${kind}" data-r="${r}">${opts(T.map[r])}</select></div>`).join('')+'</div>'}
document.addEventListener('change',e=>{const t=e.target;
  if(t.dataset.r){const T=S[t.dataset.k];
    if(t.dataset.r==='cond')T.map.cond=[...document.querySelectorAll(`[data-k=${t.dataset.k}][data-r=cond]:checked`)].map(x=>+x.value);
    else T.map[t.dataset.r]=t.value===''?null:+t.value;run()}
  else if(t.id==='s-logic'||t.id==='s-events')pickSheet(t.id.slice(2),+t.value);
  else if(['mw','cw','df','settle','pend','pbk'].includes(t.id))run();
  else if(t.id.startsWith('nm-')){try{localStorage.setItem('svNaming',JSON.stringify(getNaming()))}catch(e){}if(GAS)google.script.run.saveNaming(getNaming());run()}});
async function load(kind,files){
  files=[...files];
  if(kind==='logic'){$('#st-logic').textContent=`Reading ${files.map(f=>f.name).join(', ')}…`;let generic=null;const errs=[];
    for(const f of files){try{const sh=await readFile(f),ct=findControlTable(sh);
        if(ct){const routes=parseControlTable(sh[ct.si].rows,ct.h,sh[ct.si].cur);addToc({name:f.name,routes:routes.map(r=>({...r})),colsMissing:routes.colsMissing||[],sheet:sh[ct.si].name},true)}
        else generic={f,sh}}catch(err){errs.push(f.name+': '+err.message)}}
    if(generic&&files.length===1){S.tocs=[];setTable('logic',generic.f.name,generic.sh);return}
    drawTocs(errs);pickStation();return}
  $('#st-'+kind).textContent=`Reading ${files.map(f=>f.name).join(', ')}…`;
  try{
    if(files.length===1){setTable(kind,files[0].name,await readFile(files[0]));return}
    // several log parts (…_0001, _0002…): join the first sheet of each, keeping one header row
    files.sort((a,b)=>a.name.localeCompare(b.name,undefined,{numeric:true}));
    let rows=[],head=null;const parts=[];
    for(const f of files){$('#st-'+kind).textContent=`Reading ${f.name}…`;const sh=(await readFile(f)).find(x=>x.rows.length>1);if(!sh)continue;
      const h=headerRow(sh.rows);let body=sh.rows.slice(h+1);if(!head){head=sh.rows[h];rows.push(head)}
      else{const hn=x=>norm(x).replace(/\s+/g,''),fh=sh.rows[h].map(hn),ix=head.map(c=>fh.indexOf(hn(c)));if(ix.some((v,i)=>v!==i))body=body.map(r=>ix.map(j=>j<0?'':r[j]))} // files from different stations can have different columns
      parts.push({name:f.name,start:rows.length,count:body.length});rows=rows.concat(body)}
    setTable(kind,`${files.length} files`,[{name:'Joined',rows}],parts);
    $('#st-'+kind).innerHTML=`<b>${files.length} files joined</b> · ${(rows.length-1).toLocaleString()} rows (${parts.map(p=>esc(p.name)).join(', ')})`}
  catch(err){$('#st-'+kind).innerHTML=`<span class="err" style="display:block">${esc(err.message)}</span>`}}
const rowLabel=row=>{const P=S.events?.parts;if(!P)return 'log row '+row;const p=P.filter(x=>x.start<row).pop();return p?`${p.name} row ${row-p.start+1}`:'row '+row};
for(const k of ['logic','events']){
  $('#f-'+k).addEventListener('change',e=>{if(e.target.files.length)load(k,e.target.files);e.target.value=''});
  const dz=$('#dz-'+k);
  dz.addEventListener('dragover',e=>{e.preventDefault();dz.classList.add('over')});
  dz.addEventListener('dragleave',()=>dz.classList.remove('over'));
  dz.addEventListener('drop',e=>{e.preventDefault();dz.classList.remove('over');if(e.dataTransfer.files.length)load(k,e.dataTransfer.files)})}
const toCSV=rows=>rows.map(r=>r.map(c=>{c=String(c??'');return /[",;\n]/.test(c)?'"'+c.replace(/"/g,'""')+'"':c}).join(',')).join('\r\n');
let dl=null;if(window.claude?.use)window.claude.use('downloads').then(d=>dl=d).catch(()=>{});
async function download(name,text){if(dl){try{await dl.save({filename:name,data:'\uFEFF'+text})}catch(e){}return}try{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob(['﻿'+text],{type:'text/csv'}));a.download=name;document.body.appendChild(a);a.click();a.remove()}catch(e){}}
let last=null;
// search box and kind filter of a results section: hide table rows that do not match
// time range at the top of the results: rows outside it are hidden everywhere
const TR={a:'',b:''},isoT=t=>t?String(t).slice(0,19).replace(' ','T'):'',inT=t=>{if(!t)return true;t=String(t);const a=TR.a&&(TR.a.length===16?TR.a+':00':TR.a),b=TR.b&&(TR.b.length===16?TR.b+':59':TR.b);return (!a||t>=a)&&(!b||t<=b)};
function tf(box){const q=norm(box.querySelector('.tf')?.value||''),k=box.querySelector('.tfk')?.value||'';box.querySelectorAll('tbody tr').forEach(tr=>{if(tr.closest('#vt,#vtc'))return;tr.hidden=!((!q||norm(tr.textContent).includes(q))&&(!k||tr.dataset.k===k)&&(!tr.dataset.time||inT(tr.dataset.time)))})}
document.addEventListener('input',e=>{if(e.target.matches('.tf'))tf(e.target.closest('.sx')||document)});
document.addEventListener('change',e=>{if(e.target.matches('.tfk'))tf(e.target.closest('.sx')||document)});
// ---- several stations: TOCs are kept by station; the event log is split by its Station column (or the file name)
S.tocs=[];S.stn=null;
const tokens=n=>String(n).toUpperCase().replace(/\.[^.]+$/,'').split(/[^A-Z0-9]+/).filter(Boolean);
const NOTSTN=new Set(['TOC','IXL','LOG','XLS','XLSX','CSV','STATION','SECTION','DATA','EVENT','EVENTS','FINAL','REV','VER']);
function stnFromName(n,known){const t=tokens(n);if(known)for(const x of t)if(known.has(x))return x;
  for(const m of ['TOC','IXL']){const i=t.indexOf(m);if(i>0&&/^[A-Z]{2,6}$/.test(t[i-1]))return t[i-1]}
  return t.find(x=>/^[A-Z]{2,6}$/.test(x)&&!NOTSTN.has(x))||t[0]||'?'}
function evAll(){const E=S.events;if(!E)return null;const df=$('#df').value,mk=JSON.stringify(E.map)+df+E.si;if(E._c&&E._c.mk===mk)return E._c;
  const b=buildEvents(E.sheets[E.si].rows,E.map,df==='1');const P=E.parts;
  for(const e of b.events)if(!e.stn){const p=P?P.filter(x=>x.start<e.row).pop():null;e.stn=stnFromName(p?p.name:E.name)}
  const cnt=new Map();for(const e of b.events)cnt.set(e.stn,(cnt.get(e.stn)||0)+1);
  return E._c={mk,...b,cnt}}
function evStations(){const c=evAll();return c?new Set(c.cnt.keys()):new Set()}
function savedTocs(){try{return JSON.parse(localStorage.getItem('svTocs')||'{}')}catch(e){return {}}}
function storeTocs(o){try{localStorage.setItem('svTocs',JSON.stringify(o))}catch(e){}}
function addToc(t,save){t.station=stnFromName(t.name,evStations());S.tocs=S.tocs.filter(x=>x.name!==t.name);S.tocs.push(t);
  if(save){const o=savedTocs();o[t.name]=t;storeTocs(o);if(GAS)google.script.run.saveToc(t.name,JSON.stringify(t))}}
// TOC library: every TOC loaded is saved; saved TOCs are used automatically for the stations found in the IXL log
function drawTocs(errs){const sv=savedTocs(),inUse=new Set(S.tocs.map(t=>t.name)),names=[...new Set([...Object.keys(sv),...inUse])];
  const get=n=>S.tocs.find(t=>t.name===n)||sv[n];
  $('#st-logic').innerHTML=(names.length?`<div class="lib">${names.map(n=>{const t=get(n),on=inUse.has(n);return `<div class="toc${on?' on':''}"><button type="button" class="tg" data-toggle="${esc(n)}" aria-pressed="${on}" title="${on?'In use: click to leave out':'Click to use'}"><b>${esc(t.station||'?')}</b><span>${esc(n)}</span><small>${t.routes.length} routes${sv[n]?' · saved':''}</small></button><button type="button" class="x" data-delto="${esc(n)}" title="Delete from saved TOCs" aria-label="Delete ${esc(n)}">×</button></div>`}).join('')}</div>`
      :'<span class="note">No TOCs saved yet. Load them once; next time just load the IXL logs.</span>')+
    (S.tocs.some(t=>t.colsMissing&&t.colsMissing.length)?`<span class="err" style="display:block">${S.tocs.filter(t=>t.colsMissing.length).map(t=>`${esc(t.station)}: columns not found ${t.colsMissing.map(esc).join(', ')}`).join('<br>')}</span>`:'')+
    (errs&&errs.length?`<span class="err" style="display:block">${errs.map(esc).join('<br>')}</span>`:'')}
function useSaved(t){t=JSON.parse(JSON.stringify(t));t.routes.colsMissing=t.colsMissing||[];addToc(t,false)}
// IXL loaded: bring in the saved TOC of each station in the log that has none yet
function autoTocs(){const evs=evStations();if(!evs.size)return;const sv=savedTocs();
  for(const st of evs){if(S.tocs.some(t=>stnFromName(t.name,evs)===st))continue;const n=Object.keys(sv).find(n=>stnFromName(n,evs)===st);if(n)useSaved(sv[n])}}
document.addEventListener('click',e=>{const b=e.target.closest('[data-toggle],[data-delto]');if(!b)return;const sv=savedTocs();
  if(b.dataset.toggle){const n=b.dataset.toggle;if(S.tocs.some(t=>t.name===n))S.tocs=S.tocs.filter(t=>t.name!==n);else if(sv[n])useSaved(sv[n])}
  else{const n=b.dataset.delto;delete sv[n];storeTocs(sv);if(GAS)google.script.run.deleteToc(n);S.tocs=S.tocs.filter(t=>t.name!==n)}
  drawTocs();pickStation()});
function pickStation(want){
  if(S.logic&&S.logic.sheets){run();return} // the user's own logic sheet, not a TOC
  const evs=evStations();for(const t of S.tocs)t.station=stnFromName(t.name,evs);
  const list=[...new Set([...S.tocs.map(t=>t.station),...evs])];
  if(!list.length){drawStations();S.logic=null;run();return}
  S.stn=want||(list.includes(S.stn)?S.stn:null)||S.tocs.map(t=>t.station).find(x=>evs.has(x))||[...evs][0]||S.tocs[0].station;
  const t=S.tocs.find(x=>x.station===S.stn)||(evs.size<=1&&S.tocs.length===1?S.tocs[0]:null);
  if(t){t.routes.colsMissing=t.colsMissing||[];S.logic={name:t.name,kavach:{routes:t.routes},map:{},sheets:null,headers:[]}}
  else if(evs.size){ // no TOC for this station: secondary check, routes from the route relays (…RSR) in the log
    const c=evAll(),ev=c.cnt.size>1?c.events.filter(e=>e.stn===S.stn):c.events,routes=inferRoutes(ev);
    S.logic=routes.length||ev.length?{name:'No TOC · '+S.stn,kavach:{routes},map:{},sheets:null,headers:[],inferred:true}:null}
  else S.logic=null;
  document.body.classList.toggle('kv',true);$('#s-logic').classList.add('hidden');
  drawStations(list,evs);run()}
function drawStations(list,evs){const box=$('#stations');if(!list||list.length<2){box.innerHTML='';box.classList.add('hidden');return}
  const c=evAll();box.classList.remove('hidden');
  box.innerHTML=`<span class="note">Station:</span>${list.map(x=>{const t=S.tocs.find(y=>y.station===x),n=c?.cnt.get(x)||0;return `<button type="button" class="stn${x===S.stn?' on':''}" data-stn="${esc(x)}"><b>${esc(x)}</b> <span class="note">${t?t.routes.length+' routes':'no TOC'} · ${n?n.toLocaleString()+' events':'no log'}</span></button>`}).join('')}`}
document.addEventListener('click',e=>{const b=e.target.closest('[data-stn]');if(b)pickStation(b.dataset.stn)});
if(GAS)google.script.run.withSuccessHandler(list=>{if(!Array.isArray(list)||!list.length)return;const o=savedTocs();for(const x of list){try{o[x.name]=JSON.parse(x.json)}catch(e){}}storeTocs(o);if(S.events){autoTocs();drawTocs();pickStation()}else drawTocs()}).loadTocs();
drawTocs();
// ---- relays typed in by hand, kept per TOC (browser storage, and the "Manual relays" sheet inside Google Sheets)
const MAN={};const tocKey=()=>S.logic?String(S.logic.name).replace(/\.[^.]+$/,''):'';
function getManual(){const k=tocKey();if(!k)return {};if(!(k in MAN)){try{MAN[k]=JSON.parse(localStorage.getItem('svManual:'+k)||'{}')}catch(e){MAN[k]={}}
    if(GAS)google.script.run.withSuccessHandler(m=>{if(m&&typeof m==='object'&&Object.keys(m).length){MAN[k]={...MAN[k],...m};run()}}).loadManual(k)}
  return MAN[k]}
function putManual(m){const k=tocKey();MAN[k]=m;try{localStorage.setItem('svManual:'+k,JSON.stringify(m))}catch(e){}if(GAS)google.script.run.saveManual(k,m)}
function run(){
  const out=$('#results'),warn=$('#warn');warn.innerHTML='';
  if(!S.logic||!S.events){out.classList.add('hidden');return}
  const lm=S.logic.map,em=S.events.map,miss=[],kv=S.logic.kavach;
  if(!kv&&lm.from==null)miss.push('From signal (logic sheet)');if(!kv&&!(lm.cond||[]).length)miss.push('Condition columns (logic sheet)');
  for(const r of ['time','element','state'])if(em[r]==null)miss.push(LABELS.events[r].replace(' *','')+' (event data)');
  if(miss.length){$('#set').open=true;warn.innerHTML=`<div class="err">Pick a column for: ${miss.map(esc).join(', ')}.</div>`;out.classList.add('hidden');return}
  const all=evAll(),{badTimes}=all;let events=all.events;
  if(kv){if(S.tocs.length&&all.cnt.size>1){events=events.filter(e=>e.stn===S.stn);if(!events.length){warn.innerHTML=`<div class="err">The event files have no rows for station ${esc(S.stn)}.</div>`;out.classList.add('hidden');return}}const routes=kv.routes.map(r=>({...r}));
    const r=verifyKavach(routes,events,{settle:+$('#settle').value||3,pendMin:+$('#pend').value||5,actMin:20,naming:getNaming(),manual:getManual(),pointBlankSec:+$('#pbk').value||30,inferred:!!S.logic.inferred});
    if(badTimes)warn.innerHTML=`<div class="err">${badTimes} event rows have a time that could not be read; they were kept in file order.</div>`;
    const gaps=[];{let pk=null,pt='';for(const e of events){if(e.img||isNaN(e.key))continue;if(pk!=null&&e.key-pk>20*60000)gaps.push({a:pk,b:e.key,at:pt,bt:e.time});pk=e.key;pt=e.time}}
    last={routes,events,r,gaps};renderKavach(last);out.classList.remove('hidden');return}
  const {logics,warn:w}=buildLogics(S.logic.sheets[S.logic.si].rows,lm);
  const words=id=>$(id).value.split(/[,;]/).map(s=>s.trim()).filter(Boolean);
  const r=verify(logics,events,words('#mw'),words('#cw'));
  const notes=[...w];if(badTimes)notes.push(`${badTimes} event rows have a time that could not be read; they were kept in file order.`);
  if(!r.moves.length)notes.push('No movements were found. Check the movement states above match the words used in your event data.');
  if(notes.length)warn.innerHTML=`<div class="err">${notes.slice(0,8).map(esc).join('<br>')}${notes.length>8?`<br>…and ${notes.length-8} more`:''}</div>`;
  last={logics,events,r};render(last);out.classList.remove('hidden')}
function unmetHTML(v){if(v.nologic)return 'No logic in the sheet starts at this signal';
  return `<ul class="un">${v.unmet.map(u=>`<li>${esc(u.c.text)} <span class="note">was</span> <em>${u.was==null?'unknown':esc(u.was)}</em></li>`).join('')}</ul>`}
function render({logics,events,r}){
  const V=r.viol,mv=r.moves.length,bad=V.filter(v=>v.type!=='Signal cleared').length,sets=logics.reduce((a,L)=>a+L.sets,0);
  const freq={};for(const v of V)for(const u of v.unmet){const k=u.c.text;freq[k]=(freq[k]||0)+1}
  const top=Object.entries(freq).sort((a,b)=>b[1]-a[1]).slice(0,8),fmax=top[0]?.[1]||1;
  const maxS=Math.max(1,...logics.map(L=>Math.max(L.sets,L.moves)));
  const span=events.length?`${events[0].time} to ${events[events.length-1].time}`:'';
  $('#results').innerHTML=`<h2 class="finding">${bad?`${bad} movement${bad>1?'s':''} happened without the logic set`:'Every movement had its logic set'}</h2>
  <div class="figs">
   <div class="fig"><b>${logics.length}</b><span>logics checked</span></div>
   <div class="fig"><b>${events.length.toLocaleString()}</b><span>events read${span?`, ${esc(span)}`:''}</span></div>
   <div class="fig"><b>${sets}</b><span>times a logic was set</span></div>
   <div class="fig"><b>${mv}</b><span>movements checked</span></div>
   <div class="fig${bad?' bad':''}"><b>${bad}</b><span>movements without logic</span></div>
   <div class="fig${V.length-bad?' bad':''}"><b>${V.length-bad}</b><span>signals cleared without logic</span></div>
  </div>
  <h3 style="margin:26px 0 8px;font-size:20px">Problems found</h3>
  ${V.length?`<div class="row" style="margin-bottom:8px"><input type="text" id="q" placeholder="Filter by signal, logic or element" aria-label="Filter" style="flex:1 1 220px"><select id="qt" aria-label="Type"><option value="">All types</option><option>Movement</option><option>Signal cleared</option><option>No logic defined</option></select><button id="b-copy">Copy table</button><button id="b-csv">Download CSV</button><span id="copied" class="note"></span></div>
  <div class="scroll"><table class="stack" id="vt"><thead><tr><th>Time</th><th>Signal</th><th>What happened</th><th>Logic</th><th>Condition not met</th></tr></thead><tbody></tbody></table></div>`:'<p>None. Every movement and signal clearance had all its conditions met.</p>'}
  ${top.length?`<h3 style="margin:26px 0 8px;font-size:20px">Conditions that failed most</h3><div class="bars">${top.map(([k,n])=>`<div><span>${esc(k)}</span><div class="bar"><i style="width:${n/fmax*100}%"></i></div><b>${n}</b></div>`).join('')}</div>`:''}
  <h3 style="margin:26px 0 8px;font-size:20px">Each logic</h3>
  <div class="scroll"><table class="stack"><thead><tr><th>Logic</th><th>From → to</th><th>Times set</th><th>Movements</th><th>Without logic</th><th>Conditions all met</th><th>Conditions</th></tr></thead><tbody>
  ${logics.map(L=>`<tr><td><b>${esc(L.id)}</b></td><td>${esc(L.from)}${L.to?' → '+esc(L.to):''}</td><td><div class="row" style="flex-wrap:nowrap"><span style="width:2.5em">${L.sets}</span><div class="bar" style="flex:1"><i style="width:${L.sets/maxS*100}%"></i></div></div></td><td>${L.moves}${L.movesUnv?`<br><span class="note">${L.movesUnv} not fully verified</span>`:''}${L.partial?`<br><span class="note">+${L.partial} incomplete</span>`:''}</td><td>${L.viol?`<span class="tag m">${L.viol}</span>`:'0'}</td><td>${L.met}</td><td class="note">${L.conds.map(c=>esc(c.text)).join('; ')}${L.trigger?`<br>Trigger: ${esc(L.trigger.text)}`:''}</td></tr>`).join('')}
  </tbody></table></div>
  <p class="note">Times set: the From signal cleared while every condition held. Conditions all met: how often all conditions became true at once, whether or not the signal cleared.</p>`;
  if(V.length){const draw=()=>{const q=norm($('#q').value),qt=$('#qt').value;
      const rows=V.filter(v=>(!qt||v.type===qt)&&(!q||norm([v.signal,v.logic,v.how,...v.unmet.map(u=>u.c.text)].join(' ')).includes(q)));
      $('#vt tbody').innerHTML=rows.slice(0,2000).map(v=>`<tr><td>${esc(v.time)}</td><td><b>${esc(v.signal)}</b></td><td><span class="tag ${v.type==='Movement'?'m':'n'}">${esc(v.type)}</span><br><span class="note">${esc(v.how)} · row ${v.row}</span></td><td>${esc(v.logic)}${v.to?' → '+esc(v.to):''}${v.others?`<br><span class="note">closest of ${v.others+1} logics from this signal</span>`:''}</td><td>${unmetHTML(v)}</td></tr>`).join('')+(rows.length>2000?`<tr><td colspan="5">Showing 2,000 of ${rows.length}. Use the filter or download the CSV.</td></tr>`:'')};
    draw();$('#q').addEventListener('input',draw);$('#qt').addEventListener('change',draw);
    const table=()=>[['Time','Signal','Type','Event','Event row','Logic','To signal','Conditions not met'],...V.map(v=>[v.time,v.signal,v.type,v.how,v.row,v.logic,v.to,v.nologic?'No logic defined for this signal':v.unmet.map(u=>`${u.c.text} (was ${u.was??'unknown'})`).join('; ')])];
    $('#b-csv').addEventListener('click',()=>download('logic-violations.csv',toCSV(table())));
    $('#b-copy').addEventListener('click',async()=>{try{await navigator.clipboard.writeText(table().map(r=>r.join('\t')).join('\n'));$('#copied').textContent='Copied. Paste into Excel.'}catch(e){$('#copied').textContent='Copy was blocked by the browser.'}})}}

const TYPES=[
 ['Movement','A train ran signal to signal on a route that was not set (signal not cleared or an input wrong).',1],
 ['Signal cleared','The signal went off while an input relay (point, track, LC, main signal) was wrong.',1],
 ['Not verified','A train ran the route, but it could not be checked: its signal has no relay in the log, or the route has only one track circuit and the train direction is unknown.',0],
 ['Not fully verified','The route was set and the train ran correctly, but some of its conditions have no relay in the log, so those were not checked.',0],
 ['Relay log gap','Looked like a fault, but every failing relay has a missed change in the log (the same state logged twice), so it is a data logger gap.',0],
 ['Track failure?','Several track circuits of a route dropped in the same second, which a train cannot do.',0],
 ['Incomplete movement','A train entered the route but did not reach the last track before the exit signal.',0]];
const wasTxt=w=>w==null?'unknown':w==='DROP'?'Drop':w==='PICKUP'?'PickUp':String(w).toLowerCase();
// conditions are shown by their relay name; only a condition with no relay in the log keeps its TOC wording
const tinTag=c=>c&&c.kind==='tin'?` (TIN ${c.tin})`:'';
const lab=c=>c.el?c.el+tinTag(c):(c.staticRel?c.staticRel+' (true values only)':c.want||c.text);
const when=u=>`${u.since?' '+u.since:u.imgAt?' (seen in true value '+u.imgAt+')':''}${u.back?`, ${wasTxt(u.c.need)} again ${u.back}`:u.repeat?', next entry repeats (log gap)':u.since||u.imgAt?`, no ${wasTxt(u.c.need)} again in log`:''}`;
const whenNC=u=>u.since||u.back?` (${u.since?`${wasTxt(u.c.need==='DROP'?'PICKUP':'DROP')} since ${u.since}`:''}${u.since&&u.back?', ':''}${u.back?`${wasTxt(u.c.need)} at ${u.back}`:`no ${wasTxt(u.c.need)} later in log`})`:'';
const tvWhen=x=>x.st==null?'':` ${x.since?x.since:'(before log start)'}${x.back?`, ${wasTxt(x.need)} again ${x.back}`:`, no ${wasTxt(x.need)} again in log`}`;
const unmetLine=u=>u.c.el?(u.was==='not cleared'?`${u.c.el}${tinTag(u.c)} no ${wasTxt(u.c.need)}`:`${u.c.el}${tinTag(u.c)} ${wasTxt(u.was)}${when(u)}`):`${lab(u.c)} ${u.was}`;
// the same relay can stand for several TOC conditions: list it once
const uniq=(a,k)=>{const s=new Set();return a.filter(x=>{const v=k(x);if(s.has(v))return false;s.add(v);return true})};
function renderKavach({routes,events,r,gaps=[]}){
  const multiDay=events.length&&events[0].time.slice(0,10)!==events.at(-1).time.slice(0,10),tt=t=>t?(multiDay?t:t.slice(-8)):'',day=t=>String(t).slice(0,10);
  const dur=ms=>{if(ms<60000)return Math.round(ms/1000)+" s";const m=Math.round(ms/60000);return m>=60?`${Math.floor(m/60)} h ${m%60} min`:`${m} min`};
  // rows within 10 minutes of a blank period in the log may be missing events
  const rOf=new Map(routes.map(L=>[`${L.entry} → ${L.exit}|${L.sno}`,L])),routeOf=v=>rOf.get(`${v.logic}|${v.sno}`),tinOpenOf=v=>(routeOf(v)||{}).tinOpen||[],isCO=v=>!!(routeOf(v)||{}).callon||/^C\d/.test(v.signal||'');
  const near=v=>gaps.find(g=>v.key>=g.a-600000&&v.key<=g.b+600000);
  const V=[...r.viol,...r.flick].sort((a,b)=>a.key-b.key||a.row-b.row),cnt={};for(const v of V)cnt[v.type]=(cnt[v.type]||0)+1;cnt['Fully verified']=routes.reduce((a,L)=>a+L.moves-L.movesUnv,0)-(cnt['Movement']||0);
  const nMove=r.viol.filter(v=>v.type==='Movement').length,nClr=r.viol.filter(v=>v.type==='Signal cleared').length,nClrMass=r.viol.filter(v=>v.type==='Signal cleared'&&v.note).length;
  const sets=routes.reduce((a,L)=>a+L.sets,0),moves=routes.reduce((a,L)=>a+L.moves,0),nNV=r.flick.filter(v=>v.type==='Not verified').length,nPV=r.flick.filter(v=>v.type==='Not fully verified').length,setsUnv=routes.reduce((a,L)=>a+L.setsUnv,0);
  const used=routes.filter(L=>L.clears||L.moves),maxS=Math.max(1,...routes.map(L=>L.clears));
  const span=events.length?`${events[0].time} to ${events[events.length-1].time}`:'';
  const freq={};for(const v of r.viol)for(const u of v.unmet){if(u.secondary||u.c.sig)continue;const k=lab(u.c);freq[k]=(freq[k]||0)+1}
  const top=Object.entries(freq).sort((a,b)=>b[1]-a[1]).slice(0,10),fmax=top[0]?.[1]||1,ftot=Object.values(freq).reduce((a,b)=>a+b,0)||1;
  const same=k=>/same relay as the occupied track/.test(k);
  const wantOf=new Map();for(const L of routes)for(const c of L.conds)if(!wantOf.has(c.text))wantOf.set(c.text,c.want||c.staticRel||c.el);
  for(const k of [...r.missing.keys(),...r.manualUsed.keys()])if(/^TIN /.test(k)&&!wantOf.has(k))wantOf.set(k,k.replace(/ free( \(overlap\))?$/,''));
  const man=getManual(),allK=[...new Set([...r.missing.keys(),...r.manualUsed.keys()])].filter(k=>!same(k)),nSame=[...r.missing.keys()].filter(same).length;
  // one line per expected relay, even when several TOC conditions need it
  const grp=new Map();for(const k of allK){const w=wantOf.get(k)||k;if(!grp.has(w))grp.set(w,[]);grp.get(w).push(k)}const mkeys=[...grp.values()].map(g=>g[0]),gOf=k=>grp.get(wantOf.get(k)||k)||[k];
  const manSug=k=>{if(/^TIN /.test(k)){const t=k.replace(/ free( \(overlap\))?$/,'');return {list:((r.tinSug&&r.tinSug.get(t))||[]).map(([x,p,n])=>[x,'PICKUP',`${p}% match, ${n} route${n>1?'s':''} used`])}}
const tok=k.replace(/^(Point|Track|LC|Main signal)\s+/i,'').replace(/\s*\(.*?\)\s*$/,'').replace(/\s+(normal|reverse|clear|occupied|closed|at red)(\s*\(overlap\))?$/i,'').replace(/[()]/g,'').split(/\s+or\s+/i)[0].replace(/\s+SET$/i,'').trim().replace(/[\s-]+/g,'_').toUpperCase();
    const rank=x=>(/ at red/i.test(k)&&/RECR$/.test(x)?0:/^Point/i.test(k)&&/[NR]WKR$/.test(x)?0:1)*100+x.length;
    let t2=tok.replace(/\/\/+/g,'/'),hits=t2?r.relayList.filter(x=>x.includes(t2)):[];
    if(!hits.length){t2=tok.split(/[\s\/_]/)[0];hits=t2.length>1?r.relayList.filter(x=>x.includes(t2)):[]}
    if(/^Point .* reverse/i.test(k))hits=hits.filter(x=>/RWKR$/.test(x));else if(/^Point .* normal/i.test(k))hits=hits.filter(x=>/NWKR$/.test(x));
    hits=hits.sort((a,b)=>rank(a)-rank(b)).slice(0,6);
    const need=x=>/ occupied/i.test(k)?'DROP':'PICKUP';
    return {tok,list:hits.map(x=>[x,need(x)])}};
  const condTxt=L=>L.conds.map(c=>c.el?`${esc(c.el)}${esc(tinTag(c))} ${wasTxt(c.need)}${c.manual?' <span class="note">(set by you)</span>':''}`:`<span class="miss" title="No matching relay in the log, so this condition was skipped">${esc(lab(c))} <b>(not in log)</b></span>`).join('; ')+((L.tinOpen||[]).length?`; <span class="note" title="Give each TIN its track relay under Relays not found to check it">TIN ${L.tinOpen.map(esc).join(', ')} <b>(no relay given)</b></span>`:'');
  $('#results').innerHTML=`${gaps.length?`<div class="gapw" role="alert"><b>⚠ ${gaps.length} blank period${gaps.length>1?'s':''} in the log${S.stn?' for '+esc(S.stn):''}</b> (over 20 minutes with no relay rows). Nothing in these times is checked; if it was not a quiet period, a log file is missing.<ul>${gaps.map(g=>`<li><b>${esc(tt(g.at))}</b> to <b>${esc(tt(g.bt))}</b> · ${dur(g.b-g.a)}</li>`).join('')}</ul></div>`:''}${S.logic.inferred?`<div class="gapw" style="border-color:var(--sky);background:var(--card)"><b>No TOC for station ${esc(S.stn)}: secondary check.</b> Routes are taken from the route relays (…RSR) in the log: entry and exit from the relay name, route tracks from the tracks named after the entry signal, overlap from the first track named after the exit signal. Points and LC are not checked. Signal and point blanks are checked from the log alone. Add the TOC for a full check.</div>`:''}${S.stn?`<p class="note" style="margin:0 0 4px">Station <b>${esc(S.stn)}</b> · ${esc(S.logic.name)}</p>`:''}<h2 class="finding">${nMove?`${nMove} train movement${nMove>1?'s':''} entered a route that was not set`:(nNV+nPV?`No movement faults found, but ${nNV+nPV} of ${moves} movements could not be fully verified`:'Every train movement entered a route that was set')}</h2>
  <div class="figs">
   <div class="fig"><b>${used.length}/${routes.length}</b><span>routes used</span></div>
   <div class="fig"><b>${events.filter(e=>!e.img).length.toLocaleString()}</b><span>relay events${events.some(e=>e.img)?` (+${events.filter(e=>e.img).length.toLocaleString()} true values)`:""}</span></div>
   <div class="fig"><b>${sets}</b><span>times logic set</span></div>
   <div class="fig"><b>${moves}</b><span>train runs</span></div>
   <div class="fig${nMove?' bad':''}"><b>${nMove}</b><span>movement faults</span></div>
   <div class="fig${nClr?' bad':''}"><b>${nClr}</b><span>signal cleared faults</span></div>
   ${gaps.length?`<div class="fig bad"><b>${gaps.length}</b><span>blank log periods</span></div>`:""}
  </div>
  <p class="note" style="margin:6px 0 0">${esc(span)}</p>
  <div class="row gasonly" style="margin-top:14px"><button class="pri" id="b-sheet">Save results to Google Sheet</button><span id="sheet-st" class="note"></span></div>
  <div class="row tfrow trbar" style="margin-top:12px"><span class="note">Time from</span><input type="datetime-local" step="1" id="tr-a" aria-label="From time" min="${esc(isoT(events[0]?.time))}" max="${esc(isoT(events.at(-1)?.time))}"><span class="note">to</span><input type="datetime-local" step="1" id="tr-b" aria-label="To time" min="${esc(isoT(events[0]?.time))}" max="${esc(isoT(events.at(-1)?.time))}"><button type="button" id="tr-x">Clear</button><span id="tr-st" class="note"></span></div>
  <nav class="sxbar" aria-label="Sections"><span class="note">Show:</span>${[['prob','Problems'],['co','Calling-on'],['why','Why not set'],['rt','Each route'],['bl','Blank signals & points'],['nf','Relays not found'],['idle','Relays not operated'],...(multiDay?[['day','Each day']]:[])].map(([k,l])=>`<button type="button" class="sxb" data-sxk="${k}">${l}</button>`).join('')}</nav>
  <div class="sx" data-sx="day">
  ${multiDay?(()=>{const days=[...new Set(events.map(e=>day(e.time)))],ev=new Map(),st=new Map();for(const e of events)if(!e.img)ev.set(day(e.time),(ev.get(day(e.time))||0)+1);for(const L of routes)for(const k of L.setLog||[]){const d=fmtTime(k).slice(0,10);st.set(d,(st.get(d)||0)+1)}
    const c=(d,t)=>V.filter(v=>day(v.time)===d&&v.type===t).length;
    return `<h3 style="margin:22px 0 8px;font-size:20px">Each day</h3><div class="scroll"><table><thead><tr><th>Day</th><th>Relay events</th><th>Logic set</th><th>Movement faults</th><th>Signal cleared faults</th><th>Not verified</th><th>Blank log periods</th></tr></thead><tbody>${days.map(d=>`<tr><td><b>${d}</b></td><td>${(ev.get(d)||0).toLocaleString()}</td><td>${st.get(d)||0}</td><td>${c(d,'Movement')?`<span class="tag m">${c(d,'Movement')}</span>`:0}</td><td>${c(d,'Signal cleared')?`<span class="tag m">${c(d,'Signal cleared')}</span>`:0}</td><td>${c(d,'Not verified')}</td><td>${gaps.filter(g=>day(g.at)===d||day(g.bt)===d).length}</td></tr>`).join('')}</tbody></table></div>`})():''}
  </div>
  <div class="sx" data-sx="prob">
  <h3 style="margin:26px 0 8px;font-size:20px">Problems found <span class="note" style="font:400 14px Inter,system-ui">click the types to show or hide them</span></h3>
  <div class="pills">${[['Fully verified','Route set and every condition checked and correct.',2],...TYPES].map(([t,d,f])=>`${f===2?`<span class="pill ok" title="${esc(d)}"><b>${(cnt[t]||0).toLocaleString()}</b>${esc(t)}</span>`:`<button type="button" class="pill${f===1?' f':''}" data-t="${esc(t)}" title="${esc(d)}: click to show or hide"><b>${(cnt[t]||0).toLocaleString()}</b>${esc(t)}</button>`}`).join('')}</div>
  ${V.length?`<div class="row" style="margin-bottom:8px"><input type="text" id="q" placeholder="Filter by signal, route, relay or condition" aria-label="Filter" style="flex:1 1 220px">${multiDay?`<select id="qd" aria-label="Day"><option value="">All days (${[...new Set(events.map(e=>day(e.time)))].length})</option>${[...new Set(events.map(e=>day(e.time)))].map(d=>{const f=V.filter(v=>day(v.time)===d&&(v.type==='Movement'||v.type==='Signal cleared')).length;return `<option value="${d}">${d} · ${f} fault${f===1?'':'s'}</option>`}).join('')}</select>`:''}<label class="chips" style="display:flex"><label title="Signal cleared faults where 4 or more signals went off in the same second"><input type="checkbox" id="qm" checked>Hide mass events</label></label><button id="b-copy">Copy table</button><button id="b-csv">Download CSV</button><span id="copied" class="note"></span></div>
  <div class="scroll"><table class="stack" id="vt"><thead><tr><th>Time</th><th>Route</th><th>Type</th><th>Logic not set → set again, and why</th></tr></thead><tbody></tbody></table></div>`:'<p>None found.</p>'}
  </div>
  <div class="sx" data-sx="co">
  <h3 style="margin:26px 0 8px;font-size:20px">Calling-on signals <span class="note" style="font:400 14px Inter,system-ui" id="co-cnt"></span></h3>
  <p class="note">Problems on calling-on routes (C signals), kept apart from the main signals. The type buttons, search and time range above apply here too.</p>
  ${V.some(isCO)?`<div class="scroll"><table class="stack" id="vtc"><thead><tr><th>Time</th><th>Route</th><th>Type</th><th>Logic not set → set again, and why</th></tr></thead><tbody></tbody></table></div>`:'<p>No calling-on problems.</p>'}
  </div>
  <div class="sx" data-sx="why">
  ${top.length?`<h3 style="margin:26px 0 8px;font-size:20px">Why routes were not set</h3><div class="bars">${top.map(([k,n])=>`<div><span>${esc(k)}</span><div class="bar"><i style="width:${n/ftot*100}%"></i></div><b>${Math.round(n/ftot*100)}%</b></div>`).join('')}</div>`:''}
  </div>
  <div class="sx" data-sx="rt">
  <h3 style="margin:26px 0 8px;font-size:20px">Each route</h3>
  <div class="row" style="margin-bottom:8px"><input type="search" class="tf" placeholder="Search route, signal or relay…" aria-label="Search routes" style="flex:1 1 220px"><select id="qa" aria-label="Which routes"><option value="u">Used routes (${used.length})</option><option value="n">Routes not used (${routes.filter(L=>!(L.clears||L.moves)&&!L.callon).length})</option><option value="a">All routes (${routes.length})</option></select></div>
  <div class="scroll"><table class="stack" id="rt"><thead><tr><th>S.No</th><th>Route</th><th title="Signal off with every condition true">Logic true</th><th>Signal off</th><th>Movements</th><th title="Signal off or train moved with a condition false">Logic false</th><th>Not set because</th><th>Signal blank</th><th>Checked</th><th>Conditions</th></tr></thead><tbody></tbody></table></div>
  </div>
  <div class="sx" data-sx="nf">
  <details class="mr" open><summary>Relays not found (${mkeys.length}${r.manualUsed.size?', '+r.manualUsed.size+' entered by you':''})</summary>
   <p class="note">Relays the TOC needs that are not in the log are skipped (routes show as not fully verified). If the log has it under another name, type that name, pick PickUp or Drop, then Save. Example: expected <code>105/106RWKR</code> is logged as <code>105_106RWKR</code>. Saved for this TOC${GAS?' on the "Manual relays" sheet':''}.</p>
   <datalist id="rl">${r.relayList.slice().sort().map(x=>`<option value="${esc(x)}">`).join('')}</datalist>
   <div class="row tfrow"><input type="search" class="tf" placeholder="Search relay…" aria-label="Search" style="flex:1 1 220px"></div><div class="scroll"><table class="mt"><thead><tr><th>Expected relay</th><th>Routes</th><th>Relay in log</th><th>Met when</th><th>Suggestions</th></tr></thead><tbody>${mkeys.map((k,i)=>{const m=man[k]||{},mi=manSug(k);
     return `<tr><td><b>${esc(wantOf.get(k)||k)}</b>${m.need&&m.need!=='IGNORE'&&!last.r.relayList.includes(m.relay)?'<br><span class="tag m">relay not in this log</span>':''}</td><td>${new Set(gOf(k).flatMap(x=>r.missing.get(x)||r.manualUsed.get(x)||[])).size}</td><td><input type="text" list="rl" data-mi="${i}" class="mr-rel" value="${esc(m.relay||'')}" spellcheck="false" placeholder="not set" style="width:14em;font-family:ui-monospace,monospace"></td><td><select data-mi="${i}" class="mr-need"><option value="">(skip this condition)</option><option value="PICKUP"${m.need==='PICKUP'?' selected':''}>PickUp</option><option value="DROP"${m.need==='DROP'?' selected':''}>Drop</option><option value="IGNORE"${m.need==='IGNORE'?' selected':''}>Ignore, not a real condition</option></select></td><td>${mi.list.length?mi.list.map(([x,n])=>`<button type="button" class="chip mr-sug" data-mi="${i}" data-rel="${esc(x)}" data-need="${n}">${esc(x)} ${n==='DROP'?'Drop':'PickUp'}</button>`).join(' '):`<span class="note">Not in the log</span>`}</td></tr>`}).join('')}</tbody></table></div>
   ${mkeys.some(k=>/^TIN /.test(k))?`<details style="margin-top:8px"><summary>Paste a TIN list</summary><p class="note">TINs (Track Identification Numbers) from the TOC have no relay of their own. Give each one its track relay, one per line, e.g. <code>N-10 12TPR</code> or <code>N-20 N-21 5T/AXTPR</code>. Until then a TIN is listed here but not checked. Suggestions next to a TIN come from the log (tracks that went from clear to occupied while its routes were set) and are only a guess.</p><textarea id="tin-map" rows="4" style="width:100%;font-family:ui-monospace,monospace" placeholder="N-10 12TPR"></textarea><div class="row"><button type="button" id="b-tin-apply">Fill TIN lines</button><span id="tin-st" class="note"></span></div></details>`:''}
   ${nSame?`<p class="note">${nSame} more skipped on purpose (same relay asked to be clear and occupied).</p>`:''}
   <div class="row" style="margin-top:8px"><button type="button" class="pri" id="b-mr-save">Save and re-run</button><button type="button" id="b-mr-fill">Fill point lines</button><button type="button" id="b-mr-clear">Clear all</button></div>

  </details>
  </div>
  <div class="sx" data-sx="bl">
  <details class="blank" open><summary>Blank signals and points (${(r.blanks||[]).filter(x=>x.kind==='signal').length} signal, ${(r.blanks||[]).filter(x=>x.kind==='point').length} point)</summary>
   <p class="note">Signal blank: every lamp relay (…ECR) of the signal dropped for more than 5 s (only signals with all their aspect relays in the log). Point blank: both NWKR and RWKR dropped for longer than the point throw time set in Settings (${+$('#pbk').value||30} s).</p>
   ${(r.blanks||[]).length?`<div class="row tfrow"><input type="search" class="tf" placeholder="Search signal, point or relay…" aria-label="Search" style="flex:1 1 220px"><select class="tfk" aria-label="Kind"><option value="">Signals and points</option><option value="signal">Signals only</option><option value="point">Points only</option></select></div><div class="scroll"><table class="stack"><thead><tr><th>Signal / point</th><th>Blank from</th><th>To</th><th>Duration</th><th>Lamp relays</th><th>Ended by</th></tr></thead><tbody>${r.blanks.map(x=>`<tr data-k="${x.kind}" data-time="${esc(x.from)}"><td><span class="tag ${x.kind==='point'?'n':'m'}">${x.kind==='point'?'Point':'Signal'}</span> <b>${esc(x.signal)}</b>${x.together>2?`<br><span class="note">${x.together} signals blank at the same time</span>`:''}</td><td>${esc(tt(x.from))}</td><td>${esc(x.to?tt(x.to):'log end')}</td><td>${esc(dur(x.ms))}</td><td class="note">${x.rel.map(esc).join(', ')}</td><td class="note">${esc(x.ended)}</td></tr>`).join('')}</tbody></table></div>`:'<p>No signal went blank.</p>'}
  </details>
  </div>
  <div class="sx" data-sx="idle">
  <details class="idle" open><summary>Relays that did not operate (${r.idle.length})</summary>
   <p class="note">Relays the TOC expects that never changed in this log.</p>
   ${r.idle.length?`<div class="row tfrow"><input type="search" class="tf" placeholder="Search relay…" aria-label="Search" style="flex:1 1 220px"><select class="tfk" aria-label="Group"><option value="">All groups</option>${[...new Set(r.idle.map(x=>x.group))].map(g=>`<option value="${esc(g)}">${esc(g)} (${r.idle.filter(x=>x.group===g).length})</option>`).join('')}</select></div><div class="scroll"><table class="mt"><thead><tr><th>Relay</th><th>Group</th><th>Status</th></tr></thead><tbody>${r.idle.map(x=>`<tr data-k="${esc(x.group)}"><td><b>${esc(x.relay)}</b></td><td class="note">${esc(x.group)}</td><td class="note">${esc(x.why)}</td></tr>`).join('')}</tbody></table></div>`:'<p>Every expected relay operated at least once.</p>'}
  </details></div>`;
  let drawR=()=>{const w=$('#qa').value,isU=L=>!!(L.clears||L.moves);$('#rt tbody').innerHTML=routes.filter(L=>w==='a'||(w==='u'?isU(L):!isU(L)&&!L.callon)).map(L=>`<tr><td>${esc(L.sno)}</td><td><b>${esc(L.entry)} → ${esc(L.exit)}</b><br><span class="note">${esc(L.line)}</span>${L.timeline.length?`<details class="tl"><summary>Timeline (${L.timeline.length})</summary><ol>${L.timeline.map(t=>`<li class="${/NOT set|INPUT FAILED|already wrong/.test(t.ev)?'bad':/normal|log gap/.test(t.ev)?'':'ok'}"><b>${esc(tt(t.time))}</b> ${esc(t.ev)}<br><span class="note">${esc(t.info)}</span></li>`).join('')}</ol></details>`:''}</td><td><div class="row" style="flex-wrap:nowrap"><span style="width:2.5em">${L.sets}</span><div class="bar" style="flex:1"><i style="width:${L.sets/maxS*100}%"></i></div></div></td><td>${L.clears}</td><td>${L.moves}${L.movesUnv?`<br><span class="note">${L.movesUnv} not fully verified</span>`:''}${L.partial?`<br><span class="note">+${L.partial} incomplete</span>`:''}</td><td>${L.viol?`<span class="tag m">${L.viol}</span>`:'0'}</td><td class="why">${L.why&&L.why.length?L.why.map(w=>`<div><b>${w.pct}%</b> ${esc(w.el)}</div>`).join(''):'—'}</td><td>${(()=>{const n=(r.blanks||[]).filter(x=>x.kind==='signal'&&x.sig===L.sig).length;return n?`<span class="tag m">${n}</span>`:'0'})()}</td><td>${!L.clr?'<span class="tag n">Signal not in log</span>':L.skipped.length?`<span class="tag n">Partly: ${L.skipped.length} not in log</span>`:'<span class="tag">Fully</span>'}</td><td class="note">${condTxt(L)}</td></tr>`).join('')};
  const drawR0=drawR;drawR=()=>{drawR0();const b=$('#rt').closest('.sx');if(b)tf(b)};drawR();$('#qa').addEventListener('change',drawR);
  {const shown=new Set(JSON.parse(localStorage.getItem('svSections')||'["prob"]'));const sync=()=>{document.querySelectorAll('.sx').forEach(x=>x.hidden=!shown.has(x.dataset.sx));document.querySelectorAll('.sxb').forEach(x=>{const on=shown.has(x.dataset.sxk);x.classList.toggle('on',on);x.setAttribute('aria-pressed',on)})};
   document.querySelectorAll('.sxb').forEach(x=>x.addEventListener('click',()=>{const k=x.dataset.sxk;shown.has(k)?shown.delete(k):shown.add(k);try{localStorage.setItem('svSections',JSON.stringify([...shown]))}catch(e){}sync()}));sync()}
  const readMan=()=>{const m={...man};mkeys.forEach((k,i)=>{const rel=$(`.mr-rel[data-mi="${i}"]`).value.trim().toUpperCase(),need=$(`.mr-need[data-mi="${i}"]`).value;for(const x of gOf(k)){if(need==='IGNORE')m[x]={need};else if(rel&&need)m[x]={relay:rel,need};else delete m[x]}});return m};
  document.querySelectorAll('.mr-sug').forEach(b=>b.addEventListener('click',()=>{const i=b.dataset.mi;$(`.mr-rel[data-mi="${i}"]`).value=b.dataset.rel;$(`.mr-need[data-mi="${i}"]`).value=b.dataset.need}));
  document.querySelectorAll('.mr-rel').forEach(inp=>inp.addEventListener('input',()=>{const s=$(`.mr-need[data-mi="${inp.dataset.mi}"]`);if(inp.value&&!s.value)s.value='PICKUP'}));
  $('#b-mr-save').addEventListener('click',()=>{putManual(readMan());run();setTimeout(()=>{const d=document.querySelector('details.mr');if(d){d.open=true;d.scrollIntoView({block:'start'})}},50)});
  $('#b-mr-fill').addEventListener('click',()=>{document.querySelectorAll('.mr-rel').forEach(inp=>{const i=inp.dataset.mi;if(inp.value||$(`.mr-need[data-mi="${i}"]`).value)return;if(!/^Point /.test(mkeys[i]))return;const b=document.querySelector(`.mr-sug[data-mi="${i}"]`);if(b)b.click()})});
  $('#b-tin-apply')?.addEventListener('click',()=>{let n=0;for(const ln of $('#tin-map').value.split(/\n+/)){const m=ln.trim().toUpperCase().match(/^(N-?\d+(?:\s+N-?\d+)*)[\s,;:=\t]+([^\s,;=\t]+)\s*(DROP)?/);if(!m)continue;const t=m[1].replace(/\bN(?=\d)/g,'N-').replace(/\s+/g,' ');
    mkeys.forEach((k,i)=>{const kt=k.replace(/^TIN /,'').replace(/ free( \(overlap\))?$/,'');const a=kt.split(' '),b2=t.split(' ');if(!/^TIN /.test(k)||!(a.every(x=>b2.includes(x))||b2.every(x=>a.includes(x))))return;$(`.mr-rel[data-mi="${i}"]`).value=m[2];$(`.mr-need[data-mi="${i}"]`).value=m[3]||'PICKUP';n++})}$('#tin-st').textContent=n?`${n} TIN line${n>1?'s':''} filled. Press Save and re-run.`:'No TIN in the list matched.'});
  $('#b-mr-clear').addEventListener('click',()=>{putManual({});run()});
  const table=()=>[['Time','Signal','Type','What happened','Log row','Route','Control table S.No','Why the logic was not set','Logic not set from','Logic last set','Set again','Note'],...V.map(v=>[v.time,v.signal,v.type,v.how,rowLabel(v.row),v.logic,v.sno,uniq(v.unmet,u=>u.c.el||u.c.text).map(u=>`${unmetLine(u)}${u.secondary?', result not cause':''}${u.timing?'; '+u.timing:''}`).join('; '),v.notSet||'',v.lastSet||'',v.setAgain||'',(near(v)?`Near blank log ${tt(near(v).at)}-${tt(near(v).bt)}. `:'')+(v.note||'')])];
  $('#b-sheet').addEventListener('click',()=>{const st=$('#sheet-st');st.textContent='Saving…';
    const fig=[...document.querySelectorAll('#results .fig')].map(f=>[f.querySelector('span').textContent.replace(/, \d.*$/,''),f.querySelector('b').textContent]);
    const payload={logicFile:S.logic.name,eventFile:S.events.name,span,finding:$('#results h2').textContent,figures:fig,
      problems:table(),
      routes:[['S.No','Entry','Exit','Line','Times set','Signal off','Movements','Movements not fully verified','Incomplete runs','Problems','Not set because','Signal blank','Checked','Conditions','Not in log'],...routes.map(L=>[L.sno,L.entry,L.exit,L.line,L.sets,L.clears,L.moves,L.movesUnv,L.partial,L.viol,(L.why||[]).map(w=>w.pct+'% '+w.el).join('; '),(r.blanks||[]).filter(x=>x.sig===L.sig).length,!L.clr?'Signal not in log':L.skipped.length?'Partly':'Fully',L.conds.filter(c=>c.el).map(c=>c.el+' '+wasTxt(c.need)).join('; '),L.conds.filter(c=>!c.el).map(c=>c.text).join('; ')])],
      timeline:[['S.No','Route','Time','Event','Detail'],...routes.flatMap(L=>L.timeline.map(t=>[L.sno,`${L.entry} → ${L.exit}`,t.time,t.ev,t.info]))],
      naming:getNaming(),toc:tocKey(),manual:getManual(),station:S.stn||'',blanks:[['Signal / point','Blank from','To','Duration (s)','Lamp relays','Ended by','Signals blank together'],...(r.blanks||[]).map(x=>[x.signal,x.from,x.to||'log end',Math.round(x.ms/1000),x.rel.join(' '),x.ended,x.together])],idle:[['Group','Item','Relay','Why'],...r.idle.map(x=>[x.group,x.item,x.relay,x.why])]};
    google.script.run.withSuccessHandler(url=>{st.innerHTML=`Saved. <a href="${esc(url)}" target="_blank" rel="noopener">Open the sheet</a>`}).withFailureHandler(err=>{st.textContent='Could not save: '+(err&&err.message||err)}).saveResults(payload)});
  let drawRef=()=>{};
  const trSet=()=>{TR.a=($('#tr-a').value||'').replace('T',' ');TR.b=($('#tr-b').value||'').replace('T',' ');drawRef();document.querySelectorAll('.sx').forEach(x=>tf(x))};
  $('#tr-a').addEventListener('change',trSet);$('#tr-b').addEventListener('change',trSet);$('#tr-x').addEventListener('click',()=>{$('#tr-a').value=$('#tr-b').value='';trSet()});
  if(!V.length)return;
  const sel=new Set(JSON.parse(localStorage.getItem('svTypes')||'["Movement","Signal cleared"]'));
  const syncP=()=>document.querySelectorAll('.pill[data-t]').forEach(x=>{const on=sel.has(x.dataset.t);x.classList.toggle('on',on);x.setAttribute('aria-pressed',on)});
  document.querySelectorAll('.pill[data-t]').forEach(b=>b.addEventListener('click',()=>{const t=b.dataset.t;sel.has(t)?sel.delete(t):sel.add(t);try{localStorage.setItem('svTypes',JSON.stringify([...sel]))}catch(e){}syncP();draw()}));syncP();
  const draw=()=>{const q=norm($('#q').value),hm=$('#qm').checked;
    const qd=$('#qd')?.value||'';
    const rows=V.filter(v=>(!qd||day(v.time)===qd)&&inT(v.time)&&sel.has(v.type)&&!(hm&&v.type==='Signal cleared'&&v.note)&&(!q||norm([v.signal,v.logic,v.how,...v.unmet.map(u=>u.c.text)].join(' ')).includes(q)));
    const rowH=v=>`<tr><td class="t">${esc(tt(v.time))}</td><td><b>${esc(v.logic)}</b><br><span class="note">S.No ${esc(v.sno)}</span></td><td><span class="tag ${v.type==='Movement'||v.type==='Signal cleared'?'m':'n'}">${esc(v.type)}</span><br><span class="note">${esc(v.how)}</span><br><span class="note" title="Log row">${esc(rowLabel(v.row))}</span>${near(v)?`<br><span class="tag gp">near blank log ${esc(tt(near(v).at))}–${esc(tt(near(v).bt))}</span>`:''}</td><td>${v.lastSet!==undefined?`<div class="ns">Not set from <b class="x">${esc(tt(v.notSet)||'log start')}</b> → set again <b class="o">${esc(tt(v.setAgain)||'not in log')}</b>${v.lastSet?` <span class="note">(last set ${esc(tt(v.lastSet))})</span>`:''}</div>`:v.rsrUp?`<div class="ns">Route relay up from <b class="o">${esc(tt(v.rsrUp))}</b> <span class="note">(route was set)</span></div>`:v.rsr?`<div class="ns">Route relay down from <b class="x">${esc(tt(v.rsrDn)||'log start')}</b> → up again <b class="o">${esc(tt(v.rsrNext)||'not in log')}</b></div>`:''}${(v.type==='Signal cleared'||v.type==='Movement')&&!v.unmet.some(u=>!u.secondary&&u.c.el&&u.was!=='not in log')?`<div class="ns"><b class="x">Cause not found in the log</b> <span class="note">no input relay was wrong; the route relay dropping is only a result${v.unmet.some(u=>u.was==='not in log'||u.was&&String(u.was).startsWith('only'))?', and some inputs are not in the log':''}</span></div>`:''}${v.unmet.length?`<ul class="un">${uniq(v.unmet,u=>u.c.el||u.c.text).map(u=>`<li${u.secondary?' class="note"':''}>${u.c.el?`<b>${esc(u.c.el)}</b>${u.c.tin?` <span class="note">(TIN ${esc(u.c.tin)})</span>`:''} <em>${esc(u.was==='not cleared'?'no '+wasTxt(u.c.need):wasTxt(u.was))}</em><span class="note">${esc(u.was==='not cleared'?whenNC(u):when(u))}</span>`:`<b>${esc(lab(u.c))}</b> <em>${esc(u.was)}</em>`}${u.secondary?' <span class="note">(result, not cause)</span>':''}</li>`).join('')}</ul>`:''}${tinOpenOf(v).length?`<div class="note">TINs not checked (no relay given): ${esc(tinOpenOf(v).join(', '))}</div>`:''}${v.note?`<div class="note">${esc(v.note)}</div>`:''}${v.vals&&v.vals.length?(()=>{const all=uniq(v.vals,x=>x.el),vv=all.filter(x=>!x.result),rr=all.filter(x=>x.result);return `<details class="tv"><summary>True values (${vv.filter(x=>x.ok).length} true, ${vv.filter(x=>!x.ok).length} false)</summary><ul>${vv.map(x=>`<li class="${x.ok?'ok':'bad'}">${x.ok?'✓':'✗'} <b>${esc(x.el)}</b>${x.tin?` <span class="note">(TIN ${esc(x.tin)})</span>`:''} ${esc(wasTxt(x.st))}${x.sig?' <span class="note">(signal)</span>':''}${!x.ok?`<span class="note">${esc(tvWhen(x))}</span>`:''}</li>`).join('')}${rr.map(x=>`<li class="note">· ${esc(x.el)} ${esc(wasTxt(x.st))} (route relay: result, not a cause)</li>`).join('')}${tinOpenOf(v).map(t=>`<li class="note">· TIN ${esc(t)}: no relay given, not checked</li>`).join('')}</ul></details>`})():''}</td></tr>`;
    const put=(id,rs)=>{const el=$(id+' tbody');if(el)el.innerHTML=rs.slice(0,2000).map(rowH).join('')+(rs.length>2000?`<tr><td colspan="4">Showing 2,000 of ${rs.length}. Use the filter or download the CSV.</td></tr>`:'')||'<tr><td colspan="4">Nothing matches the filter.</td></tr>'};
    put('#vt',rows.filter(v=>!isCO(v)));put('#vtc',rows.filter(isCO));
    // counts on the type buttons follow the time range (main signals only; calling-on counted in its own section)
    const tc={},tcc={};for(const v of V)if(inT(v.time)){const m=isCO(v)?tcc:tc;m[v.type]=(m[v.type]||0)+1}
    document.querySelectorAll('.pill[data-t]').forEach(b=>{b.querySelector('b').textContent=(tc[b.dataset.t]||0).toLocaleString()});
    const co=$('#co-cnt');if(co)co.textContent=Object.entries(tcc).map(([k,n])=>`${n} ${k}`).join(' · ')||'none';
    $('#tr-st').textContent=TR.a||TR.b?`Showing ${rows.length} row${rows.length===1?'':'s'} in this time range`:''};
  drawRef=draw;
  draw();$('#q').addEventListener('input',draw);$('#qd')?.addEventListener('change',draw);$('#qm').addEventListener('change',draw);
  $('#b-csv').addEventListener('click',()=>download('route-logic-problems.csv',toCSV(table())));
  $('#b-copy').addEventListener('click',async()=>{try{await navigator.clipboard.writeText(table().map(r=>r.join('\t')).join('\n'));$('#copied').textContent='Copied. Paste into Excel.'}catch(e){$('#copied').textContent='Copy was blocked by the browser.'}})}

const NLAB={signal:'Signal name in the log',red:'Signal at red',callon:'Calling-on signal off',route:'Route set relay',pointN:'Point normal',pointR:'Point reverse',track:'Track clear (proving relay)',lc:'LC gate closed'};
function getNaming(){const o={};for(const k in NAMING_DEFAULT){const el=$('#nm-'+k);o[k]=(el&&el.value.trim())||NAMING_DEFAULT[k]}return o}
function drawNaming(vals){$('#naming').innerHTML=Object.keys(NAMING_DEFAULT).map(k=>`<div><label for="nm-${k}">${NLAB[k]}</label><input type="text" id="nm-${k}" value="${esc(vals[k]??NAMING_DEFAULT[k])}" spellcheck="false" style="width:100%;font-family:ui-monospace,monospace;font-size:15px"></div>`).join('')}
{let saved={};try{saved=JSON.parse(localStorage.getItem('svNaming')||'{}')}catch(e){}drawNaming(saved)}
$('#b-nreset').addEventListener('click',()=>{try{localStorage.removeItem('svNaming')}catch(e){}drawNaming({});if(GAS)google.script.run.saveNaming(null);run()});
// inside the Google Sheets app: naming rules live in the spreadsheet so they follow the TOC, not the browser
if(GAS){document.body.classList.add('gas');google.script.run.withSuccessHandler(n=>{if(n&&typeof n==='object'){drawNaming(n);run()}}).loadNaming()}
}
