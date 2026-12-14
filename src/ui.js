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
  else if(['df','settle','pend','pbk'].includes(t.id))run();
  else if(t.id.startsWith('nm-')){try{localStorage.setItem('svNaming',JSON.stringify(getNaming()))}catch(e){}if(GAS)google.script.run.saveNaming(getNaming());run()}});
async function load(kind,files){
  files=[...files];
  if(kind==='logic'){$('#st-logic').textContent=`Reading ${files.map(f=>f.name).join(', ')}…`;const errs=[],ixl=[];
    for(const f of files){try{const sh=await readFile(f),ct=findControlTable(sh);
        if(ct){const routes=parseControlTable(sh[ct.si].rows,ct.h,sh[ct.si].cur);addToc({name:f.name,routes:routes.map(r=>({...r})),colsMissing:routes.colsMissing||[],sheet:sh[ct.si].name},true)}
        else if(/IXL/i.test(f.name))ixl.push(f)}catch(err){if(/IXL/i.test(f.name))ixl.push(f)}} // other files are not TOCs: skipped quietly
    drawTocs(errs);pickStation();if(ixl.length)load('events',ixl);return}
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
// Saved TOC library: kept in memory, and stored in browser storage (localStorage, plus IndexedDB which holds much more).
// If storage is blocked or full the TOCs still stay in use for this visit.
let LIB=null,SECS=null,storeOk=true;
const idb=(()=>{let d=null;const open=()=>d||(d=new Promise((ok,no)=>{try{const r=indexedDB.open('signal-verifier',1);r.onupgradeneeded=()=>r.result.createObjectStore('kv');r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)}catch(e){no(e)}}));
  return {get:k=>open().then(db=>new Promise(ok=>{const q=db.transaction('kv').objectStore('kv').get(k);q.onsuccess=()=>ok(q.result);q.onerror=()=>ok(null)})).catch(()=>null),
          put:(k,v)=>open().then(db=>new Promise(ok=>{const t=db.transaction('kv','readwrite');t.objectStore('kv').put(v,k);t.oncomplete=()=>ok(true);t.onerror=()=>ok(false)})).catch(()=>false)}})();
function lsGet(k){try{return JSON.parse(localStorage.getItem(k)||'{}')}catch(e){return {}}}
function lsSet(k,o){try{localStorage.setItem(k,JSON.stringify(o));return true}catch(e){return false}}
function savedTocs(){if(!LIB)LIB=lsGet('svTocs');return LIB}
function storeTocs(o){LIB=o;const ok=lsSet('svTocs',o);idb.put('svTocs',JSON.stringify(o)).then(x=>{storeOk=ok||x||!!CL});if(typeof cloudSync==='function')cloudSync()}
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
function autoTocs(){const evs=evStations();if(!evs.size)return;const sec=typeof activeSec==='function'?activeSec():'';if(sec){applySec();setTimeout(drawSecs,0)}const sv=savedTocs();
  for(const st of evs){if(S.tocs.some(t=>stnFromName(t.name,evs)===st))continue;const n=Object.keys(sv).find(n=>stnFromName(n,evs)===st);if(n)useSaved(sv[n])}}
document.addEventListener('click',e=>{const b=e.target.closest('[data-toggle],[data-delto]');if(!b)return;const sv=savedTocs();
  if(b.dataset.toggle){const n=b.dataset.toggle;if(S.tocs.some(t=>t.name===n))S.tocs=S.tocs.filter(t=>t.name!==n);else if(sv[n])useSaved(sv[n])}
  else{const n=b.dataset.delto;delete sv[n];storeTocs(sv);cloudDel(n);if(GAS)google.script.run.deleteToc(n);S.tocs=S.tocs.filter(t=>t.name!==n)}
  drawTocs();pickStation()});
// TOC for a station whose code is not in the TOC file name: the TOC whose track circuits appear in that station's relay names
const TRK=new WeakMap(),tocTrk=t=>TRK.get(t)||(TRK.set(t,[...new Set(t.routes.flatMap(r=>[...r.tracks,...r.overlap]).flatMap(x=>String(x).toUpperCase().split(/[^A-Z0-9_\/]+/)).filter(x=>x.length>=3&&/\d/.test(x)&&/[A-Z]/.test(x)&&!/^LC/.test(x)))]),TRK.get(t));
let cmKey='',cmMap={};
function contentMatch(evs){const c=evAll();if(!c||!evs.size)return {};const sv=savedTocs(),lib=[...new Map([...Object.values(sv),...S.tocs].map(t=>[t.name,t])).values()];
  const k=c.mk+'|'+lib.map(t=>t.name).sort().join('|');if(k===cmKey)return cmMap;
  const named=new Set(lib.map(t=>stnFromName(t.name,evs)).filter(x=>evs.has(x))),rel=new Map();
  for(const e of c.events){if(named.has(e.stn))continue;if(!rel.has(e.stn))rel.set(e.stn,new Set());rel.get(e.stn).add(String(e.el).toUpperCase())}
  const out={},used=new Set();
  for(const [st,set] of rel){const names=[...set];let best=null,bs=0;
    for(const t of lib){if(evs.has(stnFromName(t.name,evs))||used.has(t.name))continue;const tk=tocTrk(t);if(tk.length<3)continue;
      const hit=tk.filter(x=>names.some(n=>n.includes(x))).length,sc=hit/tk.length;if(hit>=3&&sc>=0.4&&sc>bs){bs=sc;best=t}}
    if(best){out[best.name]=st;used.add(best.name)}}
  cmKey=k;cmMap=out;return out}
function pickStation(want){
  if(S.logic&&S.logic.sheets){run();return} // the user's own logic sheet, not a TOC
  const evs=evStations(),cm=contentMatch(evs),sv=savedTocs();
  for(const [n,st] of Object.entries(cm))if(!S.tocs.some(t=>t.name===n)&&!S.tocs.some(t=>stnFromName(t.name,evs)===st||cm[t.name]===st)&&sv[n])useSaved(sv[n]);
  for(const t of S.tocs)t.station=evs.has(stnFromName(t.name,evs))?stnFromName(t.name,evs):cm[t.name]||stnFromName(t.name,evs);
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
drawTocs();setTimeout(drawSecs,0);
// ---- relays typed in by hand, kept per TOC (browser storage, and the "Manual relays" sheet inside Google Sheets)
const MAN={};const tocKey=()=>S.logic?String(S.logic.name).replace(/\.[^.]+$/,''):'';
function getManual(){const k=tocKey();if(!k)return {};if(!(k in MAN)){try{MAN[k]=JSON.parse(localStorage.getItem('svManual:'+k)||'{}')}catch(e){MAN[k]={}}
    if(GAS)google.script.run.withSuccessHandler(m=>{if(m&&typeof m==='object'&&Object.keys(m).length){MAN[k]={...MAN[k],...m};run()}}).loadManual(k)}
  return MAN[k]}
function putManual(m){const k=tocKey();MAN[k]=m;try{localStorage.setItem('svManual:'+k,JSON.stringify(m))}catch(e){}if(GAS)google.script.run.saveManual(k,m)}
// ---- TOC sections: a named group of saved TOCs (for example one Kavach section); the chosen section's TOCs are used for the IXL logs
// Inside the Claude artifact the browser storage may not last between visits, so TOCs and sections are also kept
// in the viewer's own private store (data/users/<id>), which only they can read.
let CL=null,clQ=Promise.resolve();
const clId=n=>{let h=5381;for(const ch of n)h=(h*33+ch.charCodeAt(0))>>>0;return 'toc-'+n.replace(/[^A-Za-z0-9_.~-]+/g,'_').replace(/^\.+/,'').slice(0,80)+'-'+h.toString(36)};
function cloudSync(){if(!CL)return;clQ=clQ.then(async()=>{const L=savedTocs();
  for(const [n,t] of Object.entries(L)){if(CL.have.has(n))continue;const json=JSON.stringify(t);if(json.length>250000)continue;
    try{await CL.col.doc(clId(n)).set({kind:'toc',name:n,json});CL.have.add(n)}catch(e){}}
  const sj=JSON.stringify(getSecs());if(sj!==CL.secs){try{await CL.col.doc('sections').set({kind:'secs',json:sj,cur:curSec()});CL.secs=sj}catch(e){}}}).catch(()=>{})}
function cloudDel(n){if(!CL||!CL.have.has(n))return;CL.have.delete(n);clQ=clQ.then(()=>CL.col.doc(clId(n)).delete()).catch(()=>{})}
(async()=>{if(!window.claude?.use)return;const [db,u]=await Promise.all([window.claude.use('db'),window.claude.use('user')]);if(!db||!u)return;
  const id=await u.id();if(!id)return;const col=db.collection('data/users/'+id),snap=await col.get();CL={col,have:new Set(),secs:''};let ch=false;
  const L=savedTocs(),G=getSecs();
  for(const d of snap.docs){const x=d.data()||{};try{
    if(x.kind==='toc'){CL.have.add(x.name);if(!L[x.name]){L[x.name]=JSON.parse(x.json);ch=true}}
    else if(x.kind==='secs'){CL.secs=x.json;const o=JSON.parse(x.json);for(const k in o)if(!G[k]){G[k]=o[k];ch=true}if(x.cur&&!curSec()){SEC=x.cur;ch=true}}}catch(e){}}
  if(ch){lsSet('svTocs',L);lsSet('svTocSecs',G);if(S.events)autoTocs();drawTocs();drawSecs();if(S.events)pickStation()}
  cloudSync()})().catch(()=>{});
function getSecs(){if(!SECS)SECS=lsGet('svTocSecs');return SECS}
function putSecs(o){SECS=o;lsSet('svTocSecs',o);idb.put('svTocSecs',JSON.stringify(o));cloudSync()}
let SEC=null;const curSec=()=>{if(SEC==null){try{SEC=localStorage.getItem('svTocSec')||''}catch(e){SEC=''}}return SEC};
function setSec(n){SEC=n;try{localStorage.setItem('svTocSec',n)}catch(e){}idb.put('svTocSec',n)}
// what browser storage lost (or never got) is brought back from IndexedDB
Promise.all([idb.get('svTocs'),idb.get('svTocSecs'),idb.get('svTocSec')]).then(([a,b,c])=>{let ch=false;
  try{const o=a?JSON.parse(a):{},L=savedTocs();for(const k in o)if(!L[k]){L[k]=o[k];ch=true}}catch(e){}
  try{const o=b?JSON.parse(b):{},G=getSecs();for(const k in o)if(!G[k]){G[k]=o[k];ch=true}}catch(e){}
  if(c&&!curSec()){SEC=c;ch=true}
  if(ch){if(S.events)autoTocs();drawTocs();drawSecs();if(S.events)pickStation()}});
// "auto": a section whose name is in the IXL file names, else the section covering most stations of the log
function activeSec(){const c=curSec(),secs=getSecs();if(c&&c!=='*auto'&&secs[c])return c;if(c!=='*auto'||!S.events)return '';
  const fn=String(S.events.name||'').toUpperCase().replace(/[^A-Z0-9]/g,''),evs=evStations(),sv=savedTocs();
  const byName=Object.keys(secs).filter(n=>{const k=n.toUpperCase().replace(/[^A-Z0-9]/g,'');return k&&fn.includes(k)}).sort((a,b)=>b.length-a.length)[0];if(byName)return byName;
  let best='',bn=0;for(const [n,list] of Object.entries(secs)){const k=list.filter(t=>sv[t]&&evs.has(stnFromName(t,evs))).length;if(k>bn){bn=k;best=n}}return best}
function drawSecs(){const box=$('#secs');if(!box)return;const secs=getSecs(),c=curSec(),act=activeSec(),names=Object.keys(secs).sort();
  box.innerHTML=`<label class="note" for="sec-pick">Section</label><select id="sec-pick" aria-label="TOC section"><option value="">All saved TOCs</option><option value="*auto"${c==='*auto'?' selected':''}>Auto (by IXL file name or stations)${c==='*auto'&&act?': '+esc(act):''}</option>${names.map(n=>`<option value="${esc(n)}"${c===n?' selected':''}>${esc(n)} (${secs[n].length} TOCs)</option>`).join('')}</select>
   <input type="text" id="sec-name" placeholder="New section name" aria-label="New section name" style="width:11em"><button type="button" id="sec-save" title="Save the TOCs now in use as a section">Save TOCs in use as section</button>${c&&c!=='*auto'?`<button type="button" id="sec-del" class="lk">Delete section</button>`:''}<span id="sec-st" class="note"></span>${(()=>{const sv=savedTocs(),m=act&&secs[act]?secs[act].filter(t=>!sv[t]&&!S.tocs.some(x=>x.name===t)):[];return m.length?`<span class="err" style="display:block">Section "${esc(act)}" needs these TOCs, which are not saved here. Add them again: ${m.map(esc).join(', ')}</span>`:''})()}${storeOk?'':'<span class="err" style="display:block">This browser did not let the TOCs be saved. They are used until the page is closed.</span>'}`}
// TOCs of the section in use replace the ones in use
// The section's TOC wins for its stations; TOCs of other stations are kept, and a section TOC that is
// not in this browser any more never removes the TOC in use.
function applySec(){const n=activeSec(),secs=getSecs(),sv=savedTocs();if(!n||!secs[n])return;const evs=evStations(),have=new Set(S.tocs.map(t=>t.name)),miss=[];
  const use=secs[n].filter(t=>{if(have.has(t)||sv[t])return true;miss.push(t);return false});
  for(const t of use)if(!have.has(t))useSaved(sv[t]);
  const mine=new Set(use),stOf=t=>stnFromName(t.name||t,evs),secSt=new Set(use.map(stOf));
  S.tocs=S.tocs.filter(t=>mine.has(t.name)||!secSt.has(stOf(t)));
}
document.addEventListener('change',e=>{if(e.target.id!=='sec-pick')return;setSec(e.target.value);if(!e.target.value){/* all saved TOCs: keep what is in use, add saved ones for the log */if(S.events)autoTocs()}else{applySec();if(S.events)autoTocs()}drawSecs();drawTocs();pickStation()});
document.addEventListener('click',e=>{const id=e.target.id;
  if(id==='sec-save'){const n=$('#sec-name').value.trim(),st=$('#sec-st');if(!n){st.textContent='Type a name first.';return}if(!S.tocs.length){st.textContent='No TOCs in use to save.';return}
    const o=savedTocs();for(const t of S.tocs)if(!o[t.name])o[t.name]=t;storeTocs(o);const secs=getSecs();secs[n]=S.tocs.map(t=>t.name);putSecs(secs);setSec(n);drawSecs();$('#sec-st').textContent=`Saved "${n}" with ${secs[n].length} TOCs.`}
  if(id==='sec-del'){const c=curSec(),secs=getSecs();delete secs[c];putSecs(secs);setSec('');drawSecs()}});
// ---- Save all: one Excel file per station; each results section on screen is one sheet
const SXN=[['prob','Problems'],['co','Calling-on'],['why','Why not set'],['rt','Each route'],['bl','Blank signals & points'],['nf','Relays not found'],['idle','Relays not operated'],['day','Each day']];
async function saveBlob(name,blob){if(dl){try{await dl.save({filename:name,data:blob});return true}catch(e){return e&&e.code==='declined'?false:null}}
  try{const u=URL.createObjectURL(blob),a=document.createElement('a');a.href=u;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),4000);return true}catch(e){return null}}
const cellV=t=>{t=t.replace(/[ \t]+\n/g,'\n').replace(/\n{2,}/g,'\n').trim();return /^-?\d+(\.\d+)?$/.test(t)&&t.length<15?+t:t};
function cellOf(td){const ins=[...td.querySelectorAll('input,select,textarea')],dsp=ins.map(i=>i.style.display);ins.forEach(i=>i.style.display='none');let t=td.innerText||'';ins.forEach((i,k)=>i.style.display=dsp[k]);
  for(const i of ins){if(i.tagName==='BUTTON')continue;const v=i.tagName==='SELECT'?(i.value?i.selectedOptions[0]?.textContent||'':''):i.value;if(v)t+=(t?' ':'')+v}return cellV(t)}
function sectionRows(sx){const out=[],gap=()=>{if(out.length&&out.at(-1).length)out.push([])};
  for(const el of sx.querySelectorAll('h3,h4,table,.bars>div,p')){if(el.tagName!=='TABLE'&&el.closest('table,h3,h4,.pills'))continue;if(el.tagName==='TABLE'&&el.parentElement.closest('table'))continue;
    if(el.tagName==='H3'||el.tagName==='H4'){gap();out.push([{h:el.innerText.replace(/\s+/g,' ').trim()}]);continue}
    if(el.tagName==='P'){const t=el.innerText.trim();if(t)out.push([t]);continue}
    if(el.parentElement.classList.contains('bars')){const k=el.querySelector('span'),v=el.querySelector('b');out.push([k?k.innerText.trim():'',v?v.innerText.trim():'']);continue}
    const hs=[...el.querySelectorAll(':scope>thead th')].map(x=>({b:x.innerText.replace(/\s+/g,' ').trim()}));if(hs.length)out.push(hs);
    for(const tr of el.querySelectorAll(':scope>tbody>tr')){if(tr.offsetParent===null&&tr.getClientRects().length===0)continue;out.push([...tr.children].map(cellOf))}
    out.push([])}
  while(out.length&&!out.at(-1).length)out.pop();return out}
function stationBook(st){const res=$('#results'),sheets=[];
  if(res.classList.contains('hidden'))return [['Summary',[[{h:'Station '+st}],[$('#warn').innerText.trim()||'Nothing to check for this station.']]]];
  const sum=[[{h:'Station '+st}],['TOC',S.logic?.name||''],['IXL files',S.events?.name||''],['Saved',new Date().toLocaleString()],[]];
  const h=res.querySelector('h2.finding');if(h)sum.push([{h:h.innerText.trim()}],[]);
  for(const f of res.querySelectorAll('.figs .fig'))sum.push([(t=>t.charAt(0).toUpperCase()+t.slice(1))(f.querySelector('span')?.innerText.trim()||''),cellV((f.querySelector('b')?.innerText||'').replace(/,/g,''))]);
  const sp=res.querySelector('.figs+p.note');if(sp)sum.push(['Log time span',sp.innerText.trim()]);
  const pills=res.querySelectorAll('.pills .pill');if(pills.length){sum.push([],[{b:'Problem type'},{b:'Count'}]);for(const p of pills){const n=p.querySelector('b');sum.push([p.innerText.replace(n?.innerText||'','').trim(),cellV((n?.innerText||'').replace(/,/g,''))])}}
  sheets.push(['Summary',sum]);
  for(const [k,label] of SXN){const sx=res.querySelector(`.sx[data-sx="${k}"]`);if(!sx)continue;
    const wasH=sx.hidden,closed=[...sx.querySelectorAll('details:not([open])')];sx.hidden=false;closed.forEach(d=>d.open=true);
    const rows=sectionRows(sx);sx.hidden=wasH;closed.forEach(d=>d.open=false);
    if(rows.length)sheets.push([label.replace(/[\\\/?*\[\]:]/g,' ').slice(0,31),[[{h:label+' · Station '+st}],[],...rows]])}
  return sheets}
async function saveAll(){if(!window.svXlsx)return;const st0=S.stn,evs=evStations(),say=t=>{const e=$('#all-st');if(e)e.textContent=t};
  const list=[...new Set([...S.tocs.map(t=>t.station),...evs])].filter(x=>!evs.size||evs.has(x));if(!list.length)return;
  const day=new Date().toISOString().slice(0,10),done=[],skip=[];
  for(let i=0;i<list.length;i++){const st=list[i];say(`Station ${st} (${i+1} of ${list.length})…`);await new Promise(r=>setTimeout(r,0));
    pickStation(st);const blob=window.svXlsx(stationBook(st));
    const ok=await saveBlob(`signal-verifier-${String(st).replace(/[^\w-]+/g,'_')}-${day}.xlsx`,blob);(ok?done:skip).push(st);
    if(!dl)await new Promise(r=>setTimeout(r,400))}
  if(S.stn!==st0)pickStation(st0);say(`Saved ${done.length} Excel file${done.length===1?'':'s'}${done.length?': '+done.join(', '):''}.${skip.length?' Not saved: '+skip.join(', ')+'.':''}`)}
document.addEventListener('click',e=>{if(e.target.id==='b-all')saveAll()});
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
  out.classList.add('hidden')}
const isMov=t=>t==='SOC'||t==='Movement at signal ON';
const TYPES=[
 ['SOC','Signal out of correspondence: loco movement over a route whose route set relay (RSR) was not picked up.',1],
 ['Movement at signal ON','Loco movement over a route that was set, but the entry signal was not taken OFF.',1],
 ['Signal OFF, route not set','Signal taken OFF while a route condition (point detection, track circuit, LC gate or signal) was not proved.',1],
 ['Not verified','Movement could not be checked: the signal has no relay in the data logger record, or the route has a single track circuit and the direction of movement is unknown.',0],
 ['Partly verified','Route set and movement correct, but some route conditions have no relay in the data logger record and were not checked.',0],
 ['Logger gap','Every failing relay shows a missed state change (the same state logged twice), so this is a data logger gap, not a fault.',0],
 ['Suspected track failure','Several track circuits of the route dropped in the same second, which a movement cannot cause.',0],
 ['Incomplete run','Movement entered the route but did not reach the last track circuit before the exit signal.',0]];
const wasTxt=w=>w==null?'unknown':w==='DROP'?'Drop':w==='PICKUP'?'PickUp':String(w).toLowerCase();
// conditions are shown by their relay name; only a condition with no relay in the log keeps its TOC wording
const tinTag=c=>c&&c.kind==='tin'?` (TIN ${c.tin})`:'';
const lab=c=>c.el?c.el+tinTag(c):(c.staticRel?c.staticRel+' (true values only)':c.want||c.text);
const when=u=>`${u.since?' '+u.since:u.imgAt?' (seen in true value '+u.imgAt+')':''}${u.back?`, ${wasTxt(u.c.need)} again ${u.back}`:u.repeat?', next entry repeats (log gap)':u.since||u.imgAt?`, no ${wasTxt(u.c.need)} again in log`:''}`;
const whenNC=u=>u.since||u.back?` (${u.since?`${wasTxt(u.c.need==='DROP'?'PICKUP':'DROP')} since ${u.since}`:''}${u.since&&u.back?', ':''}${u.back?`${wasTxt(u.c.need)} at ${u.back}`:`no ${wasTxt(u.c.need)} later in log`})`:'';
const tvWhen=x=>x.st==null?'':` ${x.since?x.since:'(before log start)'}${x.back?`, ${wasTxt(x.need)} again ${x.back}`:`, no ${wasTxt(x.need)} again in log`}`;
const unmetLine=u=>u.c.el?(u.was==='not OFF'?`${u.c.el}${tinTag(u.c)} no ${wasTxt(u.c.need)}`:`${u.c.el}${tinTag(u.c)} ${wasTxt(u.was)}${when(u)}`):`${lab(u.c)} ${u.was}`;
// the same relay can stand for several TOC conditions: list it once
const uniq=(a,k)=>{const s=new Set();return a.filter(x=>{const v=k(x);if(s.has(v))return false;s.add(v);return true})};
function renderKavach({routes,events,r,gaps=[]}){
  const multiDay=events.length&&events[0].time.slice(0,10)!==events.at(-1).time.slice(0,10),tt=t=>t?(multiDay?t:t.slice(-8)):'',day=t=>String(t).slice(0,10);
  const dur=ms=>{if(ms<60000)return Math.round(ms/1000)+" s";const m=Math.round(ms/60000);return m>=60?`${Math.floor(m/60)} h ${m%60} min`:`${m} min`};
  // rows within 10 minutes of a blank period in the log may be missing events
  const rOf=new Map(routes.map(L=>[`${L.entry} → ${L.exit}|${L.sno}`,L])),routeOf=v=>rOf.get(`${v.logic}|${v.sno}`),tinOpenOf=v=>(routeOf(v)||{}).tinOpen||[],isCO=v=>!!(routeOf(v)||{}).callon||/^C\d/.test(v.signal||'');
  const near=v=>gaps.find(g=>v.key>=g.a-600000&&v.key<=g.b+600000);
  const V=[...r.viol,...r.flick].sort((a,b)=>a.key-b.key||a.row-b.row),cnt={};for(const v of V)cnt[v.type]=(cnt[v.type]||0)+1;cnt['Verified']=routes.reduce((a,L)=>a+L.moves-L.movesUnv,0)-(cnt['SOC']||0)-(cnt['Movement at signal ON']||0);
  const nMove=r.viol.filter(v=>isMov(v.type)).length,nClr=r.viol.filter(v=>v.type==='Signal OFF, route not set').length,nClrMass=r.viol.filter(v=>v.type==='Signal OFF, route not set'&&v.note).length;
  const sets=routes.reduce((a,L)=>a+L.sets,0),moves=routes.reduce((a,L)=>a+L.moves,0),nNV=r.flick.filter(v=>v.type==='Not verified').length,nPV=r.flick.filter(v=>v.type==='Partly verified').length,setsUnv=routes.reduce((a,L)=>a+L.setsUnv,0);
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
  $('#results').innerHTML=`${gaps.length?`<div class="gapw" role="alert"><b>⚠ ${gaps.length} blank period${gaps.length>1?'s':''} in the log${S.stn?' for '+esc(S.stn):''}</b> (over 20 minutes with no relay rows). Nothing in these times is checked; if it was not a quiet period, a log file is missing.<ul>${gaps.map(g=>`<li><b>${esc(tt(g.at))}</b> to <b>${esc(tt(g.bt))}</b> · ${dur(g.b-g.a)}</li>`).join('')}</ul></div>`:''}${S.logic.inferred?`<div class="gapw" style="border-color:var(--sky);background:var(--card)"><b>No TOC for station ${esc(S.stn)}: secondary check.</b> Routes are taken from the route relays (…RSR) in the log: entry and exit from the relay name, route tracks from the tracks named after the entry signal, overlap from the first track named after the exit signal. Points and LC are not checked. Signal and point blanks are checked from the log alone. Add the TOC for a full check.</div>`:''}${S.stn?`<p class="note" style="margin:0 0 4px">Station <b>${esc(S.stn)}</b> · ${esc(S.logic.name)}</p>`:''}<h2 class="finding">${nMove?`${nMove} SOC: movement over a route that was not set`:(nNV+nPV?`No SOC found; ${nNV+nPV} of ${moves} movements could not be fully verified`:'No SOC: every movement was over a route that was set')}</h2>
  <div class="figs">
   <div class="fig"><b>${used.length}/${routes.length}</b><span>routes used</span></div>
   <div class="fig"><b>${events.filter(e=>!e.img).length.toLocaleString()}</b><span>relay events${events.some(e=>e.img)?` (+${events.filter(e=>e.img).length.toLocaleString()} true values)`:""}</span></div>
   <div class="fig"><b>${sets}</b><span>times logic set</span></div>
   <div class="fig"><b>${moves}</b><span>movements</span></div>
   <div class="fig${nMove?' bad':''}"><b>${nMove}</b><span>SOC</span></div>
   <div class="fig${nClr?' bad':''}"><b>${nClr}</b><span>signal OFF, route not set</span></div>
   ${gaps.length?`<div class="fig bad"><b>${gaps.length}</b><span>blank log periods</span></div>`:""}
  </div>
  <p class="note" style="margin:6px 0 0">${esc(span)}</p>
  <div class="row" style="margin-top:14px"><button type="button" id="b-all" title="One Excel file for each station, one sheet for each section">Save all stations (Excel)</button><span id="all-st" class="note"></span></div>
  <div class="row gasonly" style="margin-top:8px"><button class="pri" id="b-sheet">Save results to Google Sheet</button><span id="sheet-st" class="note"></span></div>
  <div class="row tfrow trbar" style="margin-top:12px"><span class="note">Time from</span><input type="datetime-local" step="1" id="tr-a" aria-label="From time" min="${esc(isoT(events[0]?.time))}" max="${esc(isoT(events.at(-1)?.time))}"><span class="note">to</span><input type="datetime-local" step="1" id="tr-b" aria-label="To time" min="${esc(isoT(events[0]?.time))}" max="${esc(isoT(events.at(-1)?.time))}"><button type="button" id="tr-x">Clear</button><span id="tr-st" class="note"></span></div>
  <nav class="sxbar" aria-label="Sections"><span class="note">Show:</span>${[['prob','Problems'],['co','Calling-on'],['why','Why not set'],['rt','Each route'],['bl','Blank signals & points'],['nf','Relays not found'],['idle','Relays not operated'],...(multiDay?[['day','Each day']]:[])].map(([k,l])=>`<button type="button" class="sxb" data-sxk="${k}">${l}</button>`).join('')}</nav>
  <div class="sx" data-sx="day">
  ${multiDay?(()=>{const days=[...new Set(events.map(e=>day(e.time)))],ev=new Map(),st=new Map();for(const e of events)if(!e.img)ev.set(day(e.time),(ev.get(day(e.time))||0)+1);for(const L of routes)for(const k of L.setLog||[]){const d=fmtTime(k).slice(0,10);st.set(d,(st.get(d)||0)+1)}
    const c=(d,t)=>V.filter(v=>day(v.time)===d&&v.type===t).length;
    return `<h3 style="margin:22px 0 8px;font-size:20px">Each day</h3><div class="scroll"><table><thead><tr><th>Day</th><th>Relay events</th><th>Logic set</th><th>SOC</th><th>Signal OFF, route not set</th><th>Not verified</th><th>Blank log periods</th></tr></thead><tbody>${days.map(d=>`<tr><td><b>${d}</b></td><td>${(ev.get(d)||0).toLocaleString()}</td><td>${st.get(d)||0}</td><td>${(c(d,'SOC')+c(d,'Movement at signal ON'))?`<span class="tag m">${(c(d,'SOC')+c(d,'Movement at signal ON'))}</span>`:0}</td><td>${c(d,'Signal OFF, route not set')?`<span class="tag m">${c(d,'Signal OFF, route not set')}</span>`:0}</td><td>${c(d,'Not verified')}</td><td>${gaps.filter(g=>day(g.at)===d||day(g.bt)===d).length}</td></tr>`).join('')}</tbody></table></div>`})():''}
  </div>
  <div class="sx" data-sx="prob">
  <h3 style="margin:26px 0 8px;font-size:20px">Problems found <span class="note" style="font:400 14px Inter,system-ui">click the types to show or hide them</span></h3>
  <div class="pills">${[['Verified','Route set and every condition checked and correct.',2],...TYPES].filter(([t])=>t!=='Movement at signal ON'||cnt[t]).map(([t,d,f])=>`${f===2?`<span class="pill ok" title="${esc(d)}"><b>${(cnt[t]||0).toLocaleString()}</b>${esc(t)}</span>`:`<button type="button" class="pill${f===1?' f':''}" data-t="${esc(t)}" title="${esc(d)}: click to show or hide"><b>${(cnt[t]||0).toLocaleString()}</b>${esc(t)}</button>`}`).join('')}</div>
  ${V.length?`<div class="row" style="margin-bottom:8px"><input type="text" id="q" placeholder="Filter by signal, route, relay or condition" aria-label="Filter" style="flex:1 1 220px">${multiDay?`<select id="qd" aria-label="Day"><option value="">All days (${[...new Set(events.map(e=>day(e.time)))].length})</option>${[...new Set(events.map(e=>day(e.time)))].map(d=>{const f=V.filter(v=>day(v.time)===d&&(isMov(v.type)||v.type==='Signal OFF, route not set')).length;return `<option value="${d}">${d} · ${f} fault${f===1?'':'s'}</option>`}).join('')}</select>`:''}<label class="chips" style="display:flex"><label title="Signal OFF faults where 4 or more signals were taken OFF in the same second (power supply or data logger event)"><input type="checkbox" id="qm" checked>Hide simultaneous events</label></label><button id="b-copy">Copy table</button><button id="b-csv">Download CSV</button><span id="copied" class="note"></span></div>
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
  <div class="scroll"><table class="stack" id="rt"><thead><tr><th>S.No</th><th>Route</th><th title="Signal taken OFF with every condition proved">Logic true</th><th>Signal OFF</th><th>Movements</th><th title="Signal off or train moved with a condition false">Logic false</th><th>Not set because</th><th>Signal blank</th><th>Checked</th><th>Conditions</th></tr></thead><tbody></tbody></table></div>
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
  let drawR=()=>{const w=$('#qa').value,isU=L=>!!(L.clears||L.moves);$('#rt tbody').innerHTML=routes.filter(L=>w==='a'||(w==='u'?isU(L):!isU(L)&&!L.callon)).map(L=>`<tr><td>${esc(L.sno)}</td><td><b>${esc(L.entry)} → ${esc(L.exit)}</b><br><span class="note">${esc(L.line)}</span>${L.timeline.length?`<details class="tl"><summary>Timeline (${L.timeline.length})</summary><ol>${L.timeline.map(t=>`<li class="${/route not set|INPUT FAILED|already wrong/.test(t.ev)?'bad':/normal|logger gap/.test(t.ev)?'':'ok'}"><b>${esc(tt(t.time))}</b> ${esc(t.ev)}<br><span class="note">${esc(t.info)}</span></li>`).join('')}</ol></details>`:''}</td><td><div class="row" style="flex-wrap:nowrap"><span style="width:2.5em">${L.sets}</span><div class="bar" style="flex:1"><i style="width:${L.sets/maxS*100}%"></i></div></div></td><td>${L.clears}</td><td>${L.moves}${L.movesUnv?`<br><span class="note">${L.movesUnv} not fully verified</span>`:''}${L.partial?`<br><span class="note">+${L.partial} incomplete</span>`:''}</td><td>${L.viol?`<span class="tag m">${L.viol}</span>`:'0'}</td><td class="why">${L.why&&L.why.length?L.why.map(w=>`<div><b>${w.pct}%</b> ${esc(w.el)}</div>`).join(''):'—'}</td><td>${(()=>{const n=(r.blanks||[]).filter(x=>x.kind==='signal'&&x.sig===L.sig).length;return n?`<span class="tag m">${n}</span>`:'0'})()}</td><td>${!L.clr?'<span class="tag n">Signal not in log</span>':L.skipped.length?`<span class="tag n">Partly: ${L.skipped.length} not in log</span>`:'<span class="tag">Fully</span>'}</td><td class="note">${condTxt(L)}</td></tr>`).join('')};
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
  const sel=new Set(JSON.parse(localStorage.getItem('svTypes2')||'["SOC","Movement at signal ON","Signal OFF, route not set"]'));
  const syncP=()=>document.querySelectorAll('.pill[data-t]').forEach(x=>{const on=sel.has(x.dataset.t);x.classList.toggle('on',on);x.setAttribute('aria-pressed',on)});
  document.querySelectorAll('.pill[data-t]').forEach(b=>b.addEventListener('click',()=>{const t=b.dataset.t;sel.has(t)?sel.delete(t):sel.add(t);try{localStorage.setItem('svTypes2',JSON.stringify([...sel]))}catch(e){}syncP();draw()}));syncP();
  const draw=()=>{const q=norm($('#q').value),hm=$('#qm').checked;
    const qd=$('#qd')?.value||'';
    const rows=V.filter(v=>(!qd||day(v.time)===qd)&&inT(v.time)&&sel.has(v.type)&&!(hm&&v.type==='Signal OFF, route not set'&&v.note)&&(!q||norm([v.signal,v.logic,v.how,...v.unmet.map(u=>u.c.text)].join(' ')).includes(q)));
    const rowH=v=>`<tr><td class="t">${esc(tt(v.time))}</td><td><b>${esc(v.logic)}</b><br><span class="note">S.No ${esc(v.sno)}</span></td><td><span class="tag ${isMov(v.type)||v.type==='Signal OFF, route not set'?'m':'n'}">${esc(v.type)}</span><br><span class="note">${esc(v.how)}</span><br><span class="note" title="Log row">${esc(rowLabel(v.row))}</span>${near(v)?`<br><span class="tag gp">near blank log ${esc(tt(near(v).at))}–${esc(tt(near(v).bt))}</span>`:''}</td><td>${v.lastSet!==undefined?`<div class="ns">Not set from <b class="x">${esc(tt(v.notSet)||'log start')}</b> → set again <b class="o">${esc(tt(v.setAgain)||'not in log')}</b>${v.lastSet?` <span class="note">(last set ${esc(tt(v.lastSet))})</span>`:''}</div>`:v.rsrUp?`<div class="ns">Route relay up from <b class="o">${esc(tt(v.rsrUp))}</b> <span class="note">(route was set)</span></div>`:v.rsr?`<div class="ns">Route relay down from <b class="x">${esc(tt(v.rsrDn)||'log start')}</b> → up again <b class="o">${esc(tt(v.rsrNext)||'not in log')}</b></div>`:''}${(v.type==='Signal OFF, route not set'||isMov(v.type))&&!v.unmet.some(u=>!u.secondary&&u.c.el&&u.was!=='not in log')?`<div class="ns"><b class="x">Cause not found in the log</b> <span class="note">no input relay was wrong; the route relay dropping is only a result${v.unmet.some(u=>u.was==='not in log'||u.was&&String(u.was).startsWith('only'))?', and some inputs are not in the log':''}</span></div>`:''}${v.unmet.length?`<ul class="un">${uniq(v.unmet,u=>u.c.el||u.c.text).map(u=>`<li${u.secondary?' class="note"':''}>${u.c.el?`<b>${esc(u.c.el)}</b>${u.c.tin?` <span class="note">(TIN ${esc(u.c.tin)})</span>`:''} <em>${esc(u.was==='not OFF'?'no '+wasTxt(u.c.need):wasTxt(u.was))}</em><span class="note">${esc(u.was==='not OFF'?whenNC(u):when(u))}</span>`:`<b>${esc(lab(u.c))}</b> <em>${esc(u.was)}</em>`}${u.secondary?' <span class="note">(result, not cause)</span>':''}</li>`).join('')}</ul>`:''}${tinOpenOf(v).length?`<div class="note">TINs not checked (no relay given): ${esc(tinOpenOf(v).join(', '))}</div>`:''}${v.note?`<div class="note">${esc(v.note)}</div>`:''}${v.vals&&v.vals.length?(()=>{const all=uniq(v.vals,x=>x.el),vv=all.filter(x=>!x.result),rr=all.filter(x=>x.result);return `<details class="tv"><summary>True values (${vv.filter(x=>x.ok).length} true, ${vv.filter(x=>!x.ok).length} false)</summary><ul>${vv.map(x=>`<li class="${x.ok?'ok':'bad'}">${x.ok?'✓':'✗'} <b>${esc(x.el)}</b>${x.tin?` <span class="note">(TIN ${esc(x.tin)})</span>`:''} ${esc(wasTxt(x.st))}${x.sig?' <span class="note">(signal)</span>':''}${!x.ok?`<span class="note">${esc(tvWhen(x))}</span>`:''}</li>`).join('')}${rr.map(x=>`<li class="note">· ${esc(x.el)} ${esc(wasTxt(x.st))} (route relay: result, not a cause)</li>`).join('')}${tinOpenOf(v).map(t=>`<li class="note">· TIN ${esc(t)}: no relay given, not checked</li>`).join('')}</ul></details>`})():''}</td></tr>`;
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

const NLAB={signal:'Signal name in the log',red:'Signal at red',callon:'Calling-on signal OFF',route:'Route set relay',pointN:'Point normal',pointR:'Point reverse',track:'Track clear (proving relay)',lc:'LC gate closed'};
function getNaming(){const o={};for(const k in NAMING_DEFAULT){const el=$('#nm-'+k);o[k]=(el&&el.value.trim())||NAMING_DEFAULT[k]}return o}
function drawNaming(vals){$('#naming').innerHTML=Object.keys(NAMING_DEFAULT).map(k=>`<div><label for="nm-${k}">${NLAB[k]}</label><input type="text" id="nm-${k}" value="${esc(vals[k]??NAMING_DEFAULT[k])}" spellcheck="false" style="width:100%;font-family:ui-monospace,monospace;font-size:15px"></div>`).join('')}
{let saved={};try{saved=JSON.parse(localStorage.getItem('svNaming')||'{}')}catch(e){}drawNaming(saved)}
$('#b-nreset').addEventListener('click',()=>{try{localStorage.removeItem('svNaming')}catch(e){}drawNaming({});if(GAS)google.script.run.saveNaming(null);run()});
// inside the Google Sheets app: naming rules live in the spreadsheet so they follow the TOC, not the browser
if(GAS){document.body.classList.add('gas');google.script.run.withSuccessHandler(n=>{if(n&&typeof n==='object'){drawNaming(n);run()}}).loadNaming()}
