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
    const how=L.callon?`${L.clr} PickUp (calling-on taken OFF)`:`${L.clr} Drop (signal taken OFF)${aspect(L.sig)?', showing '+aspect(L.sig):''}`;
    if(!best.u.length){L.timeline.push({key:q.e.key,time:q.e.time,ev:'Logic set',info:`${L.clr} ${L.callon?'PickUp':'Drop'}: every input correct`});L.sets++;(L.setLog||(L.setLog=[])).push(q.e.key);if(L.skipped.length)L.setsUnv++;return}
    L.timeline.push({key:q.e.key,time:q.e.time,ev:'Signal taken OFF, route not set',info:best.u.filter(u=>u.c.kind!=='route').map(u=>`${u.c.el} ${u.was==='DROP'?'Drop':u.was==='PICKUP'?'PickUp':u.was}`).join(', ')||'route relay down'});
    L.viol++;viol.push({type:'Signal OFF, route not set',time:q.e.time,key:q.e.key,row:q.e.row,signal:L.entry,logic:`${L.entry} → ${L.exit}`,sno:L.sno,how,others:q.cands.length-1,vals:snap(L),unmet:[...best.u,...skippedTxt(L)],note:massN.get(q.e.key)>=4?`${massN.get(q.e.key)} signals taken OFF in the same second: probable power supply, lamp or data logger event, not route setting`:''})};
  const trkN=new Map();for(const e of events){if(e.img)continue;if(byClr.has(e.el)&&byClr.get(e.el).some(li=>routes[li].offSt===e.st))massN.set(e.key,(massN.get(e.key)||0)+1);if(e.st==='DROP'&&byEntryTrk.has(e.el))trkN.set(e.key,(trkN.get(e.key)||0)+1)}
  const trackers=[];
  const finish=(tr,c,end)=>{trackers.splice(trackers.indexOf(tr),1);const L=routes[c.li],path=L.trk.join(' → '),e=tr.e;
    const base={time:e.time,key:e.key,row:e.row,signal:L.entry,logic:`${L.entry} → ${L.exit}`,sno:L.sno,others:tr.cands.length-1,how:L.trk.length>1&&end?`Train ran ${path}, ${hms(e.time)} to ${hms(end.time)}`:`${e.el} Drop (movement entered route)`};
    if(!end){L.partial++;flick.push({...base,type:'Incomplete run',how:`${e.el} Drop, movement did not reach ${L.trk.at(-1)}`,others:0,unmet:[],note:'Movement stopped short of the exit signal.'});return}
    L.moves++;
    if(!L.clr){L.movesUnv++;flick.push({...base,type:'Not verified',unmet:[{c:{text:`${L.callon?'Calling-on':'Signal'} ${L.entry} relay`},was:'not in log'},...skippedTxt(L)],note:'Signal has no relay in the log.'});return}
    if(!c.ok&&c.dir==='unknown'){L.movesUnv++;flick.push({...base,type:'Not verified',vals:c.vals,unmet:[{c:{text:`Signal ${L.entry} OFF for this route`,el:L.clr,need:L.offSt,sig:true},was:'not OFF'},...c.u,...skippedTxt(L)],note:'Single track circuit route: direction of movement unknown.'});return}
    if(c.ok){if(L.skipped.length){L.movesUnv++;flick.push({...base,type:'Partly verified',unmet:skippedTxt(L),note:'Route was set; these conditions are not in the log.'})}return}
    L.viol++;L.timeline.push({key:e.key,time:e.time,ev:'SOC: movement, route not set',info:base.how});
    viol.push({...base,type:!L.rsr||c.u.some(u=>u.c.kind==='route')?'SOC':'Movement at signal ON',vals:c.vals,unmet:[{c:{text:`${L.callon?'Calling-on':'Signal'} ${L.entry} OFF for this route`,el:L.clr,need:L.offSt,sig:true},was:'not OFF'},...c.u,...skippedTxt(L)],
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
          if(same.length){const L=routes[cands[0]];flick.push({type:'Suspected track failure',time:e.time,key:e.key,row:e.row,signal:L.entry,logic:`${L.entry} → ${L.exit}`,sno:L.sno,how:`${e.el} Drop together with ${[...new Set(same)].join(', ')}`,others:0,unmet:[],note:'Several tracks dropped in the same second.'})}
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
    for(const u of v.unmet){const c=u.c;if(!c.el||u.was==='not in log'||u.was==='not OFF')continue;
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
    if(inputs&&gap===inputs){v.type='Logger gap';for(const t of L.timeline)if(t.key===v.key&&/not set/.test(t.ev)){t.ev=t.ev.replace('route not set','data logger gap (not a fault)');t.info+=' — a change of this relay is missing from the log'}v.note=(v.note?v.note+' ':'')+'A relay change is missing from the log.';L.viol--;gaps.push(v)}}
  for(const g of gaps){viol.splice(viol.indexOf(g),1);flick.push(g)}
  // other rows: use the route relay (…RSR) to tell whether the route was set at the time
  // when each wrong relay last changed to the wrong state, and when it came back: for every row and its true values
  {const tim=(el,need,key)=>{const h=hist.get(el)||[];let since=null,back=null;for(const x of h){if(x.key<=key){since=x.st!==need?(since??x.key):null;continue}if(x.st===need){back=x.key;break}}return {since:since!=null?fmt(since):null,back:back!=null?fmt(back):null}};
    for(const v of [...viol,...flick]){for(const u of v.unmet||[]){const c=u.c;if(!c.el||u.since!==undefined||u.was==='not in log'||String(u.was||'').startsWith('only'))continue;const t=tim(c.el,c.need,v.key);u.since=t.since;u.back=t.back}
      for(const x of v.vals||[])if(!x.ok){const t=tim(x.el,x.need,v.key);x.since=t.since;x.back=t.back}}}
  for(const v of flick){if(v.lastSet!==undefined||v.type==='Suspected track failure')continue;const L=routes.find(x=>`${x.entry} → ${x.exit}`===v.logic&&x.sno===v.sno);const rsr=L&&L.conds.find(c=>c.kind==='route')?.el;if(!rsr)continue;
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
    else if(red&&!(ops.get(red)?.dn))push('Signal aspects',`${name} (OFF)`,red,'red relay never dropped: signal never taken OFF');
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
