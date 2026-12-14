/* ---------- Relay matcher module: Kavach relay names to railway (DL report) relay names, and pickup/drop time comparison with the IXL log ---------- */
(()=>{
const rnorm=s=>String(s).toUpperCase().replace(/[^A-Z0-9]/g,'');
const COPY=/(\.L\d|\.J|_F|_K|_J|_M|\.INT|_INT)$/i;
const OPP={UP:'DOWN',DOWN:'UP'};
const rx=s=>s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');

// ---------- times ----------
const XL0=Date.UTC(1899,11,30);
const tDL=s=>{if(typeof s=='number')return Math.round(XL0+s*864e5);const m=String(s).match(/(\d+)\/(\d+)\/(\d+)\s+(\d+):(\d+):(\d+)(?:[:.](\d+))?/);return m?Date.UTC(+m[3],+m[1]-1,+m[2],+m[4],+m[5],+m[6],m[7]?+(m[7]+'00').slice(0,3):0):NaN};
const tIX=(d,t)=>{let ms;
 if(typeof d=='number')ms=Math.floor(d-25569)*864e5;
 else{const s=String(d).trim();let m=s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if(m)ms=Date.UTC(+m[1],+m[2]-1,+m[3]);else{m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);if(!m)return NaN;ms=Date.UTC(+m[3],+m[1]-1,+m[2])}}
 if(typeof t=='number')ms+=Math.round((t%1)*864e5);
 else{const m=String(t).trim().match(/(\d+):(\d+):(\d+)/);if(!m)return NaN;ms+=((+m[1])*3600+(+m[2])*60+(+m[3]))*1000}
 return ms};
const iso=ms=>{const f=ms%1000;return new Date(ms).toISOString().slice(0,19)+(f?'.'+String(f).padStart(3,'0')+'000':'')};
const evType=x=>{const s=String(x).trim().toUpperCase().replace(/\s+/g,'');return s=='UP'||s=='PICKUP'?'UP':s=='DOWN'||s=='DROP'?'DOWN':null};
const lb=(a,t)=>{let lo=0,hi=a.length;while(lo<hi){const m=(lo+hi)>>1;if(a[m]<t)lo=m+1;else hi=m}return lo};
const lbG=(a,t)=>{let lo=0,hi=a.length;while(lo<hi){const m=(lo+hi)>>1;if(a[m][0]<t)lo=m+1;else hi=m}return lo};
const nearest=(a,t)=>{const i=lb(a,t);if(i==0)return a[0];if(i==a.length)return a[i-1];return t-a[i-1]<=a[i]-t?a[i-1]:a[i]};

// ---------- reading the three files ----------
const hdr=(rows,name)=>{for(let i=0;i<Math.min(rows.length,40);i++){const j=(rows[i]||[]).findIndex(c=>String(c).trim().toUpperCase()==name);if(j>=0)return[i,j]}return null};
function classify(rows){
 if(hdr(rows,'RELAY NAME')&&hdr(rows,'STATUS'))return'ix';
 if(hdr(rows,'SIGNAL NAME'))return'dl';
 const h=rows[0]&&rows[0].map(c=>String(c).toUpperCase());
 if(h&&h.some(c=>c.includes('KAVACH')))return'tpl';
 return null}
function addEv(map,name,ty,t,stn){let e=map.get(name);if(!e){e={UP:[],DOWN:[],stn:stn||''};map.set(name,e)}e[ty].push(t)}
function finish(map){const g={UP:[],DOWN:[]},by=new Map();let min=Infinity,max=-Infinity;
 map.forEach((e,n)=>{e.UP.sort((a,b)=>a-b);e.DOWN.sort((a,b)=>a-b);
  for(const t of e.UP)g.UP.push([t,n]);for(const t of e.DOWN)g.DOWN.push([t,n]);
  const k=rnorm(n);if(!by.has(k))by.set(k,{n,e});
  for(const ty of ['UP','DOWN'])if(e[ty].length){min=Math.min(min,e[ty][0]);max=Math.max(max,e[ty][e[ty].length-1])}});
 g.UP.sort((a,b)=>a[0]-b[0]);g.DOWN.sort((a,b)=>a[0]-b[0]);return{g,by,min,max}}
// several files of one kind are joined
function buildDL(parts){const map=new Map();let n=0,files=[];
 for(const {rows,file} of parts){files.push(file);const [hi,col]=hdr(rows,'SIGNAL NAME'),hs=hdr(rows,'SIGNAL STATUS'),ht=hdr(rows,'SIGNAL TIME'),hn=hdr(rows,'STATION NAME');
  const cs=hs?hs[1]:col+1,ct=ht?ht[1]:col+2,cn=hn?hn[1]:-1;
  for(let i=hi+1;i<rows.length;i++){const r=rows[i];if(!r)continue;const nm=String(r[col]??'').trim();if(!nm)continue;
   const ty=evType(r[cs]);if(!ty)continue;const t=tDL(r[ct]);if(isNaN(t))continue;addEv(map,nm,ty,t,cn>=0?String(r[cn]).trim():'');n++}}
 return{kind:'dl',file:files.join(', '),map,n,...finish(map)}}
function buildIX(parts){const map=new Map(),seen=new Set();let n=0,img=0,files=[];
 for(const {rows,file} of parts){files.push(file);const [hi,cr]=hdr(rows,'RELAY NAME'),cs=hdr(rows,'STATUS')[1],cd=(hdr(rows,'DATE')||[0,0])[1],ct=(hdr(rows,'TIME')||[0,1])[1],cim=(hdr(rows,'IS IMAGE')||[0,-1])[1];
  for(let i=hi+1;i<rows.length;i++){const r=rows[i];if(!r)continue;const nm=String(r[cr]??'').trim();if(!nm)continue;
   // "Is Image" = True rows repeat the last state (hourly snapshot): not a real pickup or drop
   if(cim>=0&&/^true$/i.test(String(r[cim]).trim())){img++;continue}
   const ty=evType(r[cs]);if(!ty)continue;const t=tIX(r[cd],r[ct]);if(isNaN(t))continue;
   const k=nm+'|'+ty+'|'+t;if(seen.has(k))continue;seen.add(k);addEv(map,nm,ty,t,'');n++}}
 return{kind:'ix',file:files.join(', '),map,n,img,...finish(map)}}
function buildTpl(rows,file){
 const h=rows[0].map(c=>String(c).trim().toUpperCase());let ki=h.findIndex(c=>c.includes('KAVACH'));if(ki<0)ki=1;
 const ai=h.findIndex(c=>c.includes('RAILWAY')),pre=new Map(),kav=[];
 rows.slice(1).forEach(r=>{if(!r)return;const k=String(r[ki]||'').trim();if(!k)return;kav.push(k);const a=ai>=0?String(r[ai]||'').trim():'';if(a)pre.set(k.toUpperCase(),a)});
 return{kind:'tpl',file,kav,pre}}

// ---------- name search: built-in rules ----------
const BUILTIN=`skip ^(SPARE\\d*|SSOS_.*|OFC_.*|LC_P.*)$
^117/118NWKR$ => 117/118NWKP2R
^(\\d+)([NR])WKR$ => $1$2WKLR, $1$2WKPR, $1$2WKP1R, $1$2WCPR, $1$2WCR, $1$2DKR, $1$2DKR1, $1$2WR
^(\\d+)/(\\d+)([NR])WKR$ => $1/$2$3WKLR, $1/$2$3WKPR, $1/$2$3WKP1R, $1/$2$3WCPR, $1/$2$3WCR, $1/$2$3DKR, $1/$2$3DKR1, $1/$2$3WR
^S?(\\d+)DECR$ => $1DECR, $1DR, SH$1DR
^S?(\\d+)HHECR$ => $1HHECR, $1HHR, SH$1HHR
^S?(\\d+)HECR$ => $1HECR, $1HR, SH$1HR
^S?(\\d+)RECR$ => $1RECR, $1GNR, SH$1GNR
^S?(\\d+)TUECR(_[SJ])?$ => $1TUECR
^S?(\\d+)UECR(_[SJ])?$ => $1UECR, $1UCR, SH$1UCR, $1_UECBPR
^S?(\\d+)AECR$ => S$1AURR, $1AURR
^C(\\d+)HECR$ => C$1HR
^CO(\\d+)HECR$ => C$1HECR, C$1HR
^(AM\\d+)HECR$ => $1_HECR, $1_HR
^AMG(\\d+)HECR$ => AM$1_HECR, AM$1_HR
^A?(\\d+[A-C]?T)/A?AXTPR$ => $1BXT, $1AXT, $1AXTDAC, $1AXT(A), $1AXT(B), /^$1\\s?TP\\d?R$/, $1CPR
^A?(\\d+A?)AXT//AXTPR$ => $1TBXT, $1AXT, $1TAXT, $1AXTDAC, $1AXT(A), $1TAXT(A), $1AXT(B), /^$1T?\\s?TP\\d?R$/, $1TCPR
^(\\d+A?)TPR$ => $1TPPR
^([A-Z]+\\d?T\\d)TPR$ => $1PR
^(A\\d+X?)/(A\\d+X?)_([AB])TPR$ => JL-$1/$2($3) TPR, JL-$1/$2$3TPR, JL-$1/$2$3TR, $1/$2$3TPR, S_$1/$2$3TPR
^A(\\d+X?)/(A\\d+X?)_([AB])TPR$ => JL-B$1/$2($3) TPR, JL-B$1/$2$3TPR
^A(\\d+)/(\\d+)_([AB])TPR$ => JL-$3$1/$2$3TPR, JL-A$1/$2$3TPR, JL-$3A$1/$2$3TPR, DJA A$1/$2$3TPR, /^JL-\\s?$3\\s?$1\\/$2\\s?$3TPR1?$/, /^JL-\\s?$3\\s?$1\\/$2\\s?$3TPPR$/, JL-$3$1/$2$3TR
^A(\\d+)_([AB])TPR$ => JL-$2$1$2TPR, JL-$2$1$2TPR-EI RACK, JL-A$1$2TPR-EI RACK
^([DU])[NP]_DSP_([A-Z0-9]+)_([A-Z0-9]+)$ => /^(?:$2[_\\-\\s]$3|$3[_\\-\\s]$2)[_\\-\\s]$1[DR][_\\-\\s]DO[_\\-\\s]DSPR$/
^DMOT(\\d)TPR$ => DMOT$1PR, DMO$1PR, DMO$1TP
^S_(A\\d+)/(\\d+)_([AB])TPR$ => JL-S-$1-A$2$3TPR
^(\\d+)([NR])WKR$ => /^(\\([A-Z]\\d+\\))?\\s*$1\\s*$2WKR$/`;
const BI=(()=>{const rules=[],skips=[];BUILTIN.split('\n').forEach(l=>{l=l.trim();if(!l)return;
 if(/^skip\s/.test(l)){skips.push(new RegExp(l.replace(/^skip\s+/,''),'i'));return}
 const j=l.indexOf('=>');rules.push({re:new RegExp(l.slice(0,j).trim(),'i'),c:l.slice(j+2).split(',').map(x=>x.trim()).filter(Boolean)})});return{rules,skips}})();

const DEFAULT_SIMPLE=`# One rule per line. Lines starting with # are switched off.
#   a or b      if a number has no "a" signal, use "b"     (hecr or hbpr)
#   ignore k    also try the name with k removed             (ignore x)
#   a = b       try the name with a replaced by b first      (wkr = wk1r)
#   skip text   leave Kavach names that start with text      (skip spare)
hecr or hbpr
ignore x
ignore z
wkr = wk1r
skip spare`;
// rules are parsed and their regular expressions built once per rules text
const srCache=new Map();
function parseSimple(text){text=String(text);if(srCache.has(text))return srCache.get(text);
 const R={or:[],ignore:[],alias:[],skip:[],errs:[],key:text};
 text.split('\n').forEach((raw,i)=>{const l=raw.trim();if(!l||l[0]=='#')return;let m;
  if(m=l.match(/^ignore\s+(\S+)$/i))R.ignore.push(m[1].toUpperCase());
  else if(m=l.match(/^skip\s+(\S+)$/i))R.skip.push(m[1].toUpperCase());
  else if(m=l.match(/^(\S+)\s+or\s+(\S+)$/i))R.or.push({a:m[1].toUpperCase().replace(/[^A-Z0-9]/g,''),b:m[2].toUpperCase().replace(/[^A-Z0-9]/g,'')});
  else if(m=l.match(/^(.+?)\s*=\s*(.+)$/))R.alias.push([m[1].trim(),m[2].trim()]);
  else R.errs.push('Line '+(i+1)+': write  a or b,  ignore k,  a = b  or  skip text')});
 R.aliasRe=R.alias.map(([x,y])=>[new RegExp(rx(x),'gi'),y.toUpperCase()]);R.ignoreRe=R.ignore.map(t=>new RegExp(rx(t),'gi'));
 R.orRe=R.or.map(r=>({...r,re:kindRe(r.a)}));
 srCache.set(text,R);return R}

// kind of relay, from the name: EC signal relay, TR track relay, WK point relay, LX level crossing, DSP block relay
const famDL=n=>{const u=String(n).toUpperCase().replace(/\s+/g,'');
 if(/DSPR|DSR$/.test(u))return'DSP';if(/LXKPR|LXRPR|LXNLR|LXKR|ESRR/.test(u))return'LX';
 if(/ECR|ECPR|ECBPR|BPR|AURR/.test(u)||/^(SH)?\d+(HHR|HR|DR|GNR|UCR)$/.test(u)||/^C\d+HR$/.test(u)||/^AM\d+_H/.test(u))return'EC';
 if(/WK|WCPR|WCR|DKR|WLR/.test(u))return'WK';
 if(/TPR|TPPR|TP\dR|TCPR|AXT|BXT|T\dPR$|TR$/.test(u))return'TR';
 return''};
const famK=k=>{const u=String(k).toUpperCase();if(/DSP/.test(u))return'DSP';if(/LXKPR|LXRPR|LXNLR|LXKR|ESRR/.test(u))return'LX';if(/ECR/.test(u))return'EC';if(/WKR/.test(u))return'WK';if(/TPR|AXT/.test(u))return'TR';return''};
const coreKey=n=>{const m=rnorm(n).replace(/TPPR/g,'TPR').match(/^(.*?(?:ECR|TPR))/);return m?m[1]:null};
function makeCtx(allNames){const all=new Set(allNames),names=[...all].filter(n=>!COPY.test(n)),set=new Set(names),by=new Map(),core=new Map(),sig=[],sigN=new Map();
 names.forEach(n=>{const k=rnorm(n);(by.get(k)||by.set(k,[]).get(k)).push(n);const c=coreKey(n);if(c)(core.get(c)||core.set(c,[]).get(c)).push(n);
  const y=n.toUpperCase().replace(/[\s\-_.]+/g,''),m=y.match(/^([A-Z]*)(\d+)(.*)$/);
  if(m&&!/\((U|C)\)/.test(m[3])){const s={x:n,p:m[1],n:m[2],r:m[3],k:/^(HHD|HH|D|H|R|U)EC/.test(m[3])?'EC':'OT'};sig.push(s);(sigN.get(s.n)||sigN.set(s.n,[]).get(s.n)).push(s)}});
 // lookups and name results are remembered: the same name is never searched twice
 return{names,set,all,by,core,sig,sigN,lk:new Map(),rc:new Map(),fam:new Map()}}
const numOf=s=>(s.match(/\d+/g)||[]).join('-'),preOf=s=>s.replace(/\d.*$/,'').replace(/[^A-Za-z]/g,'').toUpperCase();
function lookup(ctx,c){if(ctx.lk.has(c))return ctx.lk.get(c);let out;
 if(c.length>2&&c[0]=='/'&&c.endsWith('/')){let re;try{re=new RegExp(c.slice(1,-1),'i')}catch(e){re=null}out=re?ctx.names.filter(n=>re.test(n)):[]}
 else out=ctx.all.has(c)?[c]:ctx.by.get(rnorm(c))||[];
 ctx.lk.set(c,out);return out}
// calling-on relays (C3HECR, CO3HECR): the railway relay must carry the same C number (C3HR), not the main signal's 3HR
const coNum=kav=>{const m=String(kav).toUpperCase().replace(/^TLM_[^_]+_/,'').match(/^CO?(\d+)[A-Z]/);return m?m[1]:null};
const coRe=n=>new RegExp('(^|[^A-Z])C\\s*O?\\s*'+n+'(?!\\d)','i');
function pick(kav,h,how){{const c=coNum(kav);if(c&&h.length>1){const re=coRe(c),k=h.filter(n=>re.test(n));if(k.length&&k.length<h.length){h=k;how+=', calling-on C'+c+' kept'}}}
if(h.length>1&&new Set(h.map(rnorm)).size==1){h=[h.slice().sort((a,b)=>a.length-b.length)[0]];how+=' (same name spelled in several ways, first used)'}
 if(h.length>1){const sc=n=>(numOf(n)==numOf(kav)?10:0)+(preOf(n)==preOf(kav)?1:0),m=Math.max(...h.map(sc));h=h.filter(n=>sc(n)==m);if(h.length==1)how+=', best number and letter match'}
 return h.length==1?{st:'ok',val:h[0],how}:{st:'multi',opts:h,val:'',how}}
function kindRe(A){return new RegExp('^([A-Z]*?)(\\d+)(AM)?'+(A=='ECR'?'(?:HHD|HH|D|H|R|U)ECR':A))}
function numberFirst(ctx,f,SR){
 const F=f.toUpperCase(),isAM=s=>/AM|AGM/.test(s.p),byN=n=>ctx.sigN.get(n)||[];
 const best=(L,sc)=>{if(!L.length)return[];const mx=Math.max(...L.map(sc));return L.filter(s=>sc(s)==mx).map(s=>s.x)};
 const alts=SR.orRe.filter(r=>r.re.test(F));
 const alt=(m,own)=>{const p=m[1],n=m[2],am=!!m[3]||/AM|AGM/.test(p),pf=s=>s.p==p||s.p==p+(m[3]||'')?6:1;
  for(const r of alts){let L=byN(n).filter(s=>s.r.startsWith(r.b)&&am==isAM(s));if(own)L=L.filter(s=>s.p==p);
   if(L.length)return{h:best(L,s=>pf(s)+(/A\)?$/.test(s.r)?1:0)),how:'number first, '+r.b+' signal because no '+r.a+' exists'}}
  return null};
 const m=F.match(/^([A-Z]*?)(\d+)(AM)?(HH|D|H|R|U)ECR.*$/);
 if(!m){const k=alts.length&&F.match(alts[0].re);return k?alt(k,false):null}
 const p=m[1],n=m[2],t=m[4],am=!!m[3]||/AM|AGM/.test(p);
 const pref=s=>s.p==p||s.p==p+(m[3]||'')?6:(p=='S'&&s.p==''?2:1);
 let L=byN(n).filter(s=>{if(s.k!='EC'||am!=isAM(s))return false;const st=s.r.match(/^(HHD|HH|D|H|R|U)EC/)[1];return st==t||(st=='HHD'&&(t=='HH'||t=='D'))});
 if(/^CO?$/.test(p)){const c=L.filter(s=>/^C/.test(s.p));if(c.length)L=c}
 if(L.length){if(alts.length&&!L.some(s=>s.p==p)){const r=alt(m,true);if(r)return r}
  return{h:best(L,s=>(s.r.match(/^(HHD|HH|D|H|R|U)EC/)[1]==t?4:2)+(s.r.startsWith(t+'ECR')?1:0)+pref(s)),how:'number first, letters before the number ignored'}}
 return alt(m,false)}
function forms(kav,SR){const B=[kav];const m=kav.match(/^TLM_[^_]+_(.+)$/i);if(m)B.push(m[1]);
 const F=[];B.forEach(b=>{let a=b;for(const [re,y] of SR.aliasRe)a=a.replace(re,y);if(a!==b)F.push(a);F.push(b)});
 const out=F.slice();for(const re of SR.ignoreRe)for(const f of F){const g=f.replace(re,'');if(g!==f&&g)out.push(g)}
 if(SR.ignoreRe.length>1)for(const f of F){const g=SR.ignoreRe.reduce((a,re)=>a.replace(re,''),f);if(g!==f&&g)out.push(g)}
 return[...new Set(out)]}
function resolveForm(ctx,kav,f,SR){
 let h=lookup(ctx,f);if(h.length)return pick(kav,h,'same name');
 for(const r of BI.rules){if(!r.re.test(f))continue;for(const c of r.c){h=lookup(ctx,f.replace(r.re,c));if(h.length)return pick(kav,h,'name rule')}}
 const ck=coreKey(f);if(ck&&ctx.core.has(ck))return pick(kav,ctx.core.get(ck),'ignoring letters after ECR/TPR');
 const r=numberFirst(ctx,f,SR);if(r)return pick(kav,r.h,r.how);
 return null}
function resolveName(ctx,kav,SR){const key=SR.key+'\u0001'+kav;if(ctx.rc.has(key))return ctx.rc.get(key);let out=null;
 if(BI.skips.some(r=>r.test(kav))||SR.skip.some(t=>kav.toUpperCase().startsWith(t)))out={st:'skip',val:'',how:'skipped'};
 else{for(const f of forms(kav,SR)){const r=resolveForm(ctx,kav,f,SR);if(r){if(f!==kav)r.how+=' (searched as '+f+')';else if(r.how.startsWith('same name'))r.exact=true;out=r;break}}}
 out=out||{st:'none',val:'',how:'no name fits'};ctx.rc.set(key,out);return out}

// ---------- clock difference between the two logs ----------
// every Kavach event is set against the railway events of the same kind within a minute; the differences pile up at the real clock difference
// (relays that switch all the time count less, so busy track circuits do not hide the spike)
function clockOffset(dl,ix){const bin=100,span=60000,h=new Map();let tot=0;
 for(const ty of ['UP','DOWN']){const all=[];ix.map.forEach(e=>{for(const t of e[ty])all.push(t)});all.sort((a,b)=>a-b);
  const g=dl.g[ty],step=Math.max(1,Math.floor(all.length/3000));
  for(let i=0;i<all.length;i+=step){const t=all[i];for(let j=lbG(g,t-span);j<g.length&&g[j][0]<=t+span;j++){const b=Math.round((t-g[j][0])/bin),w=1/Math.sqrt(dl.map.get(g[j][1])[ty].length);h.set(b,(h.get(b)||0)+w);tot++}}}
 if(!tot)return{off:0,sure:false};let best=0,bv=-1;h.forEach((v,b)=>{const w=v+(h.get(b-1)||0)+(h.get(b+1)||0);if(w>bv){bv=w;best=b}});
 // a real clock difference is a sharp spike: compare it with the level 3 to 10 s either side
 const w3=b=>(h.get(b-1)||0)+(h.get(b)||0)+(h.get(b+1)||0);let side=0,k=0;for(let d=30;d<=100;d+=3){side+=w3(best-d)+w3(best+d);k+=2}side/=k;
 const ratio=bv/Math.max(1e-9,side),sure=tot>=200&&ratio>=2;
 // the logs often differ by under a second because one keeps whole seconds; only a clear, larger difference is corrected
 return{off:sure&&Math.abs(best*bin)>=1000?best*bin:0,found:best*bin,sure,ratio:Math.round(ratio*10)/10}}

// ---------- compare: choose the best railway relay for pickup and for drop of one Kavach relay ----------
function prep(S,cfg){
 const dl=S.dl,ix=S.ix,tpl=S.tpl,ctx=S.ctx,SR=parseSimple(cfg.simple);
 const lim=cfg.lim>=0?cfg.lim:2,pct=Math.min(100,Math.max(1,cfg.pct||70))/100,tol=Math.max(lim,0.5)*1000,limMs=lim*1000;
 const off=cfg.off!==''&&cfg.off!=null&&isFinite(+cfg.off)?Math.round(+cfg.off*1000):(S.offAuto?S.offAuto.off:0);
 // times are compared on the railway clock: Kavach times are moved by the clock difference
 const win=[Math.max(dl.min,ix.min-off),Math.min(dl.max,ix.max-off)];
 const ixRes=n=>{const e=ix.map.get(n);if(e)return e;const r=ix.by.get(rnorm(n));return r?r.e:null};
 const dlRes=n=>{const e=dl.map.get(n);if(e)return{name:n,e};const r=dl.by.get(rnorm(n));return r?{name:r.n,e:r.e}:null};
 const fam=n=>{let f=ctx.fam.get(n);if(f===undefined){f=famDL(n);ctx.fam.set(n,f)}return f};
 const evalPair=(kw,rs)=>{if(!kw.length||!rs||!rs.length)return null;
  const P=new Array(kw.length);let ok=0;const a=new Float64Array(kw.length);
  for(let i=0;i<kw.length;i++){const tk=kw[i],tr=nearest(rs,tk),d=(tk-tr)/1000;P[i]={tk,tr,d};a[i]=Math.abs(d);if(a[i]<=lim)ok++}
  a.sort();return{P,n:P.length,ok,share:ok/P.length,med:a[a.length>>1]}};
 // share of the railway relay's events (inside the common period) that have a Kavach event close by
 const precision=(kw,rs)=>{const i0=lb(rs,win[0]),i1=lb(rs,win[1]+1);if(i1<=i0)return 0;let c=0;for(let i=i0;i<i1;i++)if(Math.abs(nearest(kw,rs[i])-rs[i])<=tol)c++;return c/(i1-i0)};
 const scan=(kw,ty,inv)=>{const g=dl.g[inv?OPP[ty]:ty],cnt=new Map(),step=Math.max(1,Math.ceil(kw.length/400));
  for(let i=0;i<kw.length;i+=step){const t=kw[i],seen=new Set();for(let j=lbG(g,t-tol);j<g.length&&g[j][0]<=t+tol;j++)seen.add(g[j][1]);for(const nm of seen)cnt.set(nm,(cnt.get(nm)||0)+1)}
  const need=Math.min(2,kw.length);return[...cnt].filter(([nm,h])=>h>=need&&!COPY.test(nm)).sort((a,b)=>b[1]-a[1]||busy(a[0],ty,inv)-busy(b[0],ty,inv)).slice(0,15).map(([nm])=>nm)};
 // on equal hits a relay that switches less often is the more telling match
 const busy=(nm,ty,inv)=>{const e=dl.map.get(nm);return e?e[inv?OPP[ty]:ty].length:1e9};
 const mk=(kav,name,inv,ev,kw,e,ty,src)=>{const rs=e[inv?OPP[ty]:ty],nums=kav.match(/\d+/g)||[],co=coNum(kav),nn=co?(coRe(co).test(name)?1:0):nums.some(x=>new RegExp('(^|\\D)'+x+'(\\D|$)').test(name))?1:0;
  return{name,inv,ev,src,share:ev.share,eff:ev.share-(inv?0.2:0),prec:precision(kw,rs),num:nn,tot:rs.length,stn:e.stn}};
 const better=(a,b)=>!b||(a.eff!==b.eff?a.eff>b.eff:a.prec!==b.prec?a.prec>b.prec:a.num!==b.num?a.num>b.num:a.tot<b.tot);
 const one=kav=>{const rows=[];
  const mr=resolveName(ctx,kav,SR);
  if(mr.st=='skip')return{mr,rows};
  const K=ixRes(kav),pre=tpl.pre.get(kav.toUpperCase()),kf=famK(kav),sameFam=n=>!kf||fam(n)===kf;
  const nameCands=[];
  if(cfg.keep&&pre&&dlRes(pre))nameCands.push(dlRes(pre).name);
  (mr.st=='ok'?[mr.val]:mr.st=='multi'?mr.opts:[]).forEach(n=>{if(!nameCands.includes(n)&&(mr.exact||sameFam(n)))nameCands.push(n)});
  const fixed=!!(mr.exact||(cfg.keep&&pre&&dlRes(pre)));
  if(!K){rows.push({kav,type:'',rail:nameCands[0]||'',stn:'UNSPECIFIED',n:0,ok:0,res:'CHECK',err:'Kavach relay not in the IXL file',by:'',sug:[],nameRel:nameCands[0]||'',how:mr.how});return{mr,rows}}
  const KW={};for(const ty of ['UP','DOWN']){const all=K[ty];KW[ty]=all.slice(lb(all,win[0]+off),lb(all,win[1]+off+1));if(off)KW[ty]=KW[ty].map(t=>t-off)}
  // search by time looks at pickup and drop together: the right railway relay follows the Kavach relay on both,
  // while a relay that only happens to switch at the same moment as one of them (route, lamp and copy relays) does not
  let joint=null;
  const jointOpts=()=>{if(joint)return joint;const cand=new Set();
   for(const ty of ['UP','DOWN'])if(KW[ty].length)for(const inv of [false,true]){if(inv&&!cfg.inv)continue;for(const nm of scan(KW[ty],ty,inv))if(sameFam(nm))cand.add(nm+'\u0001'+(inv?1:0))}
   joint=[];for(const c of cand){const [nm,iv]=c.split('\u0001'),inv=iv==='1',r=dlRes(nm);if(!r)continue;const per={};let ok=0,n=0,pr=0,k=0;
    for(const ty of ['UP','DOWN']){if(!KW[ty].length)continue;const ev=evalPair(KW[ty],r.e[inv?OPP[ty]:ty]);n+=KW[ty].length;if(!ev)continue;const o=mk(kav,r.name,inv,ev,KW[ty],r.e,ty,'time');per[ty]=o;ok+=ev.ok;pr+=o.prec;k++}
    if(!k)continue;const any=per.UP||per.DOWN;joint.push({per,js:ok/n,jeff:ok/n-(inv?0.2:0),jprec:pr/k,num:any.num,tot:any.tot})}
   joint.sort((a,b)=>b.jeff-a.jeff||b.jprec-a.jprec||b.num-a.num||a.tot-b.tot);
   // calling-on: a relay with the same C number that switches with it comes first
   if(coNum(kav)){const c=joint.filter(j=>j.num&&j.js>=0.5);if(c.length)joint=[...c,...joint.filter(j=>!c.includes(j))]}
   return joint};
  for(const ty of ['UP','DOWN']){
   const kw=KW[ty],man=cfg.ov.get(kav.toUpperCase()+'|'+ty)||cfg.ov.get(kav.toUpperCase()+'|');
   const base={kav,type:ty,stn:'UNSPECIFIED',n:kw.length,ok:0,sug:[],nameRel:nameCands[0]||'',how:mr.how,by:''};
   if(!kw.length){rows.push({...base,rail:nameCands[0]||'',res:'CHECK',err:'Missing event'});continue}
   const cands=man?[man]:nameCands,nameOpts=[];
   for(const c of cands){const r=dlRes(c);if(!r)continue;for(const inv of [false,true]){if(inv&&!cfg.inv)continue;const ev=evalPair(kw,r.e[inv?OPP[ty]:ty]);if(ev)nameOpts.push(mk(kav,r.name,inv,ev,kw,r.e,ty,man?'manual':(pre&&r.name===pre&&cfg.keep?'template':'name')))}}
   const bestName=nameOpts.reduce((b,o)=>better(o,b)?o:b,null);
   let timeOpts=[],bestTime=null;
   if(!man&&!(bestName&&bestName.share>=pct)){
    timeOpts=jointOpts().map(j=>j.per[ty]).filter(o=>o&&!nameOpts.some(x=>x.name===o.name&&x.inv===o.inv));bestTime=timeOpts[0]||null}
   let ch=null;
   if(bestName&&bestName.share>=pct)ch=bestName;
   else if(!fixed&&cfg.auto&&bestTime&&bestTime.share>=pct&&bestTime.prec>=0.5&&(!bestName||bestTime.share>=bestName.share+0.1))ch=bestTime;
   else ch=bestName||(!fixed&&cfg.auto&&bestTime&&bestTime.share>=0.5&&bestTime.prec>=0.5?bestTime:null);
   const sug=timeOpts.filter(o=>o!==ch&&o.share>=0.5).slice(0,3).map(o=>({name:o.name,inv:o.inv,ok:o.ev.ok,n:o.ev.n}));
   if(!ch){rows.push({...base,rail:'',res:'CHECK',err:'No matching relay found',sug});continue}
   const P=ch.ev.P,so=P.slice().sort((a,b)=>Math.abs(a.d)-Math.abs(b.d));
   const rep=cfg.rep=='first'?P.reduce((a,b)=>b.tk<a.tk?b:a):cfg.rep=='worst'?so[so.length-1]:cfg.rep=='best'?so[0]:so[(so.length-1)>>1];
   // a relay found by time from one or two events may be a coincidence: shown, but to be checked
   const few=ch.src=='time'&&ch.ev.n<3,res=ch.share>=pct&&!few?'PASS':'CHECK';
   rows.push({...base,rail:ch.name,inv:ch.inv,stn:ch.stn||'UNSPECIFIED',tr:rep.tr,tk:rep.tk+off,off,d:rep.d,n:ch.ev.n,ok:ch.ev.ok,res,err:few?`Only ${ch.ev.n} event${ch.ev.n>1?'s':''}: too few to be sure by time`:'',P,
    prec:ch.prec,tot:ch.tot,nameShare:bestName?bestName.share:null,nameN:bestName?bestName.ev.n:0,by:ch.src=='time'?'time':ch.src=='manual'?'manual':ch.src=='template'?'template':(mr.exact?'exact name':'name')+(res=='PASS'?'':', does not fit'),sug})}
  return{mr,rows}};
 return{one,win,SR,lim,off,ok:win[0]<win[1]}}

// the whole comparison, in small steps so the page stays responsive; each Kavach relay's result is kept and only redone when its inputs change
async function analyse(S,cfg,progress,isStale){
 if(!S.offAuto)S.offAuto=clockOffset(S.dl,S.ix);
 const p=prep(S,cfg),out={rows:[],win:p.win,srerr:p.SR.errs,ok:p.ok,off:p.off,auto:S.offAuto};if(!p.ok)return out;
 const sig=JSON.stringify([cfg.lim,cfg.pct,cfg.rep,cfg.auto,cfg.inv,cfg.keep,cfg.simple,p.off]);
 if(S.cacheSig!==sig){S.cache=new Map();S.cacheSig=sig}
 const kavs=S.tpl.kav;let t0=performance.now();
 for(let i=0;i<kavs.length;i++){const kav=kavs[i],ovk=(cfg.ov.get(kav.toUpperCase()+'|UP')||'')+'|'+(cfg.ov.get(kav.toUpperCase()+'|DOWN')||'')+'|'+(cfg.ov.get(kav.toUpperCase()+'|')||'');
  let c=S.cache.get(kav);if(!c||c.ovk!==ovk){c={ovk,...p.one(kav)};S.cache.set(kav,c)}
  for(const r of c.rows)out.rows.push(r);
  if(performance.now()-t0>40){progress&&progress(i+1,kavs.length);await new Promise(r=>setTimeout(r,0));if(isStale&&isStale())return null;t0=performance.now()}}
 return out}

function matchNames(S,cfg){
 const SR=parseSimple(cfg.simple),rows=[],ctx=S.ctx;
 const real=n=>ctx.all.has(n)?n:(ctx.by.get(rnorm(n))||[])[0]||'';
 for(const kav of S.tpl.kav){
  const man=cfg.nov.get(kav.toUpperCase());
  if(man!==undefined){rows.push({kav,st:'manual',val:man,found:!!real(man),how:'typed by you',opts:[]});continue}
  const pre=S.tpl.pre.get(kav.toUpperCase());
  if(cfg.keep&&pre&&real(pre)){rows.push({kav,st:'template',val:real(pre),found:true,how:'already in the template',opts:[]});continue}
  const r=resolveName(ctx,kav,SR);
  rows.push({kav,st:r.st,val:r.val||'',found:true,how:r.how,opts:r.opts||[]})}
 return{rows,srerr:SR.errs}}
const csvq=s=>/[",\n]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s;
function namesCSV(rows){return'\uFEFF'+['Railway Relay,Kavach Relay',...rows.map(r=>csvq(r.val||'')+','+csvq(r.kav))].join('\r\n')+'\r\n'}
function pairsCSV(rows,kavList){const pk={};
 rows.forEach(r=>{if(!r.rail)return;const p=pk[r.kav]||(pk[r.kav]={});p[r.type||'UP']=r.rail});
 return'\uFEFF'+['Railway Relay,Kavach Relay',...kavList.map(k=>{const p=pk[k]||{};return csvq(p.UP||p.DOWN||'')+','+csvq(k)})].join('\r\n')+'\r\n'}

// ---------- a small .xlsx writer (no library needed) ----------
const CRC=(()=>{const t=new Uint32Array(256);for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return t})();
const crc32=u=>{let c=0xFFFFFFFF;for(let i=0;i<u.length;i++)c=CRC[(c^u[i])&255]^(c>>>8);return(c^0xFFFFFFFF)>>>0};
function zipStore(files){const enc=new TextEncoder(),parts=[],cen=[];let off=0;
 for(const [name,str] of files){const nb=enc.encode(name),data=enc.encode(str),crc=crc32(data),h=new DataView(new ArrayBuffer(30));
  h.setUint32(0,0x04034b50,true);h.setUint16(4,20,true);h.setUint16(6,0x0800,true);h.setUint32(14,crc,true);h.setUint32(18,data.length,true);h.setUint32(22,data.length,true);h.setUint16(26,nb.length,true);
  parts.push(new Uint8Array(h.buffer),nb,data);
  const c=new DataView(new ArrayBuffer(46));c.setUint32(0,0x02014b50,true);c.setUint16(4,20,true);c.setUint16(6,20,true);c.setUint16(8,0x0800,true);c.setUint32(16,crc,true);c.setUint32(20,data.length,true);c.setUint32(24,data.length,true);c.setUint16(28,nb.length,true);c.setUint32(42,off,true);
  cen.push(new Uint8Array(c.buffer),nb);off+=30+nb.length+data.length}
 const csz=cen.reduce((a,b)=>a+b.length,0),e=new DataView(new ArrayBuffer(22));e.setUint32(0,0x06054b50,true);e.setUint16(8,files.length,true);e.setUint16(10,files.length,true);e.setUint32(12,csz,true);e.setUint32(16,off,true);
 return new Blob([...parts,...cen,new Uint8Array(e.buffer)],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}
function xlsx(sheets){const x=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c])).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,'');
 const col=i=>{let s='';i++;while(i){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=(i-1-m)/26}return s};
 // a cell is a number, a string (several lines are wrapped) or {b:text} for bold
 const txt=v=>v&&typeof v=='object'?String(v.b??v.h??''):String(v??''),lw=v=>Math.max(...txt(v).split('\n').map(l=>l.length));
 const sheetXml=a=>{if(!a.length)a=[['']];const nc=Math.max(1,...a.map(r=>r.length)),w=[...Array(nc)].map((_,i)=>Math.min(60,Math.max(12,...a.slice(0,300).map(r=>r.length>1||nc==1?lw(r[i]):0))));
  const rows=a.map((r,ri)=>`<row r="${ri+1}">${r.map((v,ci)=>v===''||v==null?'':typeof v=='number'&&isFinite(v)?`<c r="${col(ci)}${ri+1}"><v>${v}</v></c>`:`<c r="${col(ci)}${ri+1}" t="inlineStr"${v&&typeof v=='object'&&v.h!=null?' s="3"':ri==0||typeof v=='object'?' s="1"':txt(v).includes('\n')?' s="2"':''}><is><t xml:space="preserve">${x(txt(v))}</t></is></c>`).join('')}</row>`).join('');
  return`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${w.map((v,i)=>`<col min="${i+1}" max="${i+1}" width="${v}" customWidth="1"/>`).join('')}</cols><sheetData>${rows}</sheetData></worksheet>`};
 const f=[['[Content_Types].xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`],
  ['_rels/.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheets.map(([n],i)=>`<sheet name="${x(n).slice(0,31)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets></workbook>`],
  ['xl/_rels/workbook.xml.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_,i)=>`<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`],
  ['xl/styles.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="12"/><color rgb="FF1F4E79"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf><xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
  ...sheets.map(([,a],i)=>[`xl/worksheets/sheet${i+1}.xml`,sheetXml(a)])];
 return zipStore(f)}
if(typeof window!='undefined')window.svXlsx=xlsx;
if(typeof module!='undefined'&&module.exports){module.exports={resolveName,clockOffset,buildDL,buildIX,buildTpl,classify,makeCtx,analyse,matchNames,parseSimple,DEFAULT_SIMPLE,xlsx,iso};return}

// ===== screen =====
const $r=s=>document.getElementById(s);
const S={ix:null,dl:null,tpl:null,ctx:null,out:null,nout:null,filter:'all',q:'',nfilter:'all',nq:'',raw:{ix:[],dl:[],tpl:null}};
const KEY='relayMatcher.v2';
const DEF={lim:2,pct:70,rep:'median',auto:true,inv:true,keep:true,off:'',simple:DEFAULT_SIMPLE};
let saved={};try{saved=JSON.parse(localStorage.getItem(KEY)||'{}')}catch(e){}
const cfg=Object.assign({},DEF,saved);cfg.ov=new Map();cfg.nov=new Map();
function fillSettings(){$r('rm-lim').value=cfg.lim;$r('rm-pct').value=cfg.pct;$r('rm-rep').value=cfg.rep;$r('rm-auto').checked=cfg.auto;$r('rm-inv').checked=cfg.inv;$r('rm-keep').checked=cfg.keep;$r('rm-off').value=cfg.off??'';$r('rm-simple').value=cfg.simple}
function readSettings(){const n=(id,d)=>{const v=parseFloat($r(id).value);return isFinite(v)?v:d};
 cfg.lim=Math.max(0,n('rm-lim',2));cfg.pct=Math.min(100,Math.max(1,n('rm-pct',70)));cfg.rep=$r('rm-rep').value;cfg.auto=$r('rm-auto').checked;cfg.inv=$r('rm-inv').checked;cfg.keep=$r('rm-keep').checked;cfg.off=$r('rm-off').value.trim();cfg.simple=$r('rm-simple').value;
 try{localStorage.setItem(KEY,JSON.stringify({lim:cfg.lim,pct:cfg.pct,rep:cfg.rep,auto:cfg.auto,inv:cfg.inv,keep:cfg.keep,off:cfg.off,simple:cfg.simple}))}catch(e){}}
const say=(t,bad)=>{const m=$r('rm-msg');m.textContent=t;m.className=bad?'err':'note'};

// ---------- files: read with the app's own fast .xls/.xlsx/.csv reader ----------
async function loadFile(file){
 try{const sheets=await readFile(file);const sh=sheets.find(s=>s.rows.length>1&&classify(s.rows))||sheets[0];const rows=sh?sh.rows:[];
  const kind=classify(rows);if(!kind)throw new Error('no SIGNAL NAME, Relay Name or Kavach Relay column found');
  if(kind=='tpl')S.raw.tpl={rows,file:file.name};else S.raw[kind].push({rows,file:file.name});return kind}
 catch(e){say('Could not read '+file.name+': '+e.message,true);return null}}
async function takeFiles(list){
 const files=[...list];if(!files.length)return;const got=new Set();
 for(let i=0;i<files.length;i++){say(`Reading ${files[i].name} (${i+1} of ${files.length})…`);await new Promise(r=>setTimeout(r,0));const k=await loadFile(files[i]);if(k)got.add(k)}
 if(got.has('dl')){S.dl=buildDL(S.raw.dl);S.ctx=makeCtx([...S.dl.map.keys()]);S.cache=null;S.offAuto=null}
 if(got.has('ix')){S.ix=buildIX(S.raw.ix);S.cache=null;S.offAuto=null}
 if(got.has('tpl'))S.tpl=buildTpl(S.raw.tpl.rows,S.raw.tpl.file);
 say('');chips();schedule()}
function chips(){
 const cmp=true;
 const it=[['tpl','Template','CSV or Excel with the Kavach Relay column',S.tpl&&`${S.tpl.file} · ${S.tpl.kav.length} Kavach relays`],
  ['dl','DL report','Digital logger with Signal Name, Status, Time (several files are joined)',S.dl&&`${S.dl.file} · ${S.dl.map.size} signals, ${S.dl.n.toLocaleString()} pickups and drops`],
  ['ix','IXL file','Interlocking log with Relay Name and Status. Optional: add it to also compare pickup and drop times',S.ix&&`${S.ix.file} · ${S.ix.map.size} relays, ${S.ix.n.toLocaleString()} pickups and drops${S.ix.img?`, ${S.ix.img.toLocaleString()} true-value rows left out`:''}`]];
 $r('rm-chips').innerHTML=it.map(([k,t,h,d])=>`<li class="rchip ${d?'on':''} ${(!cmp&&k=='ix'&&!d)?'opt':''}"><span class="mark" aria-hidden="true">${d?'✓':''}</span><div><b>${t}</b><small>${esc(d||h)}</small></div>${d?`<button type="button" class="x" data-clear="${k}" aria-label="Remove ${t}">×</button>`:''}</li>`).join('')}

// ---------- run ----------
let timer,runId=0;
function schedule(){clearTimeout(timer);timer=setTimeout(run,40)}
async function run(){
 readSettings();const id=++runId;
 const miss=['tpl','dl'].filter(k=>!S[k]).map(k=>({tpl:'the template',dl:'the DL report'}[k]));
 if(miss.length){S.nout=null;S.out=null;modes();say(miss.length==2?'Add the template and the DL report to start. Add the IXL file too to compare pickup and drop times.':'Still needed: '+miss.join(', ')+'.');return}
 // names first (instant), then the time comparison when the IXL file is there
 S.nout=matchNames(S,cfg);renderNames();
 if(!S.ix){S.out=null;modes();say('Names matched. Add the IXL file to also compare pickup and drop times.');return}
 say('Comparing…');const t=performance.now();
 try{const o=await analyse(S,cfg,(i,n)=>{if(id===runId)say(`Comparing ${i} of ${n} Kavach relays…`)},()=>id!==runId);if(!o||id!==runId)return;
  S.out=o;render();say(`Done in ${((performance.now()-t)/1000).toFixed(1)} s.`)}catch(e){say('Something went wrong: '+e.message,true)}}
function modes(){$r('rm-nameOut').hidden=!S.nout;$r('rm-out').hidden=!S.out}
function renderNames(){
 modes();const o=S.nout;if(!o)return;
 const c={all:o.rows.length,ok:0,multi:0,none:0,skip:0};o.rows.forEach(r=>{if(r.val)c.ok++;else if(r.st=='multi')c.multi++;else if(r.st=='skip')c.skip++;else c.none++});
 $r('rm-nsummary').innerHTML=[['Kavach relays',c.all,''],['Matched',c.ok,'ok'],['Several names fit',c.multi,c.multi?'warn':''],['No name fits',c.none,c.none?'bad':''],['Skipped',c.skip,'']].map(([l,v,k])=>`<div class="fig ${k=='bad'||k=='warn'?'bad':''}"><b>${v}</b><span>${l}</span></div>`).join('');
 const F=[['all','All',c.all],['ok','Matched',c.ok],['multi','Several fit',c.multi],['none','No name',c.none],['skip','Skipped',c.skip]];
 $r('rm-nfilters').innerHTML=F.map(([k,l,n])=>`<button type="button" class="pill${S.nfilter==k?' on':''}" data-nf="${k}" aria-pressed="${S.nfilter==k}"><b>${n}</b>${l}</button>`).join('');
 const q=S.nq.trim().toUpperCase(),kind=r=>r.val?'ok':r.st=='multi'?'multi':r.st=='skip'?'skip':'none';
 const show=o.rows.filter(r=>(S.nfilter=='all'||kind(r)==S.nfilter)&&(!q||(r.kav+' '+r.val).toUpperCase().includes(q)));
 $r('rm-ntbody').innerHTML=show.slice(0,2000).map(r=>{
  const k=kind(r),opts=(r.opts||[]).slice(0,6).map(n=>`<button type="button" class="chip nuse" data-k="${esc(r.kav)}" data-r="${esc(n)}">Use ${esc(n)}</button>`).join(' ');
  const how=`<span class="tag ${k=='multi'||k=='none'?'n':''}">${esc(k=='none'?'no name fits':k=='skip'?'skipped':r.how)}</span>`+(r.found===false?' <span class="tag m">not in the DL report</span>':'');
  return `<tr class="${k=='ok'?'pass':k=='none'||k=='multi'?'check':''}"><td class="m">${esc(r.kav)}</td><td><input type="text" class="rel nrel" list="rm-names" value="${esc(r.val)}" data-k="${esc(r.kav)}" aria-label="Railway relay for ${esc(r.kav)}" spellcheck="false"></td><td>${how}</td><td>${opts}</td></tr>`}).join('');
 $r('rm-nmore').textContent=show.length>2000?`Showing the first 2000 of ${show.length} lines. Use the search box or a filter to narrow them. The download has every line.`:(show.length?'':'No lines to show.');
 fillNames()}
function fillNames(){const d=$r('rm-names');if(S.ctx&&d.dataset.n!=String(S.ctx.names.length)){d.innerHTML=S.ctx.names.slice(0,8000).map(n=>`<option value="${esc(n)}">`).join('');d.dataset.n=S.ctx.names.length}}

// ---------- results ----------
const lab=t=>t=='UP'?'Pickup':t=='DOWN'?'Drop':'';
const f3=x=>x==null?'':String(Math.round(x*1000)/1000);
const fmt=ms=>ms?iso(ms).replace('T',' '):'';
function stats(rows){const s={all:rows.length,pass:0,check:0,time:0,none:0};for(const r of rows){if(r.res=='PASS')s.pass++;else s.check++;if(r.by=='time')s.time++;if(!r.rail)s.none++}return s}
function render(){
 const o=S.out;modes();if(!o)return;
 if(!o.ok){$r('rm-summary').innerHTML='';$r('rm-tbody').innerHTML='';$r('rm-tools').hidden=true;$r('rm-window').textContent='The DL report and the IXL file do not cover the same time, so there is nothing to compare.';return}
 $r('rm-tools').hidden=false;
 const st=stats(o.rows);
 $r('rm-summary').innerHTML=[['Lines',st.all,''],['Pass',st.pass,''],['Check',st.check,st.check?'bad':''],['Relay found by time',st.time,''],['No relay found',st.none,st.none?'bad':'']].map(([l,v,c])=>`<div class="fig ${c}"><b>${v.toLocaleString()}</b><span>${l}</span></div>`).join('');
 const d=ms=>new Date(ms).toISOString().slice(0,16).replace('T',' ');
 $r('rm-window').textContent=`Compared the period both files cover: ${d(o.win[0])} to ${d(o.win[1])}. A line passes when at least ${cfg.pct}% of its events are within ${cfg.lim} s.`+(o.off?` Clock difference ${o.off>0?'+':''}${(o.off/1000).toFixed(1)} s (Kavach minus railway) ${cfg.off!==''?'set by you':'found automatically'} and corrected; Diff shows what is left after that.`:o.auto&&o.auto.sure?` Clocks agree within a second.`:'')+(o.srerr.length?'  '+o.srerr.join(' '):'');
 const F=[['all','All'],['pass','Pass'],['check','Check'],['time','Found by time'],['none','No relay']];
 $r('rm-filters').innerHTML=F.map(([k,l])=>`<button type="button" class="pill${S.filter==k?' on':''}" data-f="${k}" aria-pressed="${S.filter==k}"><b>${st[k].toLocaleString()}</b>${l}</button>`).join('');
 const q=S.q.trim().toUpperCase();
 const show=o.rows.filter(r=>(S.filter=='all'||(S.filter=='pass'?r.res=='PASS':S.filter=='check'?r.res=='CHECK':S.filter=='time'?r.by=='time':!r.rail))&&(!q||(r.kav+' '+r.rail).toUpperCase().includes(q)));
 const cap=1500;
 $r('rm-tbody').innerHTML=show.slice(0,cap).map(r=>{
  const ev=r.type?`${lab(r.type)}${r.inv?` <span class="tag">railway ${r.type=='UP'?'drop':'pickup'}</span>`:''}`:'';
  const sug=(r.sug||[]).map(s=>`<button type="button" class="chip use" data-k="${esc(r.kav)}" data-t="${r.type}" data-r="${esc(s.name)}">Use ${esc(s.name)}</button><span class="note"> ${s.ok} of ${s.n} at the same time${s.inv?', opposite event':''}</span>`).join('<br>');
  const by=r.by?`<span class="tag ${r.by.startsWith('time')?'n':''}">${esc(r.by)}</span>`:'';
  const note=[r.err?`<span class="tag m">${esc(r.err)}</span>`:'',by,r.by=='time'&&r.nameRel?`<span class="note">name match was ${esc(r.nameRel)}${r.nameShare!=null?' ('+Math.round(r.nameShare*100)+'% inside)':''}</span>`:'',sug].filter(Boolean).join('<br>');
  return `<tr class="${r.res.toLowerCase()}"><td class="m">${esc(r.kav)}</td><td>${ev}</td><td><input type="text" class="rel" list="rm-names" value="${esc(r.rail)}" data-k="${esc(r.kav)}" data-t="${r.type}" aria-label="Railway relay for ${esc(r.kav)} ${lab(r.type)}" spellcheck="false"></td><td class="m">${fmt(r.tr)}</td><td class="m">${fmt(r.tk)}</td><td class="n">${f3(r.d)}</td><td class="n">${r.n?r.ok+' of '+r.n:''}</td><td><span class="res ${r.res.toLowerCase()}">${r.res}</span></td><td>${note}</td></tr>`}).join('');
 $r('rm-more').textContent=show.length>cap?`Showing the first ${cap} of ${show.length} lines. Use the search box or a filter to narrow them. The download has every line.`:(show.length?'':'No lines to show.');
 fillNames()}

// ---------- final file ----------
function book(o){
 const tm=ms=>iso(ms).slice(11),now=tm(Date.now()).slice(0,8); // times only, no dates
 const H=['SAVED AT','STATION','RAILWAY RELAY','KAVACH RELAY','EVENT','RAILWAY TIME','KAVACH TIME','SIGNED DIFFERENCE (SECONDS)','RESULT','ERROR COLUMN','RAILWAY IMPORT ID','KAVACH IMPORT ID','FOUND BY','NAME MATCH','RAILWAY EVENT USED','EVENTS COMPARED','EVENTS INSIDE LIMIT','OTHER RELAYS AT THE SAME TIME'];
 const A=o.rows.map(r=>[now,r.stn||'UNSPECIFIED',r.rail,r.kav,r.type,r.tr?tm(r.tr):'',r.tk?tm(r.tk):'',r.d==null?'':Math.round(r.d*1000)/1000,r.res,r.err||'',S.dl.file,S.ix.file,r.by,r.nameRel||'',r.type?(r.inv?(r.type=='UP'?'drop':'pickup'):(r.type=='UP'?'pickup':'drop')):'',r.n,r.ok,(r.sug||[]).map(s=>`${s.name} (${s.ok} of ${s.n})`).join('; ')]);
 const E=[['RAILWAY RELAY','KAVACH RELAY','EVENT','RAILWAY TIME','KAVACH TIME','SIGNED DIFFERENCE (SECONDS)','RESULT','RAILWAY EVENT USED']];
 for(const r of o.rows){if(!r.P)continue;const used=r.inv?(r.type=='UP'?'drop':'pickup'):(r.type=='UP'?'pickup':'drop');for(const p of r.P){if(E.length>250000)break;E.push([r.rail,r.kav,r.type,tm(p.tr),tm(p.tk+(r.off||0)),Math.round(p.d*1000)/1000,Math.abs(p.d)<=cfg.lim?'PASS':'CHECK',used])}}
 const G=[['KAVACH RELAY','EVENT','CURRENT RAILWAY RELAY','OTHER RELAY AT THE SAME TIME','EVENTS AT THE SAME TIME','EVENTS CHECKED']];
 o.rows.forEach(r=>(r.sug||[]).forEach(s=>G.push([r.kav,r.type,r.rail,s.name,s.ok,s.n])));
 return xlsx([['ComparisonHistory',[H,...A]],['All events',E],['Suggestions',G]])}
// inside the Claude artifact a page may only download through its "downloads" save step; elsewhere a normal link download
let DLS=null;if(window.claude?.use)window.claude.use('downloads').then(d=>DLS=d).catch(()=>{});
async function save(name,blob){if(DLS){try{await DLS.save({filename:name,data:blob});return true}catch(e){say(e&&e.code==='declined'?'Not saved: the save was cancelled.':'Could not save '+name+(e&&e.message?': '+e.message:'.'));return false}}
 const u=URL.createObjectURL(blob),a=document.createElement('a');a.href=u;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),4000);return true}
const stem=()=>S.ix.file.split(',')[0].replace(/\.[^.]+$/,'');

// ---------- wiring ----------
fillSettings();chips();
const inp=$r('rm-file'),dz=$r('rm-drop');
inp.onchange=()=>{takeFiles(inp.files);inp.value=''};
['dragenter','dragover'].forEach(n=>dz.addEventListener(n,e=>{e.preventDefault();dz.classList.add('over')}));
['dragleave','drop'].forEach(n=>dz.addEventListener(n,e=>{e.preventDefault();dz.classList.remove('over');if(n=='drop'&&e.dataTransfer&&e.dataTransfer.files.length)takeFiles(e.dataTransfer.files)}));
$r('rm-chips').onclick=e=>{const b=e.target.closest('[data-clear]');if(!b)return;const k=b.dataset.clear;S[k]=null;S.raw[k]=k=='tpl'?null:[];if(k=='dl')S.ctx=null;S.cache=null;S.offAuto=null;cfg.ov.clear();cfg.nov.clear();chips();run()};
['rm-lim','rm-pct','rm-rep','rm-auto','rm-inv','rm-keep','rm-off'].forEach(i=>$r(i).onchange=()=>{cfg.ov.clear();cfg.nov.clear();schedule()});
let rt;$r('rm-simple').oninput=()=>{clearTimeout(rt);rt=setTimeout(()=>{cfg.ov.clear();cfg.nov.clear();schedule()},500)};
$r('rm-reset').onclick=()=>{$r('rm-simple').value=DEFAULT_SIMPLE;cfg.ov.clear();cfg.nov.clear();schedule()};
$r('rm-filters').onclick=e=>{const b=e.target.closest('[data-f]');if(b){S.filter=b.dataset.f;render()}};
let qt;$r('rm-q').oninput=()=>{clearTimeout(qt);qt=setTimeout(()=>{S.q=$r('rm-q').value;render()},120)};
// a manual change only redoes that one Kavach relay
$r('rm-tbody').onclick=e=>{const b=e.target.closest('.use');if(b){cfg.ov.set(b.dataset.k.toUpperCase()+'|'+b.dataset.t,b.dataset.r);schedule()}};
$r('rm-tbody').onchange=e=>{const i=e.target.closest('.rel');if(!i)return;const k=i.dataset.k.toUpperCase()+'|'+i.dataset.t;if(i.value.trim())cfg.ov.set(k,i.value.trim());else cfg.ov.delete(k);schedule()};
$r('rm-dlx').onclick=()=>{if(!S.out||!S.out.ok)return;say('Building the Excel file…');setTimeout(async()=>{const n=stem()+'_final.xlsx';if(await save(n,book(S.out)))say('Saved '+n+'.')},20)};
$r('rm-dlc').onclick=async()=>{if(!S.out||!S.out.ok)return;const n=S.tpl.file.replace(/\.[^.]+$/,'')+'_filled.csv';if(await save(n,new Blob([pairsCSV(S.out.rows,S.tpl.kav)],{type:'text/csv;charset=utf-8'})))say('Saved '+n+'. It lists the pickup relay for each Kavach relay; the .xlsx holds pickup and drop separately.')};
$r('rm-nfilters').onclick=e=>{const b=e.target.closest('[data-nf]');if(b){S.nfilter=b.dataset.nf;renderNames()}};
let nqt;$r('rm-nq').oninput=()=>{clearTimeout(nqt);nqt=setTimeout(()=>{S.nq=$r('rm-nq').value;renderNames()},120)};
const setName=(k,v)=>{k=k.toUpperCase();cfg.nov.set(k,v);if(v)cfg.ov.set(k+'|',v);else cfg.ov.delete(k+'|');schedule()};
$r('rm-ntbody').onclick=e=>{const b=e.target.closest('.nuse');if(b)setName(b.dataset.k,b.dataset.r)};
$r('rm-ntbody').onchange=e=>{const i=e.target.closest('.nrel');if(i)setName(i.dataset.k,i.value.trim())};
$r('rm-ndl').onclick=async()=>{if(!S.nout)return;const n=S.tpl.file.replace(/\.[^.]+$/,'')+'_filled.csv';if(await save(n,new Blob([namesCSV(S.nout.rows)],{type:'text/csv;charset=utf-8'})))say('Saved '+n+'.')};
run();

// ---------- switching between the modules ----------
const MODS=[['sv','Signal logic verifier','Checks every route logic in the TOC against the IXL relay log. Files stay on your device.'],['rm','Relay matcher','Fills in the railway relay name for every Kavach relay from the DL report and, with the IXL log, compares their pickup and drop times. Files stay on your device.']];
const setMod=m=>{const sv=m=='sv';document.querySelectorAll('.mod-sv').forEach(x=>x.classList.toggle('hidden',!sv));$r('rm').classList.toggle('hidden',sv);
 document.querySelectorAll('#mods [data-mod]').forEach(b=>{const on=b.dataset.mod==m;b.classList.toggle('on',on);b.setAttribute('aria-pressed',on)});
 const d=MODS.find(x=>x[0]==m);$r('app-title').textContent=d[1];$r('app-lead').textContent=d[2];
 try{localStorage.setItem('svModule',m)}catch(e){}};
$r('mods').innerHTML=MODS.map(([k,l])=>`<button type="button" class="modb" data-mod="${k}">${l}</button>`).join('');
$r('mods').onclick=e=>{const b=e.target.closest('[data-mod]');if(b)setMod(b.dataset.mod)};
{const m=localStorage.getItem('svModule');setMod(m=='sv'||!m?'sv':'rm')}
})();
