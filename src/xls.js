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
