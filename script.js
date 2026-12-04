const $=id=>document.getElementById(id);
const DIV={FNB:'FOODS',HFD:'FOODS',DETS:'DETS',PP:'PP'};
let data=[],shown=[];
const fmt=n=>n.toLocaleString('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2});
const sel=()=>[...document.querySelectorAll('.dv:checked')].map(c=>c.value);
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const terms=()=>$('q').value.split(',').map(s=>s.trim().toLowerCase()).filter(Boolean);

$('f').onchange=async e=>{
  const all=[...e.target.files],files=all;
  data=[];const seen={},dups=[],info=[];let bad=false;
  for(let fi=0;fi<files.length;fi++){
    const file=files[fi];
    $('m1').className='msg';$('m1').textContent=`Reading file ${fi+1} of ${files.length}...`;
    await new Promise(r=>setTimeout(r,0));
    try{
      const wb=XLSX.read(await file.arrayBuffer(),{type:'array'});
      const sn=wb.SheetNames.find(n=>n.trim().toUpperCase()==='TRANSACTION DETAILS');
      if(!sn)throw new Error('sheet "TRANSACTION DETAILS" not found');
      const a=XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1,defval:''});
      const hi=a.findIndex(r=>r.some(c=>String(c).trim().toUpperCase()==='TRANS REF NO'));
      if(hi<0)throw new Error('header row not found');
      const H=a[hi].map(c=>String(c).trim().toUpperCase());
      const ix=n=>{const i=H.indexOf(n);if(i<0)throw new Error('column missing: '+n);return i};
      const c={plg:ix('TSO PLG'),typ:ix('TRANSACTION TYPE'),ref:ix('TRANS REF NO'),code:ix('RETAILER CODE'),name:ix('RETAILER NAME'),prod:ix('PRODUCT NAME'),mrp:ix('MRP'),qty:ix('QTY/FREE QTY'),tot:ix('TOTAL TUR VALUE'),bill:ix('ADJ BILL REF NO - BILLING'),coll:H.indexOf('ADJ BILL REF NO - COLLECTION')};
      let kept=0;
      for(const r of a.slice(hi+1)){
        if(String(r[c.typ]).trim().toUpperCase()!=='MKT - DMG')continue;
        const plg=String(r[c.plg]).trim().toUpperCase(),ref=String(r[c.ref]).trim();
        if(seen[ref]!==undefined&&seen[ref]!==fi){if(!dups.includes(ref))dups.push(ref);continue}
        seen[ref]=fi;kept++;
        data.push({div:DIV[plg]||plg,code:String(r[c.code]).trim(),name:String(r[c.name]).trim(),ref,
          bill:String(r[c.bill]).trim(),coll:c.coll>=0?String(r[c.coll]).trim():'',prod:String(r[c.prod]).trim(),mrp:+r[c.mrp]||0,qty:+r[c.qty]||0,tot:+r[c.tot]||0});
      }
      info.push(`${esc(file.name)}: ${kept} lines`);
    }catch(err){bad=true;info.push(`${esc(file.name)}: <span class="err">${esc(err.message)}</span>`)}
  }
  const m=$('m1');m.className='msg'+(data.length&&!bad?' ok':'');
  if(!all.length){m.textContent='No file loaded.'}
  else{
    let t=`${data.length} MKT - DMG lines loaded from ${files.length} file(s).<br>${info.join('<br>')}`;
    if(dups.length)t+=`<br>${dups.length} SAT no(s) found in more than one file, first copy kept: ${esc(dups.slice(0,8).join(', '))}${dups.length>8?' ...':''}`;
    m.innerHTML=t;
  }
  render();
};

const fileName=()=>{const n=$('hd').value.replace(/[\\/:*?"<>|]+/g,' ').replace(/\s+/g,' ').trim();return (n||'Market return')+'.pdf'};
const cmp=(a,b)=>a<b?-1:a>b?1:0;
const split=v=>String(v||'').split(',').map(x=>x.trim()).filter(Boolean);
const billHtml=(bills,colls)=>[...bills.map(b=>`<b>${hl(b)}</b>`),...colls.map(c=>`<b><i>${hl(c)} (C)</i></b>`)].join(', ');
function group(rows){
  const byR={};rows.forEach(r=>{((byR[r.code]??={})[r.ref]??=[]).push(r)});
  return Object.keys(byR).sort().map(code=>({code,sats:Object.keys(byR[code]).sort().map(ref=>{
    const ls=byR[code][ref].slice().sort((a,b)=>cmp(a.prod,b.prod));
    return {ref,ls,name:ls[0].name,bills:[...new Set(ls.flatMap(l=>split(l.bill)))],colls:[...new Set(ls.flatMap(l=>split(l.coll)))],tot:ls.reduce((s,l)=>s+l.tot,0)};
  })})).map(R=>({...R,name:R.sats[0].name}));
}
function filtered(){
  const t=terms(),ds=sel(),b=data.filter(x=>ds.includes(x.div));
  if(!t.length)return b;
  const refs=new Set(b.filter(x=>{const h=(x.code+' '+x.name+' '+x.ref+' '+x.bill+' '+x.coll).toLowerCase();return t.some(s=>h.includes(s))}).map(x=>x.ref));
  return b.filter(x=>refs.has(x.ref));
}
function hl(s){
  let h=esc(s);
  for(const t of terms()){const e=esc(t).replace(/[.*+?^${}()|[\]\\]/g,'\\$&');h=h.replace(new RegExp('('+e+')(?![^<]*>)','ig'),'<mark>$1</mark>')}
  return h;
}
function render(){
  shown=filtered();
  const G=group(shown);let h='',sats=0,total=0;
  for(const R of G){
    const rt=R.sats.reduce((a,S)=>a+S.tot,0);
    const rb=[...new Set(R.sats.flatMap(S=>S.bills))],rc=[...new Set(R.sats.flatMap(S=>S.colls))];
    h+=`<div class="box"><div class="bh"><div><b>${hl(R.code)}</b> &nbsp;${hl(R.name)}</div><div>SAT: ${R.sats.map(S=>hl(S.ref)).join(', ')}</div><div>${rb.length||rc.length?'Bill: '+billHtml(rb,rc):''}</div><div class="bt">${fmt(rt)}</div></div>`;
    for(const S of R.sats){
      sats++;total+=S.tot;
      h+=`<div class="sh"><div>SAT: ${hl(S.ref)}</div><div>${S.bills.length||S.colls.length?'Bill: '+billHtml(S.bills,S.colls):''}</div><div class="bt">${fmt(S.tot)}</div></div><table><thead><tr><th>PRODUCT NAME</th><th class="r">MRP</th><th class="r">QTY</th><th class="r">TOTAL</th></tr></thead><tbody>`+
        S.ls.map(l=>`<tr><td>${esc(l.prod)}</td><td class="r">${fmt(l.mrp).replace(/\.00$/,'')}</td><td class="r">${l.qty}</td><td class="r">${fmt(l.tot)}</td></tr>`).join('')+`</tbody></table>`;
    }
    h+=`</div>`;
  }
  $('bx').innerHTML=h;
  $('em').style.display=shown.length?'none':'';
  $('em').textContent=!data.length?'Load an Excel file to see the data.':!sel().length?'Select at least one division.':'No matches.';
  $('sum').innerHTML=[[G.length,'Retailers'],[sats,'SAT nos'],[shown.length,'Lines'],[fmt(total),'Total TUR value']].map(([v,l])=>`<div><b>${v}</b><span>${l}</span></div>`).join('');
  $('dl').disabled=!shown.length;
}

function pdf(rows,ds){
  const {jsPDF}=window.jspdf, doc=new jsPDF({unit:'mm',format:'a4'});
  const M=10,PH=297,BOT=PH-14,FS=6.8,LH=2.9,PAD=0.8;
  const cols=[['code','RETAILER CODE',20],['name','RETAILER NAME',38],['ref','SAT No.',18],['bill','Bill No.',24],['prod','PRODUCT NAME',50],['mrp','MRP',10,1],['qty','QTY',10,1],['tot','TOTAL',20,1]];
  const hdr=[$('hd').value.trim()].filter(Boolean);
  let y=0,retShown=false;
  const wrap=(t,w)=>{doc.setFontSize(FS);return doc.splitTextToSize(String(t||''),w-2*PAD)};
  const billLines=(tk,w)=>{const W=w-2*PAD,out=[[]];let cur=0;doc.setFontSize(FS);
    tk.forEach((t,i)=>{const text=t.text+(i<tk.length-1?',':'');doc.setFont('helvetica',t.i?'bolditalic':'bold');
      const tw=doc.getTextWidth(text),sp=doc.getTextWidth(' ');let ln=out[out.length-1];
      if(ln.length&&cur+sp+tw>W){ln=[];out.push(ln);cur=0}
      cur+=(ln.length?sp:0)+tw;ln.push({text,i:t.i})});
    doc.setFont('helvetica','normal');return out};
  const rowCells=o=>{const r={};cols.forEach(([k,,w])=>{r[k]=o[k]==null?[]:k==='bill'?billLines(o[k],w):wrap(o[k],w)});return r};
  const rowH=r=>Math.max(1,...Object.values(r).map(l=>l.length))*LH+2*PAD;
  function newPage(first){
    if(!first)doc.addPage();
    y=M;retShown=false;
    doc.setFont('helvetica','bold');doc.setFontSize(11);
    hdr.forEach(t=>{doc.text(t,105,y+4,{align:'center'});y+=5.5});
    y+=1.5;
    doc.setFillColor(225,228,232);doc.rect(M,y,190,6,'F');doc.setFontSize(6.8);
    let x=M;cols.forEach(([,t,w,r])=>{r?doc.text(t,x+w-PAD,y+4,{align:'right'}):doc.text(t,x+PAD,y+4);x+=w});
    y+=6;
  }
  function draw(r){
    const h=rowH(r);
    doc.setFont('helvetica','normal');doc.setFontSize(FS);
    let x=M;cols.forEach(([k,,w,right])=>{
      if(k==='bill'){r.bill.forEach((tk,i)=>{let xx=x+PAD;tk.forEach(t=>{doc.setFont('helvetica',t.i?'bolditalic':'bold');doc.text(t.text,xx,y+PAD+2.2+i*LH);xx+=doc.getTextWidth(t.text+' ')});doc.setFont('helvetica','normal')});x+=w;return}
      r[k].forEach((ln,i)=>right?doc.text(ln,x+w-PAD,y+PAD+2.2+i*LH,{align:'right'}):doc.text(ln,x+PAD,y+PAD+2.2+i*LH));x+=w});
    doc.setDrawColor(205);doc.setLineWidth(.1);doc.line(M,y+h,M+190,y+h);
    y+=h;
  }
  const G=group(rows).map(R=>{
    const sats=R.sats.map(S=>{
      const lines=S.ls.map((l,i)=>({prod:l.prod,mrp:fmt(l.mrp).replace(/\.00$/,''),qty:String(l.qty),tot:fmt(l.tot),ref:i?null:S.ref,bill:i?null:[...S.bills.map(b=>({text:b})),...S.colls.map(c=>({text:c+' (C)',i:1}))]}));
      const totRow={prod:'TOTAL '+S.ref,tot:fmt(S.tot)};
      const H=lines.reduce((s,l,i)=>s+rowH(rowCells({...l,code:i?null:R.code,name:i?null:R.name})),0)+rowH(rowCells(totRow));
      return {lines,totRow,H};
    });
    return {...R,sats,H:sats.reduce((s,t)=>s+t.H,0)};
  });
  const avail=BOT-(M+5.5*hdr.length+1.5+6);
  newPage(true);
  for(const R of G){
    if(R.H<=avail&&y+R.H>BOT)newPage();
    for(const S of R.sats){
      if(S.H<=avail&&y+S.H>BOT)newPage();
      S.lines.forEach((l,i)=>{
        let cells=rowCells({...l,code:i?null:R.code,name:i?null:R.name});
        if(y+rowH(cells)>BOT){newPage();cells=rowCells({...l,code:R.code,name:R.name})}
        draw(cells);
      });
      const tc=rowCells(S.totRow);if(y+rowH(tc)>BOT)newPage();
      const h=rowH(tc);
      doc.setFillColor(240,242,245);doc.rect(M,y,190,h,'F');
      doc.setFont('helvetica','bold');doc.setFontSize(FS);
      doc.text(S.totRow.prod,M+20+38+18+24+50-PAD,y+PAD+2.2,{align:'right'});
      doc.text(S.totRow.tot,M+190-PAD,y+PAD+2.2,{align:'right'});
      doc.setDrawColor(150);doc.setLineWidth(.2);doc.line(M,y+h,M+190,y+h);y+=h;
    }
  }
  const n=doc.getNumberOfPages();
  for(let p=1;p<=n;p++){doc.setPage(p);doc.setFont('helvetica','normal');doc.setFontSize(7);doc.setTextColor(110);
    doc.text(`Page ${p} of ${n}`,M+190,PH-7,{align:'right'});doc.text(ds.join(' + '),M,PH-7);doc.setTextColor(0)}
  return {doc,n,ret:G.length};
}

$('dl').onclick=()=>{
  if(!shown.length)return;
  const r=pdf(shown,sel());
  r.doc.save(fileName());
  $('m2').className='msg ok';$('m2').textContent=`PDF created: ${shown.length} lines, ${r.ret} retailers, ${r.n} pages.`;
};
let tmr;$('q').oninput=()=>{clearTimeout(tmr);tmr=setTimeout(render,200)};
document.querySelectorAll('.dv').forEach(c=>c.onchange=render);
$('clr').onclick=e=>{e.preventDefault();$('q').value='';render()};
render();
