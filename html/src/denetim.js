'use strict';
/* ---------- Raporu parçalarına ayırma ve kendi toplamlarını denetleme ----------
   Bir sayfada birden çok tablo, karışık para birimi, yan yana anket soruları; raporda yazan toplamların satırlarla karşılaştırılması.
   Kurallar Excel eklentisindeki Otodenet.vba ile aynıdır; birini değiştirince ötekini de değiştir. */

const CURRENCY=new Map(Object.entries({'₺':'TL','tl':'TL','try':'TL','turk lirasi':'TL','$':'USD','usd':'USD','dolar':'USD','us$':'USD','dollar':'USD','€':'EUR','eur':'EUR','euro':'EUR','avro':'EUR','£':'GBP','gbp':'GBP','sterlin':'GBP'}));
const curOf=v=>typeof v==='string'?CURRENCY.get(fold(v).trim())||null:null;
/* "1.250,00 TL", "$ 300", "[$€-2] #,##0" */
function curIn(s){
  s=String(s).replace(/\[\$([^\]-]*)[^\]]*\]/g,' $1 ');   /* [$€-2] → €, [$-409] → boş */
  const m=String(s).match(/₺|\$(?!-)|€|£|\b(tl|try|usd|eur|gbp)\b/i);return m?curOf(m[0]):null;
}

/* ---------- Bir sayfada birden çok tablo ---------- */
const rowFill=r=>{let n=0;for(const v of r)if(!isBlank(v))n++;return n};
const headText=v=>typeof v==='string'&&!/^[\s\d.,%₺$€£()-]+$/.test(v)&&!parseDateLoose(v);
const numCell=v=>typeof v==='number'||(typeof v==='string'&&(numShape(v)||parseDateLoose(v)!==null));
/* Yeni bir tablonun başlığı mı: hepsi ayrı metin, altında sayı ya da tarih taşıyan bir satır var */
function headAt(rows,i){
  const r=rows[i],n=rowFill(r);if(n<2) return false;
  const seen=new Set();
  for(const v of r){if(isBlank(v))continue;if(!headText(v))return false;const k=fold(v);if(seen.has(k)||TOTAL_RE.test(k))return false;seen.add(k)}
  const q=rows[i+1];if(!q||rowFill(q)<2) return false;
  let hit=false,out=0;
  for(let c=0;c<q.length;c++){if(isBlank(q[c]))continue;if(isBlank(r[c])){out++;continue}if(numCell(q[c]))hit=true}
  return hit&&out===0;
}
const headKey=r=>r.map(v=>isBlank(v)?'':fold(v)).join('|');
function splitVert(rows){
  if(rows.length>400000) return [{rows,title:null}];
  const starts=[];let head=-1,data=0,gap=true,cand=0;
  for(let i=0;i<rows.length;i++){
    const n=rowFill(rows[i]);
    if(!n){gap=true;cand=i+1;continue}
    if(n===1){if(!gap){cand=i;gap=true}continue}   /* tek hücreli satır: tablonun adı olabilir */
    if(headAt(rows,i)&&(head<0||(data>=1&&(headKey(rows[i])===headKey(rows[head])||(gap&&newKind(rows,head,i)))))){
      starts.push({at:head<0?0:Math.max(cand,starts.length?starts[starts.length-1].h+1:0),h:i});head=i;data=0;gap=false;continue}
    if(head>=0) data++;gap=false;
  }
  if(starts.length<2) return [{rows,title:null}];
  return starts.map((s,k)=>{
    const end=k+1<starts.length?starts[k+1].at:rows.length;
    let title=null;for(let i=s.h-1;i>=s.at;i--){if(rowFill(rows[i])===1){title=String(rows[i].find(v=>!isBlank(v))).replace(/\s+/g,' ').trim();break}if(rowFill(rows[i]))break}
    return {rows:rows.slice(s.at,end),head:s.h-s.at,title};
  });
}
/* Önceki tabloda sayı duran (ya da hiç dolu olmayan) bir sütunda şimdi başlık metni varsa bu ayrı bir tablodur */
function newKind(rows,h,i){
  const r=rows[i];
  for(let c=0;c<r.length;c++){if(isBlank(r[c]))continue;
    let a=0,b=0;for(let k=h+1;k<i&&a<50;k++){const v=rows[k][c];if(isBlank(v))continue;a++;if(numCell(v))b++}
    if(!a||b/a>=.5) return true}
  return false;
}
/* Yan yana iki tablo: arada boş sütun var; adlar tekrar ediyor ya da biri belirgin daha kısa */
function splitSide(rows){
  const w=Math.max(0,enBuyuk(rows.slice(0,300).map(r=>r.length)));if(w<5||rows.length>20000) return [rows];
  const used=new Array(w).fill(0);rows.forEach(r=>{for(let c=0;c<w;c++)if(!isBlank(r[c]))used[c]++});
  const seg=[];let s=-1;
  for(let c=0;c<=w;c++){if(c<w&&used[c]){if(s<0)s=c}else if(s>=0){seg.push([s,c]);s=-1}}
  if(seg.length<2||seg.length>6||seg.some(([a,b])=>b-a<2)) return [rows];
  const parts=seg.map(([a,b])=>rows.map(r=>{const o=r.slice(a,b);o.no=r.no;if(r.cur){o.cur={};Object.keys(r.cur).forEach(k=>{if(+k>=a&&+k<b)o.cur[+k-a]=r.cur[k]})}return o}));
  const hi=parts.map(p=>p.findIndex((_,i)=>headAt(p,i)));
  if(hi.some(h=>h<0||h!==hi[0])) return [rows];
  const heads=parts.map((p,k)=>p[hi[k]].filter(v=>!isBlank(v)).map(fold)),len=parts.map(p=>p.filter(r=>rowFill(r)).length);
  const twin=heads.some((h,i)=>heads.some((g,j)=>j>i&&g.some(x=>h.includes(x))));
  return twin||enBuyuk(len)-enKucuk(len)>=2?parts:[rows];
}
/* Sayfayı tablolara ayırır. Başlığı aynı olan parçalar tek tabloda toplanır; üstlerindeki ad "Bölüm" sütunu olur */
/* CSV'nin alan sayısı denetimi (K4) her tabloda ayrı ve parçalar birleşmeden önce koşar; başlık parçanın içinde aranır */
function csvHead(rows){
  const i=rows.findIndex((r,k)=>headAt(rows,k));if(i>=0) return i;
  const say=new Map();rows.slice(0,500).forEach(r=>{if(rowFill(r))say.set(r.length,(say.get(r.length)||0)+1)});
  const usual=[...say].sort((a,b)=>b[1]-a[1]||b[0]-a[0])[0];
  return usual?Math.max(0,rows.findIndex(r=>rowFill(r)*5>=usual[0]*3)):0;
}
function splitTables(rows){
  const csv=rows.csv,notes=[];
  let side=splitSide(rows);
  if(csv&&side.length>1){const c=csvCheck(rows,csvHead(rows),csv.ayrac);notes.push(...c.notes);if(c.rows!==rows)side=splitSide(c.rows)}
  const parts=side.flatMap(splitVert);
  if(csv&&side.length===1) parts.forEach(p=>{const c=csvCheck(p.rows,p.head===undefined?csvHead(p.rows):p.head,csv.ayrac);p.rows=c.rows;p.csvNotes=c.notes});
  const ek=(o,g)=>{o.csvNotes=[...notes,...g.flatMap(p=>p.csvNotes||[])];return o};
  if(parts.length<2) return [ek({rows:csv&&side.length===1?parts[0].rows:rows,title:null},parts)];
  const by=new Map();
  parts.forEach(p=>{const k=p.head===undefined?'#'+by.size:headKey(p.rows[p.head]);if(!by.has(k))by.set(k,[]);by.get(k).push(p)});
  const out=[...by.values()].map(g=>{
    if(g.length===1) return ek({rows:g[0].rows,title:g[0].title,joined:1},g);
    const names=g.map(p=>p.title),named=names.every(Boolean)&&new Set(names.map(fold)).size===g.length;
    const res=[];
    g.forEach((p,k)=>{p.rows.slice(k?p.head+1:p.head).forEach((r,i)=>{const o=r.slice();o.no=r.no;
      if(r.cur){o.cur=named?Object.fromEntries(Object.entries(r.cur).map(([c,v])=>[+c+1,v])):r.cur}
      if(named) o.unshift(!k&&!i?tt('Bölüm','Section'):rowFill(r)?p.title:null);res.push(o)})});
    return ek({rows:res,title:null,joined:g.length,named},g);
  });
  return out.sort((a,b)=>b.rows.length-a.rows.length);
}

/* ---------- Karışık para birimi ---------- */
/* Tutarların para birimi hücrenin içinde ya da Excel biçiminde duruyorsa ayrı sütuna yazılır; yoksa farklı paralar toplanırdı */
function currencyCol(names,data,body,keep){
  if(names.some((n,c)=>{let a=0,b=0;for(const r of data.slice(0,300)){if(isBlank(r[c]))continue;a++;if(curOf(r[c]))b++}return a&&b/a>=.9})) return null;
  const per=names.map(()=>new Map()),rowCur=new Array(data.length).fill(null);let mixed=false;
  data.forEach((r,i)=>{const cm=body[i]&&body[i].cur;
    for(let c=0;c<names.length;c++){const v=r[c];if(isBlank(v))continue;
      const s=typeof v==='string'?(/\d/.test(v)&&looksNumeric(v)?curIn(v):null):(cm&&cm[keep[c]])||null;
      if(!s) continue;per[c].set(s,(per[c].get(s)||0)+1);
      if(rowCur[i]&&rowCur[i]!==s) mixed=true;rowCur[i]=rowCur[i]||s}});
  const all=new Map();rowCur.forEach(s=>{if(s)all.set(s,(all.get(s)||0)+1)});
  if(all.size<2||mixed) return null;
  let n=tt('Para birimi','Currency');while(names.some(x=>fold(x)===fold(n)))n+=' 2';
  names.push(n);data.forEach((r,i)=>r.push(rowCur[i]));
  return {k:n+':',t:tt('Tutarlar farklı para birimlerinde; birimi hücreden okunup ayrı sütuna yazıldı.','The amounts are in different currencies; the currency was read from the cells into its own column.')};
}
/* Para birimi sütunu: 2-6 farklı değerin hepsi para birimi kodu ve tabloda toplanan bir ölçü var */
function findCurrency(cols){
  const c=cols.find(c=>c.type==='category'&&c.uniq>=2&&c.uniq<=6&&[...c.counts.keys()].every(v=>curOf(String(v))));
  if(!c||!cols.some(x=>x.type==='number'&&!nonAdd(x))) return null;
  return {name:c.name,vals:[...c.counts.entries()].sort((a,b)=>b[1]-a[1]).map(x=>x[0])};
}

/* ---------- Yan yana anket soruları ---------- */
/* Aynı ölçekte (en çok 10) puanlanan soru sütunları: Soru + Puan satırlarına çevrilir, böylece sorular karşılaştırılabilir */
function unpivotSurvey(names,data){
  if(data.length<5) return null;
  const cand=[];
  names.forEach((n,c)=>{
    const t=tokens(n);if(t.some(x=>ID_TOKENS.has(x)||DIM_TOKENS.has(x)||x==='adet'||x==='miktar'||x==='sayi'||x==='sayisi')) return;
    let a=0,mx=-Infinity,mn=Infinity,ok=true;const u=new Set();
    for(const r of data){const v=r[c];if(isMissing(v))continue;a++;if(typeof v!=='number'||!Number.isInteger(v)||v<0||v>10){ok=false;break}u.add(v);if(v>mx)mx=v;if(v<mn)mn=v}
    if(!ok||a<data.length*.5||u.size<3) return;
    const m=n.match(/^(.*?)[\s._-]*(\d{1,3})\s*[.)]?$/)||n.match(/^()\s*(\d{1,3})\s*[.)]/),asks=/\?\s*$/.test(n)||n.trim().split(/\s+/).length>=3;
    cand.push({c,mx,mn,stem:m?fold(m[1]).trim():null,asks});
  });
  if(cand.length<2) return null;
  const st=new Map();cand.forEach(q=>{if(q.stem!==null&&/^(soru|s|q|question|madde|item|ifade)?$/.test(q.stem))st.set(q.stem,(st.get(q.stem)||0)+1)});
  let use=cand.filter(q=>q.asks||(q.stem!==null&&(st.get(q.stem)||0)>=2));
  if(use.length<2) return null;
  const top=enBuyuk(use.map(q=>q.mx));if(top<3) return null;
  const set=new Set(use.map(q=>q.c)),keep=names.map((_,c)=>c).filter(c=>!set.has(c)),has=new Set(keep.map(c=>fold(names[c])));
  let qn=tt('Soru','Question'),pn=tt('Puan','Score');while(has.has(fold(qn)))qn+=' 2';while(has.has(fold(pn)))pn+=' 2';
  if(data.length*use.length>1.5e6) return null;
  const out=[];data.forEach(r=>use.forEach(q=>{if(!isMissing(r[q.c]))out.push([...keep.map(c=>r[c]),names[q.c],r[q.c]])}));
  const ids=keep.filter(c=>{const s=new Set();return data.every(r=>typeof r[c]==='number'&&Number.isInteger(r[c])&&!s.has(r[c])&&s.add(r[c]))}).map(c=>names[c]);
  return {names:[...keep.map(c=>names[c]),qn,pn],data:out,ids,nums:[pn],survey:{people:data.length,questions:use.length,top},
    notes:[{k:tt('Yan yana sorular:','Side-by-side questions:'),t:tt(`${use.length} soru satırlara çevrildi; puanlar toplanmaz, ortalaması alınır.`,`${use.length} questions were turned into rows; scores are averaged, not added.`)}]};
}

/* ---------- Raporun kendi toplamlarını denetleme ---------- */
/* Satır bir toplam satırı mı? Sözcük, satırdaki ilk sayıdan ÖNCE durmalı: gerçek dosyalarda tablonun sağına yazılmış
   "total" notu normal bir satırı toplam sanmaya yol açıyordu. k: g genel, t toplam, s adı bilinen alt toplam, w yalnız adından anlaşılan */
const TOT_START=/^(sub ?total|total|toplam|ara toplam|alt toplam)(?=[\s,:;.\-–(])/;
function totalLabel(r,known,n){
  let k=0;
  for(let c=0;c<(n||r.length)&&k<4;c++){const v=r[c];if(isBlank(v))continue;
    if(typeof v==='number'||(typeof v==='string'&&(numShape(v)&&!/^0\d/.test(v.trim())))) return null;
    if(typeof v!=='string') continue;k++;
    const f=fold(v).replace(/[:.\s]+$/,'').replace(/^((?:grand |sub ?)?total|(?:genel |ara |alt )?toplam)\s*\d$/,'$1');
    if(/^(genel toplam|grand total|genel yekun)$/.test(f)) return {k:'g',t:v};
    if(TOTAL_RE.test(f)||/^(totals|alt toplam|yekun|toplamlar)$/.test(f)) return {k:'t',t:v};
    if(TOTAL_END.test(f)||/^toplam /.test(f)){const a=f.replace(TOTAL_END,'').replace(/^toplam /,'');if(a!==f) return known.has(a)?{k:'s',a,t:v}:{k:'w',t:v}}
    if(TOT_START.test(f)) return {k:'w',t:v};
  }
  return null;
}
const knownWords=data=>{const s=new Set();for(const r of data)for(const v of r.slice(0,4))if(typeof v==='string'&&v&&s.size<20000)s.add(fold(v));return s};
/* Toplanabilen sayı sütunları; st: metin olarak yazılmış sayı satırları */
function sumCols(names,data,skip){
  const out=[];
  names.forEach((nm,c)=>{const tk=tokens(nm);if(tk.some(t=>ID_TOKENS.has(t))||/#/.test(nm)||nonAdd({name:nm,unit:''})) return;
    let a=0,b=0;const st=[];data.forEach((r,i)=>{if(skip(i))return;const v=r[c];if(isMissing(v))return;a++;if(typeof v==='number')b++;else if(looksNumeric(v))st.push(i)});
    if(st.length&&expColumn(data.map(r=>r[c]))) return; /* 10E4, 1E5: kod, toplanmaz */
    if(a&&(b+st.length)/a>=.85) out.push({c,st:b>=st.length?st:[],n:b+st.length})});
  return out;
}
function numReader(data,cols){
  const vote={',':0,'.':0};data.slice(0,500).forEach(r=>cols.forEach(({c})=>{const v=r[c];if(typeof v==='string'&&sepsOk(v)){const d=decimalVote(v);if(d===','||d==='.')vote[d]++}}));
  let dec=vote['.']>vote[',']?'.':',';if(sepRule(sepTally(data.slice(0,500).flatMap(r=>cols.map(({c})=>r[c]))),dec)==='cevir')dec=dec===','?'.':',';return v=>isMissing(v)?null:typeof v==='number'?v:typeof v==='string'&&looksNumeric(v)?parseNum(v,dec):null;
}
/* Üst satırlar: "Batı Marmara" satırı, altındaki beş ilin toplamı. Adında toplam yazmaz; toplanırsa her tutar iki kez sayılır.
   Tek tük rastlantı elenir: satırların en az %60'ı böyle grupların içinde olmalı */
/* named: adı toplam olan bütün satırlar; aşağı doğru aramada "Total pigs" gibi üst satırlar da aday kalır */
function findParents(names,data,strong,named){
  const a=findParentsUp(names,data,strong);if(a) return a;
  /* Toplam, kalemlerin altında ve başka bir adla ("Cash In") yazılmış olabilir: aynı arama sondan başa */
  const n=data.length,b=findParentsUp(names,data.slice().reverse(),named.slice().reverse());if(!b) return null;
  return {parent:new Map([...b.parent].map(([i,k])=>[n-1-i,k.map(x=>n-1-x)])),up:b.up.map(x=>x<0?-1:n-1-x).reverse()};
}
function findParentsUp(names,data,strong){
  const n=data.length;if(n<5||n>20000) return null;
  const all=sumCols(names,data,i=>strong[i]).filter(x=>x.n>=(n-strong.filter(Boolean).length)*.6);if(!all.length) return null;
  const N=numReader(data,all),cols=all.filter(({c})=>{let big=false;for(const r of data){const v=N(r[c]);if(v!==null&&Math.abs(v)>1){big=true;break}}return big&&!data.some((r,i)=>!strong[i]&&!isMissing(r[c])&&N(r[c])===null)}).slice(0,8);
  if(!cols.length) return null;
  const val=data.map(r=>cols.map(({c})=>N(r[c])||0)),neg=val.some(v=>v[0]<0);
  const parent=new Map(),up=new Array(n).fill(-1);
  const tol=(v,k)=>.05+Math.min(k*.5,Math.abs(v)*.002);
  for(let pass=0;pass<3;pass++){
    const L=[];for(let i=0;i<n;i++)if(!strong[i]&&!parent.has(i))L.push(i);
    let found=0;
    for(let a=0;a<L.length;a++){const i=L[a],v=val[i];if(Math.abs(v[0])<(cols.length>1?2:20)) continue;
      const s=new Array(cols.length).fill(0);let end=-1;
      for(let b=a+1,k=1;b<L.length&&k<=150;b++,k++){const w=val[L[b]];for(let c=0;c<s.length;c++)s[c]+=w[c];
        if(k>=2&&Math.abs(s[0]-v[0])<=tol(v[0],k)&&s.every((x,c)=>Math.abs(x-v[c])<=tol(v[c],k))){end=b;break}
        if(!neg&&s[0]>v[0]+tol(v[0],k)) break}
      if(end<0) continue;
      parent.set(i,L.slice(a+1,end+1));found++;if(!pass)for(let b=a+1;b<=end;b++)up[L[b]]=i;a=pass?a:end}
    if(!found) break;
    if(!pass){const kids=up.filter(x=>x>=0).length;if(found<2||(kids+found)/L.length<.6) return null}
  }
  return parent.size?{parent,up}:null;
}
/* Raporda yazan her toplam satırlardan yeniden hesaplanır. nos: satırların Excel'deki sıra numarası.
   drop: veri sayılmaması gereken satırlar (adı "Total Mainline" gibi olan ya da hiç adı olmayan, doğrulanmış toplamlar; tekrar eden döküm) */
function auditTotals(names,data,nos){
  const none={audit:null,drop:new Set(),up:null};
  if(data.length<3||data.length>200000) return none;
  const n=names.length,known=knownWords(data),hasTxt=r=>r.some(v=>typeof v==='string'&&v.trim()&&!numShape(v)),texty=data.filter(hasTxt).length>=data.length*.6;
  /* Tablonun içinde yinelenen yıl başlığı (2025 | 2024 | 2023) kalem değildir, toplama girmez */
  const yearRow=r=>{const v=r.filter(x=>!isBlank(x));return v.length>=2&&v.every(x=>/^(19|20)\d\d$/.test(String(x)))};
  const lab=data.map((r,i)=>{const l=totalLabel(r,known);if(l) return l;
    if(yearRow(r)) return {k:'y'};
    if(texty&&i>1&&!hasTxt(r)&&r.some(v=>typeof v==='number')) return {k:'u',t:tt('Adsız toplam','Unlabelled total')};return null});
  const strong=lab.map(l=>!!l&&l.k!=='w'&&l.k!=='u'),H=findParents(names,data,lab.map(l=>!!l&&l.k!=='w'),lab.map(l=>!!l)),isUp=i=>!!H&&H.parent.has(i);
  const numCols=sumCols(names,data,i=>strong[i]||isUp(i));if(!numCols.length) return {...none,up:H};
  const N=numReader(data,numCols),res={ok:0,bad:[]},drop=new Set(),eq=(a,b)=>Math.abs(a-b)<=Math.max(.05,Math.abs(b)*1e-6);
  const leaf=[],pre=numCols.map(()=>[0]),cnt=numCols.map(()=>[0]);
  const add=i=>{leaf.push(i);numCols.forEach((nc,q)=>{const v=N(data[i][nc.c]);pre[q].push(pre[q][pre[q].length-1]+(v||0));cnt[q].push(cnt[q][cnt[q].length-1]+(v===null?0:1))})};
  let cuts=[0],last=0,prevTot=null;const wrote=numCols.map(()=>null);
  /* Adında toplam yazmayan bölüm toplamı ("Cash In"): altı boş satır, sayıları o bölümün toplamı */
  const hidden=i=>{const m=leaf.length;if(i+1<data.length&&nos[i+1]-nos[i]<2) return false;
    for(const x of new Set([last,cuts[cuts.length-1]])){if(m-x<2) continue;let k=0,big=false,ok=true;
      numCols.forEach((nc,q)=>{const v=N(data[i][nc.c]);if(v===null){if(cnt[q][m]-cnt[q][x]) ok=false;return}if(!(cnt[q][m]-cnt[q][x])) return;if(!eq(v,pre[q][m]-pre[q][x])) ok=false;else if(v){k++;if(Math.abs(v)>=1000)big=true}});
      if(ok&&k&&(big||k>1)) return true}
    return false};
  /* Satırların çoğu dolu, birkaçı tek adlı ("Cash In"): ara toplam olabilir, açıklanamayan fark hata diye yazılmaz */
  const tx=data.map(r=>r.filter(v=>typeof v==='string'&&v.trim()&&!numShape(v)).length);
  const patchy=()=>{let a=0,k=0;for(const j of leaf){a++;if(tx[j]<=1)k++}return k>0&&k/a<=.2};
  const why=(R,nc,diff)=>{
    const S=new Set(R),ts=nc.st.filter(i=>S.has(i));
    if(ts.length){const s=ts.reduce((a,i)=>a+(N(data[i][nc.c])||0),0);if(eq(-diff,s))return {w:'t'+ts[0],s:tt(`${ts.length===1?`${nos[ts[0]]}. satırdaki sayı`:`${ts.length} sayı (ilki ${nos[ts[0]]}. satırda)`} metin olarak yazılmış; Excel toplamına girmemiş.`,`${ts.length===1?`The number in row ${nos[ts[0]]} is`:`${ts.length} numbers (first in row ${nos[ts[0]]}) are`} stored as text, so Excel left ${ts.length===1?'it':'them'} out.`)}}
    const hit=R.filter(i=>{const v=N(data[i][nc.c]);return v&&eq(-diff,v)}),edge=hit.filter(i=>i===R[0]||i===R[R.length-1]);
    const one=hit.length===1?hit[0]:edge.length===1?edge[0]:-1;
    if(one>=0) return {w:'m'+one,s:tt(`Fark, ${nos[one]}. satırdaki değere eşit; toplam formülü o satırı almıyor olabilir.`,`The gap equals the value in row ${nos[one]}; the total formula may be missing that row.`)};
    const dbl=R.filter(i=>{const v=N(data[i][nc.c]);return v&&eq(diff,v)});
    if(dbl.length===1) return {w:'d'+dbl[0],s:tt(`Fark, ${nos[dbl[0]]}. satırdaki değere eşit; o satır iki kez toplanmış olabilir.`,`The gap equals the value in row ${nos[dbl[0]]}; that row may have been added twice.`)};
    return {w:'',s:''};
  };
  data.forEach((r,i)=>{
    if(isUp(i)) return;
    if(((i&&nos[i]-nos[i-1]>1)||!numCols.some(nc=>N(r[nc.c])!==null))&&leaf.length!==cuts[cuts.length-1]) cuts.push(leaf.length);   /* boş satır ya da yalnız başlık satırı bölümü keser */
    const l=lab[i];if(!l){if(hidden(i)){drop.add(i);last=leaf.length;cuts.push(last)}else add(i);return}
    if(l.k==='y'){if(texty) drop.add(i);else add(i);return}
    const m=leaf.length,strongRow=strong[i];
    if(!m||(!strongRow&&m===last&&!cuts.some(x=>x<m&&x!==last))){add(i);return}
    const starts=[...new Set([last,...cuts.slice(-40).reverse(),0])].filter(x=>x<m);
    const byName=l.k==='s'?(()=>{for(let c=0;c<Math.min(4,n);c++){const a=leaf.filter(j=>typeof data[j][c]==='string'&&fold(data[j][c])===l.a);if(a.length)return a}return null})():null;
    const got=[];let vec=[];
    numCols.forEach((nc,q)=>{const v=N(r[nc.c]);if(v===null) return;vec.push(v);
      const sumR=x=>pre[q][m]-pre[q][x],cntR=x=>cnt[q][m]-cnt[q][x];
      if(byName){const s=byName.reduce((a,j)=>a+(N(data[j][nc.c])||0),0);if(eq(v,s)){got.push({ok:1,v,k:byName.length});return}}
      const st=starts.find(x=>cntR(x)&&eq(v,sumR(x)));
      if(st!==undefined){got.push({ok:1,v,k:cntR(st),from:st});return}
      /* Önceki toplamın üstüne devam eden toplam (aradaki bir bölüm bilerek dışarıda) */
      if(wrote[q]!==null&&starts.some(x=>eq(v,wrote[q]+sumR(x)))){got.push({ok:1,v,k:2});return}
      /* Bilanço düzeni: kalemler bir sütunda, toplamları yandaki sütunda */
      if(!cntR(0)||!cntR(last===m?0:last)){for(let p=0;p<numCols.length;p++){if(p===q)continue;const x=starts.find(x=>cnt[p][m]-cnt[p][x]>1&&eq(v,pre[p][m]-pre[p][x]));if(x!==undefined){got.push({ok:1,v,k:2,from:x});return}}return}
      const from=l.k==='g'?0:starts.find(x=>cntR(x))||0;let R=byName||leaf.slice(from);
      let s=byName?byName.reduce((a,j)=>a+(N(data[j][nc.c])||0),0):sumR(from);
      if(!byName&&l.k==='t'&&from){const s0=sumR(0);if(Math.abs(v-s0)<Math.abs(v-s)){s=s0;R=leaf.slice()}}
      const xs=R.map(j=>N(data[j][nc.c])).filter(x=>x!==null);if(!xs.length) return;
      if(!byName&&starts.some(x=>cntR(x)&&eq(v,sumR(x)/cntR(x)))) return;
      if(eq(v,s/xs.length)||eq(v,enBuyuk(xs))||eq(v,xs.length)) return;
      if(!s||Math.abs(v-s)/Math.abs(s)>=.499) return;   /* tam yarısı: aradaki alt toplamlar başka adla yazılmış */
      const y=why(R,nc,v-s);
      const same=!y.w&&res.bad.find(x=>x.c===names[nc.c]&&eq(x.said-x.calc,v-s)&&R.length&&nos[R[0]]<x.no);
      if(same) y.s=tt(`Fark, ${same.no}. satırdaki ${same.l} toplamından geliyor.`,`The gap comes from ${same.l} in row ${same.no}.`);
      if(!y.w&&!y.s&&strongRow){const o=numCols.find(x=>x!==nc&&N(r[x.c])>1&&eq(s-v,N(r[x.c])));if(o) y.s=tt(`Fark, aynı satırdaki ${names[o.c]} toplamına eşit (${ozFmt(N(r[o.c]),null)}); toplamdan bilerek mi düşülmüş, bak.`,`The gap equals the ${names[o.c]} total in the same row (${ozFmt(N(r[o.c]),null)}); check whether it was left out on purpose.`)}
      got.push({l:String(l.t).replace(/\s+/g,' ').trim(),no:nos[i],c:names[nc.c],said:v,calc:s,why:y.s,w:y.w,k:xs.length})});
    const oks=got.filter(x=>x.ok),b=got.filter(x=>!x.ok);
    if(strongRow) numCols.forEach((nc,q)=>{const v=N(r[nc.c]);if(v!==null) wrote[q]=v});
    if(!strongRow){
      /* Adından ya da yerinden toplam sanılan satır ancak sayılar doğrularsa toplamdır */
      const real=l.k==='u'?oks.some(x=>x.k>=2&&Math.abs(x.v)>1)&&(!b.length||oks.filter(x=>Math.abs(x.v)>=100).length>=2):oks.some(x=>Math.abs(x.v)>0);
      /* Kanıt: farkın tamamını tek bir satır açıklamalı; sütunlar farklı satırları gösteriyorsa ya da değer önemsizse rastlantıdır */
      const mw=new Set(b.map(x=>x.w).filter(w=>/^[mt]/.test(w))),proof=!real&&l.k==='w'&&mw.size===1&&b.some(x=>/^[mt]/.test(x.w)&&x.k>=3&&Math.abs(x.said-x.calc)>=Math.abs(x.calc)*.002);
      if(!real&&!proof){
        /* Toplamları tutan bir raporda "Total, receipt effect" gibi doğrulanamayan toplam da kalem değildir; uyarı verilmez */
        if(l.k==='w'&&res.ok>=5&&(m>last||(i&&nos[i]-nos[i-1]===1)||numCols.some((nc,q)=>{const v=N(r[nc.c]);return v!==null&&cnt[q][m]>2&&v>=pre[q][m]&&v>0}))&&TOT_START.test(fold(l.t))&&oks.length+b.length+numCols.filter(nc=>N(r[nc.c])!==null).length){drop.add(i);return}
        add(i);return}
      drop.add(i);res.ok+=oks.length;if(l.k!=='u') res.bad.push(...b.filter(x=>mw.size===1&&/^[mt]/.test(x.w)&&Math.abs(x.said-x.calc)>=Math.abs(x.calc)*.002));
    }else if(!(got.length>=3&&b.length===got.length)){res.ok+=oks.length;res.bad.push(...(patchy()?b.filter(x=>x.w):b))}
    /* Aynı toplam, daha ayrıntılı dökümle yeniden yazılmışsa (önce 5 sektör, sonra 40 kurum) ilk döküm sayılmaz */
    const from=oks.length&&oks.every(x=>x.from===last)?last:null;
    if(prevTot&&from!==null&&from===prevTot.to&&vec.length===prevTot.vec.length&&vec.every((v,q)=>eq(v,prevTot.vec[q]))&&(vec.length>1||Math.abs(vec[0])>1000)) for(let x=prevTot.from;x<prevTot.to;x++) drop.add(leaf[x]);
    prevTot=from!==null?{from,to:m,vec}:null;
    last=m;if(cuts[cuts.length-1]!==m)cuts.push(m);
  });
  const seen=new Set();res.bad.forEach(b=>{if(!b.w)return;const k=b.c+b.w;if(seen.has(k))b.dup=true;seen.add(k)});
  return {audit:res.ok+res.bad.length?res:null,drop,up:H};
}
/* Üst satırlar ve yalnız adından anlaşılan toplamlar veriden çıkar; üst satırın adı "Grup" sütunu olur */
function applyTotals(names,data,body,T){
  const notes=[];if(!T.drop.size&&!T.up) return {data,body,notes};
  const keep=data.map((_,i)=>i).filter(i=>!T.drop.has(i)&&!(T.up&&T.up.parent.has(i)));
  if(T.drop.size) notes.push({k:tt('Ek toplam satırları:','Extra total rows:'),t:tt(`${fmtInt(T.drop.size)} satır, sayıları başka satırların toplamı olduğu için veri sayılmadı.`,`${fmtInt(T.drop.size)} rows were left out because their numbers are sums of other rows.`)});
  if(T.up){
    /* İlk sayıdan önceki son metin: "Bati Anadolu | Batı Anadolu" gibi iki adın yazılışı doğru olanı */
    const name=r=>{let o=null;for(const x of r){if(typeof x==='number'||(typeof x==='string'&&numShape(x)&&o!==null))break;if(typeof x==='string'&&x.trim()&&!numShape(x))o=x}return o};
    let g=tt('Grup','Group');while(names.some(x=>fold(x)===fold(g)))g+=' 2';
    const lab=keep.map(i=>{const u=T.up.up[i];return name(data[u>=0?u:i])}),ex=name(data[T.up.parent.keys().next().value]);
    names.unshift(g);const nd=keep.map((i,q)=>[lab[q],...data[i]]),nb=keep.map(i=>body[i]);
    notes.push({k:tt('Üst satırlar:','Parent rows:'),t:tt(`${fmtInt(T.up.parent.size)} satır (ör. ${ex}) altındaki satırların toplamı; iki kez sayılmasın diye çıkarıldı, adı ${g} sütununa yazıldı.`,`${fmtInt(T.up.parent.size)} rows (e.g. ${ex}) are the sum of the rows below them; they were left out to avoid double counting and became the ${g} column.`)});
    return {data:nd,body:nb,notes,shift:1};
  }
  return {data:keep.map(i=>data[i]),body:keep.map(i=>body[i]),notes};
}
/* Her satırı ayrı bir gösterge olan tablo (gelir, gider, kâr, oran): satırlar birbiriyle toplanmaz */
const IND_RE=/(^|[^a-z])(total|toplam|net|gross|brut|oran|orani|ratio|rate|ortalama|average|margin|marj|marji|profit|kari|kar|income|revenue|gelir|gelirleri|gider|giderleri|maliyet|maliyeti|cost|costs|expense|expenses|index|endeks|per|basina|proportion|share|pay|payi)([^a-z]|$)|%/;
function isIndicator(names,data,keep,vals){
  if(keep.length!==1||data.length<2||data.length>60) return false;
  const L=data.map(r=>r[keep[0]]);if(L.some(v=>typeof v!=='string'||isBlank(v))||new Set(L.map(fold)).size!==L.length) return false;
  const w=L.filter(v=>IND_RE.test(fold(v))).length,mag=data.map(r=>{const x=vals.map(c=>Math.abs(+r[c])).filter(v=>v>0).sort((a,b)=>a-b);return x.length?x[x.length>>1]:null}).filter(v=>v!==null);
  return w>=Math.max(2,L.length*.25)||(mag.some(v=>v<1)&&mag.some(v=>v>=100));
}
/* Satır toplamı sütunu: yan yana dönemlerin toplamı */
function auditRows(names,data,nos,cols){
  const res={ok:0,bad:[]};
  names.forEach((nm,c)=>{const f=fold(nm);if(cols.includes(c)||!(TOTAL_RE.test(f)||/^yil(lik)? toplam/.test(f))) return;
    const got=[];
    data.forEach((r,i)=>{const v=r[c];if(typeof v!=='number') return;const xs=cols.map(k=>r[k]),nums=xs.filter(x=>typeof x==='number');if(!nums.length) return;
      const s=nums.reduce((a,x)=>a+x,0);if(Math.abs(v-s)<=Math.max(.05,Math.abs(s)*1e-6)){got.push(null);return}
      const t=xs.map((x,k)=>[x,k]).filter(([x])=>typeof x==='string'&&looksNumeric(x));
      const who=r.filter(x=>typeof x==='string'&&!numShape(x)).slice(0,2).join(' · ');
      got.push({l:who||tt('Satır','Row')+' '+nos[i],no:nos[i],c:nm,said:v,calc:s+t.reduce((a,[x])=>a+(parseNum(x,textDec(x))||0),0),why:t.length?tt(`${names[cols[t[0][1]]]} değeri metin olarak yazılmış.`,`${names[cols[t[0][1]]]} is stored as text.`):''})});
    const b=got.filter(Boolean);if(got.length&&b.length<=got.length/2){res.ok+=got.length-b.length;res.bad.push(...b)}});
  return res;
}
function auditJoin(list){
  const L=list.filter(Boolean),r={ok:0,bad:[]};L.forEach(x=>{r.ok+=x.ok;r.bad.push(...x.bad)});
  return r.ok+r.bad.length?r:null;
}
const auditSay=b=>{const d=b.said-b.calc;return tt(`${b.no}. satır, ${b.c}: raporda ${fmtNum(b.said)} yazıyor, satırların toplamı ${fmtNum(b.calc)} (${fmtNum(Math.abs(d))} ${d>0?'fazla':'eksik'} yazılmış).`,`Row ${b.no}, ${b.c}: the report says ${fmtNum(b.said)}, the rows add up to ${fmtNum(b.calc)} (${fmtNum(Math.abs(d))} too ${d>0?'high':'low'}).`)};
/* Özetin üstündeki tek satırlık denetim sonucu */
function auditEl(){
  const a=STATE.audit;if(!a) return null;
  if(!a.bad.length) return el('p',{class:'oz-audit ok'},el('b',{text:tt('Toplamlar tutuyor. ','Totals add up. ')}),tt(a.ok===1?'Raporunda yazan toplam satırlardan yeniden hesaplandı, aynı çıktı.':`Raporunda yazan ${fmtInt(a.ok)} toplamın hepsi satırlardan yeniden hesaplandı, aynı çıktı.`,a.ok===1?'The total in your report was recalculated from the rows and matches.':`All ${fmtInt(a.ok)} totals in your report were recalculated from the rows and match.`));
  const more=a.bad.length-Math.min(3,a.bad.filter(b=>!b.dup).length);
  return el('div',{class:'oz-audit bad oz-np',role:'note'},el('b',{text:tt(`Raporunda ${fmtInt(a.bad.length)} toplam tutmuyor${a.ok?` (${fmtInt(a.ok)} toplam tutuyor)`:''}.`,`${fmtInt(a.bad.length)} total${a.bad.length>1?'s':''} in your report do${a.bad.length>1?'':'es'} not add up${a.ok?` (${fmtInt(a.ok)} match)`:''}.`)}),
    el('ul',null,a.bad.filter(b=>!b.dup).slice(0,3).map(b=>el('li',null,el('b',{translate:'no',text:b.l+' '}),auditSay(b)+(b.why?' '+b.why:'')))),
    el('p',{class:'caption',text:tt('Özet, raporda yazan toplamı değil satırların kendisini kullanır.','The summary uses the rows themselves, not the totals written in the report.')+(more>0?tt(` Kalan ${more} tanesi Veri kontrolü'nde.`,` The other ${more} are under Data check.`):'')}));
}
/* Sayfada birden çok tablo varsa hangisinin özetlendiği ve ötekine geçiş */
function partsEl(){
  const cur=MODEL.tables.find(t=>t.on&&t.group===MODEL.active);if(!cur||!cur.split) return null;
  const all=MODEL.tables.filter(t=>t.split===cur.split&&t.on);if(all.length<2) return null;
  return el('p',{class:'oz-cur oz-np'},tt(`Bu sayfada ${all.length} ayrı tablo var; her biri ayrı özetlenir:`,`This sheet holds ${all.length} separate tables; each has its own summary:`),
    el('span',{class:'oz-curb'},all.map(t=>el('button',{type:'button',class:'btn line',translate:'no','aria-pressed':t===cur?'true':'false',text:t.partName,onclick:()=>{MODEL.active=t.group;activate()}}))));
}
/* Para birimleri karışıksa hangi paranın gösterildiği; süzgeç kaldırılmışsa uyarı */
function currencyEl(){
  const c=STATE.cur;if(!c||!STATE.byName.get(c.name)) return null;
  if(c.ind){const cur=[...(STATE.filters[c.name]||[])],one=cur.length===1?cur[0]:null,go=v=>{STATE.filters[c.name]=new Set([v]);renderAll()};
    const ctl=c.vals.length<=6?el('span',{class:'oz-curb oz-np'},c.vals.map(v=>el('button',{type:'button',class:'btn line',translate:'no','aria-pressed':v===one?'true':'false',text:String(v),onclick:()=>go(v)}))):(()=>{const x=el('select',{class:'oz-np',translate:'no','aria-label':tt('Gösterge','Indicator'),onchange:e=>go(e.target.value)},c.vals.map(v=>el('option',{value:v,text:v})));if(one!==null)x.value=one;return x})();
    return el('p',{class:'oz-cur'+(one===null?' bad':'')},tt('Bu tabloda her satır ayrı bir gösterge; birbiriyle toplanmaz. ','Each row in this table is a separate indicator; they are not added together. '),one===null?tt('Birini seç: ','Pick one: '):[tt('Gösterilen: ','Showing: '),el('b',{translate:'no',text:one}),' '],ctl)}
  const s=STATE.filters[c.name],sel=s?[...s]:[],codes=new Set(sel.map(v=>curOf(String(v))));
  const pick=v=>{STATE.filters[c.name]=new Set([v]);renderAll()};
  const btns=el('span',{class:'oz-curb oz-np'},c.vals.map(v=>el('button',{type:'button',class:'btn line',translate:'no','aria-pressed':sel.length===1&&sel[0]===v?'true':'false',text:String(v),onclick:()=>pick(v)})));
  if(sel.length&&codes.size===1) return el('p',{class:'oz-cur'},tt('Farklı para birimleri toplanmaz. Bu özet yalnız ','Different currencies are not added together. This summary covers only the '),el('b',{translate:'no',text:sel.join(', ')}),tt(' satırlarını gösteriyor.',' rows.'),btns);
  return el('p',{class:'oz-cur bad'},el('b',{text:tt('Dikkat: farklı para birimleri birlikte toplanıyor. ','Careful: different currencies are being added together. ')}),tt('Tek para birimi seç:','Pick one currency:'),btns);
}

/* Gösterge tablosunda bütün satırların son dönemi ve değişimi: tek göstergeye bakarken ötekiler kaybolmasın */
function indicatorTable(){
  const c=STATE.cur;if(!c||!c.ind) return null;
  const K=STATE.byName.get(c.name),D=STATE.columns.find(x=>x.type==='date'),M=STATE.columns.find(x=>x.type==='number');if(!K||!D||!M) return null;
  const by=new Map(c.vals.map(v=>[v,new Map()]));for(let i=0;i<STATE.N;i++){const m=by.get(K.values[i]);if(m&&D.values[i]!==null&&M.values[i]!==null)m.set(D.values[i],M.values[i])}
  const fm=v=>v===null||v===undefined?'—':Math.abs(v)<1&&v!==0?new Intl.NumberFormat(I18N_LOC(),{maximumFractionDigits:3}).format(v):fmtCompact(v,null);
  const rows=c.vals.map(v=>{const e=[...by.get(v).entries()].sort((a,b)=>a[0]-b[0]).map(x=>x[1]),n=e.length;return {v,now:n?e[n-1]:null,prev:n>1?e[n-2]:null,s:e.slice(-12)}});
  return el('section',{class:'oz-sec'},el('h3',{text:tt('Bütün göstergeler','All indicators')}),el('div',{class:'tw'},el('table',{class:'t oz-t oz-ind'},
    el('thead',null,el('tr',null,el('th',{translate:'no',text:c.name}),el('th',{class:'n',text:tt('Son dönem','Latest')}),el('th',{class:'n',text:tt('Önceki','Previous')}),el('th',{class:'n',text:tt('Değişim','Change')}),el('th',{text:tt('Seyir','Trend')}))),
    el('tbody',null,rows.map(r=>el('tr',{tabindex:0,onclick:()=>{STATE.filters[c.name]=new Set([r.v]);renderAll()},onkeydown:e=>{if(e.key==='Enter'){STATE.filters[c.name]=new Set([r.v]);renderAll()}}},el('td',{translate:'no',text:r.v}),el('td',{class:'n',text:fm(r.now)}),el('td',{class:'n',text:fm(r.prev)}),el('td',{class:'n',text:r.prev?ozSignPct(ozPct(r.now,r.prev)):'—'}),el('td',null,ozSpark(r.s))))))));
}
