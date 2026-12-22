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
const numCell=v=>typeof v==='number'||(typeof v==='string'&&(looksNumeric(v)||parseDateLoose(v)!==null));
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
  const w=Math.max(0,...rows.slice(0,300).map(r=>r.length));if(w<5||rows.length>20000) return [rows];
  const used=new Array(w).fill(0);rows.forEach(r=>{for(let c=0;c<w;c++)if(!isBlank(r[c]))used[c]++});
  const seg=[];let s=-1;
  for(let c=0;c<=w;c++){if(c<w&&used[c]){if(s<0)s=c}else if(s>=0){seg.push([s,c]);s=-1}}
  if(seg.length<2||seg.length>6||seg.some(([a,b])=>b-a<2)) return [rows];
  const parts=seg.map(([a,b])=>rows.map(r=>{const o=r.slice(a,b);o.no=r.no;if(r.cur){o.cur={};Object.keys(r.cur).forEach(k=>{if(+k>=a&&+k<b)o.cur[+k-a]=r.cur[k]})}return o}));
  const hi=parts.map(p=>p.findIndex((_,i)=>headAt(p,i)));
  if(hi.some(h=>h<0||h!==hi[0])) return [rows];
  const heads=parts.map((p,k)=>p[hi[k]].filter(v=>!isBlank(v)).map(fold)),len=parts.map(p=>p.filter(r=>rowFill(r)).length);
  const twin=heads.some((h,i)=>heads.some((g,j)=>j>i&&g.some(x=>h.includes(x))));
  return twin||Math.max(...len)-Math.min(...len)>=2?parts:[rows];
}
/* Sayfayı tablolara ayırır. Başlığı aynı olan parçalar tek tabloda toplanır; üstlerindeki ad "Bölüm" sütunu olur */
function splitTables(rows){
  const parts=splitSide(rows).flatMap(splitVert);
  if(parts.length<2) return [{rows,title:null}];
  const by=new Map();
  parts.forEach(p=>{const k=p.head===undefined?'#'+by.size:headKey(p.rows[p.head]);if(!by.has(k))by.set(k,[]);by.get(k).push(p)});
  const out=[...by.values()].map(g=>{
    if(g.length===1) return {rows:g[0].rows,title:g[0].title,joined:1};
    const names=g.map(p=>p.title),named=names.every(Boolean)&&new Set(names.map(fold)).size===g.length;
    const res=[];
    g.forEach((p,k)=>{p.rows.slice(k?p.head+1:p.head).forEach((r,i)=>{const o=r.slice();o.no=r.no;
      if(r.cur){o.cur=named?Object.fromEntries(Object.entries(r.cur).map(([c,v])=>[+c+1,v])):r.cur}
      if(named) o.unshift(!k&&!i?tt('Bölüm','Section'):rowFill(r)?p.title:null);res.push(o)})});
    return {rows:res,title:null,joined:g.length,named};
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
  const top=Math.max(...use.map(q=>q.mx));if(top<3) return null;
  const set=new Set(use.map(q=>q.c)),keep=names.map((_,c)=>c).filter(c=>!set.has(c)),has=new Set(keep.map(c=>fold(names[c])));
  let qn=tt('Soru','Question'),pn=tt('Puan','Score');while(has.has(fold(qn)))qn+=' 2';while(has.has(fold(pn)))pn+=' 2';
  if(data.length*use.length>1.5e6) return null;
  const out=[];data.forEach(r=>use.forEach(q=>{if(!isMissing(r[q.c]))out.push([...keep.map(c=>r[c]),names[q.c],r[q.c]])}));
  const ids=keep.filter(c=>{const s=new Set();return data.every(r=>typeof r[c]==='number'&&Number.isInteger(r[c])&&!s.has(r[c])&&s.add(r[c]))}).map(c=>names[c]);
  return {names:[...keep.map(c=>names[c]),qn,pn],data:out,ids,nums:[pn],survey:{people:data.length,questions:use.length,top},
    notes:[{k:tt('Yan yana sorular:','Side-by-side questions:'),t:tt(`${use.length} soru satırlara çevrildi; puanlar toplanmaz, ortalaması alınır.`,`${use.length} questions were turned into rows; scores are averaged, not added.`)}]};
}

/* ---------- Raporun kendi toplamlarını denetleme ---------- */
/* Raporda yazan her toplam satırlardan yeniden hesaplanır. nos: satırların Excel'deki sıra numarası */
function auditTotals(names,data,nos){
  if(data.length<3||data.length>200000) return null;
  const n=names.length,txt=data.map(r=>r.filter(v=>typeof v==='string'&&v.trim()).slice(0,3));
  const known=new Set();data.forEach(r=>r.slice(0,4).forEach(v=>{if(typeof v==='string'&&v&&known.size<20000)known.add(fold(v))}));
  const kind=txt.map(t=>{for(const v of t){const f=fold(v);if(/^(genel toplam|grand total)$/.test(f))return {g:1};if(TOTAL_RE.test(f))return {t:1};
    if(TOTAL_END.test(f)||/^toplam /.test(f)){const a=f.replace(TOTAL_END,'').replace(/^toplam /,'');if(a!==f&&known.has(a))return {s:a}}}return null});
  const numCols=[];
  names.forEach((nm,c)=>{const tk=tokens(nm);if(tk.some(t=>ID_TOKENS.has(t))||nonAdd({name:nm,unit:''})) return;
    let a=0,b=0;const st=[];data.forEach((r,i)=>{if(kind[i])return;const v=r[c];if(isMissing(v))return;a++;if(typeof v==='number')b++;else if(looksNumeric(v))st.push(i)});
    if(a&&(b+st.length)/a>=.85) numCols.push({c,st:b>=st.length?st:[]})});
  if(!numCols.length) return null;
  let vote={',':0,'.':0};data.slice(0,500).forEach(r=>numCols.forEach(({c})=>{const v=r[c];if(typeof v==='string'){const d=decimalVote(v);if(d===','||d==='.')vote[d]++}}));
  const dec=vote['.']>vote[',']?'.':',',N=v=>isMissing(v)?null:typeof v==='number'?v:looksNumeric(v)?parseNum(v,dec):null;
  const res={ok:0,bad:[]},eq=(a,b)=>Math.abs(a-b)<=Math.max(.05,Math.abs(b)*1e-6);
  const label=i=>txt[i].find(v=>TOTAL_RE.test(fold(v))||TOTAL_END.test(fold(v))||/^toplam /.test(fold(v)))||tt('Toplam','Total');
  /* Farkın nedeni: metin olarak yazılmış sayı ya da toplama girmemiş tek satır */
  const why=(rowsI,nc,diff)=>{
    const ts=nc.st.filter(i=>rowsI.includes(i));
    if(ts.length){const s=ts.reduce((a,i)=>a+(N(data[i][nc.c])||0),0);if(eq(-diff,s))return tt(`${ts.length===1?`${nos[ts[0]]}. satırdaki sayı`:`${ts.length} sayı (ilki ${nos[ts[0]]}. satırda)`} metin olarak yazılmış; Excel toplamına girmemiş.`,`${ts.length===1?`The number in row ${nos[ts[0]]} is`:`${ts.length} numbers (first in row ${nos[ts[0]]}) are`} stored as text, so Excel left ${ts.length===1?'it':'them'} out.`)}
    const hit=rowsI.filter(i=>{const v=N(data[i][nc.c]);return v&&eq(-diff,v)});
    if(hit.length===1) return tt(`Fark, ${nos[hit[0]]}. satırdaki değere eşit; toplam formülü o satırı almıyor olabilir.`,`The gap equals the value in row ${nos[hit[0]]}; the total formula may be missing that row.`);
    const dbl=rowsI.filter(i=>{const v=N(data[i][nc.c]);return v&&eq(diff,v)});
    if(dbl.length===1) return tt(`Fark, ${nos[dbl[0]]}. satırdaki değere eşit; o satır iki kez toplanmış olabilir.`,`The gap equals the value in row ${nos[dbl[0]]}; that row may have been added twice.`);
    return '';
  };
  const sum=(R,c)=>R.reduce((a,i)=>a+(N(data[i][c])||0),0);
  let since=[],above=[];
  data.forEach((r,i)=>{const k=kind[i];
    if(!k){since.push(i);above.push(i);return}
    const sets=k.s?(()=>{let S=null;for(let c=0;c<Math.min(4,n)&&!S;c++){const a=above.filter(j=>typeof data[j][c]==='string'&&fold(data[j][c])===k.s);if(a.length)S=a}return [S||since,since]})()
      :k.g?[above]:since.length&&since.length<above.length?[since,above]:[above];
    const got=[];
    numCols.forEach(nc=>{const v=N(r[nc.c]);if(v===null) return;
      const cs=sets.map(S=>({S,s:sum(S,nc.c)})),hit=cs.find(x=>eq(v,x.s));
      if(hit){got.push({ok:1});return}
      const S=cs.slice().sort((a,b)=>Math.abs(v-a.s)-Math.abs(v-b.s))[0];if(!S.S.length) return;
      const xs=S.S.map(j=>N(data[j][nc.c])).filter(x=>x!==null);if(!xs.length) return;
      /* Ortalama ya da en büyük değer yazılmışsa bu bir toplam değildir */
      if(eq(v,S.s/xs.length)||eq(v,Math.max(...xs.slice(0,50000)))||eq(v,xs.length)) return;
      if(!S.s||Math.abs(v-S.s)/Math.abs(S.s)>.5) return;
      got.push({l:String(label(i)),no:nos[i],c:names[nc.c],said:v,calc:S.s,why:why(S.S,nc,v-S.s)})});
    const b=got.filter(x=>!x.ok);
    /* Hiçbiri tutmuyorsa toplamın neyi topladığı yanlış anlaşılmış olabilir: hüküm verilmez */
    if(!(got.length>=3&&b.length===got.length)){res.ok+=got.length-b.length;res.bad.push(...b)}
    if(!k.g) since=[];
  });
  return res;
}
/* Satır toplamı sütunu: yan yana dönemlerin toplamı */
function auditRows(names,data,nos,cols){
  const res={ok:0,bad:[]};
  names.forEach((nm,c)=>{const f=fold(nm);if(cols.includes(c)||!(TOTAL_RE.test(f)||/^yil(lik)? toplam/.test(f))) return;
    const got=[];
    data.forEach((r,i)=>{const v=r[c];if(typeof v!=='number') return;const xs=cols.map(k=>r[k]),nums=xs.filter(x=>typeof x==='number');if(!nums.length) return;
      const s=nums.reduce((a,x)=>a+x,0);if(Math.abs(v-s)<=Math.max(.05,Math.abs(s)*1e-6)){got.push(null);return}
      const t=xs.map((x,k)=>[x,k]).filter(([x])=>typeof x==='string'&&looksNumeric(x));
      const who=r.filter(x=>typeof x==='string'&&!looksNumeric(x)).slice(0,2).join(' · ');
      got.push({l:who||tt('Satır','Row')+' '+nos[i],no:nos[i],c:nm,said:v,calc:s+t.reduce((a,[x])=>a+(parseNum(x,',')||0),0),why:t.length?tt(`${names[cols[t[0][1]]]} değeri metin olarak yazılmış.`,`${names[cols[t[0][1]]]} is stored as text.`):''})});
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
  const more=a.bad.length-3;
  return el('div',{class:'oz-audit bad oz-np',role:'note'},el('b',{text:tt(`Raporunda ${fmtInt(a.bad.length)} toplam tutmuyor${a.ok?` (${fmtInt(a.ok)} toplam tutuyor)`:''}.`,`${fmtInt(a.bad.length)} total${a.bad.length>1?'s':''} in your report do${a.bad.length>1?'':'es'} not add up${a.ok?` (${fmtInt(a.ok)} match)`:''}.`)}),
    el('ul',null,a.bad.slice(0,3).map(b=>el('li',null,el('b',{translate:'no',text:b.l+' '}),auditSay(b)+(b.why?' '+b.why:'')))),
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
  const s=STATE.filters[c.name],sel=s?[...s]:[],codes=new Set(sel.map(v=>curOf(String(v))));
  const pick=v=>{STATE.filters[c.name]=new Set([v]);renderAll()};
  const btns=el('span',{class:'oz-curb oz-np'},c.vals.map(v=>el('button',{type:'button',class:'btn line',translate:'no','aria-pressed':sel.length===1&&sel[0]===v?'true':'false',text:String(v),onclick:()=>pick(v)})));
  if(sel.length&&codes.size===1) return el('p',{class:'oz-cur'},tt('Farklı para birimleri toplanmaz. Bu özet yalnız ','Different currencies are not added together. This summary covers only the '),el('b',{translate:'no',text:sel.join(', ')}),tt(' satırlarını gösteriyor.',' rows.'),btns);
  return el('p',{class:'oz-cur bad'},el('b',{text:tt('Dikkat: farklı para birimleri birlikte toplanıyor. ','Careful: different currencies are being added together. ')}),tt('Tek para birimi seç:','Pick one currency:'),btns);
}
