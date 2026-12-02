'use strict';
/* Ek formüller ve değer olarak yazılan araçlar */
const numsIn=(w,c)=>{const o=[];for(let i=0;i<w.N;i++){const v=cellVal(c,i);if(typeof v==='number')o.push(v)}return o};
const avgOf=a=>a.reduce((x,y)=>x+y,0)/a.length;
const stdevS=a=>{const m=avgOf(a);return Math.sqrt(a.reduce((x,y)=>x+(y-m)*(y-m),0)/(a.length-1))};
function valTool(group,label,suffix,extra,make){
  return {group,label,valueOnly:true,fields:[{k:'x',t:'col',label:'Sütun'},...(extra||[])],
    build(p,w){const c=wsOf(w,p.x),f=make(p,w,c);return {header:`${p.x} ${suffix}`.trim(),valueOnly:true,value:i=>{const v=cellVal(c,i);return isErr(v)?v:f(v,i)},formula:()=>''}}};
}
function patternHit(s,pat){
  // # rakam, ? harf, * herhangi bir karakter. Sabit uzunluklu kalıp.
  const test=(ch,p)=>p==='#'?/\d/.test(ch):p==='?'?/\p{L}/u.test(ch):p==='*'?true:ch===p;
  for(let i=0;i+pat.length<=s.length;i++){let ok=true;for(let j=0;j<pat.length;j++)if(!test(s[i+j],pat[j])){ok=false;break}if(ok)return s.slice(i,i+pat.length)}
  return '';
}
function validSerialDate(v){return typeof v==='number'&&v>=1&&v<2958466}
Object.assign(FX,{
  sentence:simple('Metin','Cümle düzeni','cümle düzeni',v=>{const s=excelStr(v).toLocaleLowerCase('tr-TR');return s?s[0].toLocaleUpperCase('tr-TR')+s.slice(1):''},r=>`UPPER(LEFT(${r},1))&LOWER(MID(${r},2,LEN(${r})))`),
  addfix:{group:'Metin',label:'Başa veya sona ekle',fields:[{k:'x',t:'col',label:'Sütun'},{k:'a',t:'text',label:'Başa',def:''},{k:'b',t:'text',label:'Sona',def:''}],
    build(p,w){const c=wsOf(w,p.x),a=p.a||'',b=p.b||'';return oneCol(p,w,v=>a+excelStr(v)+b,x=>`${quoteText(a)}&${x}&${quoteText(b)}`,'eklenmiş')}},
  dedupeIn:valTool('Metin','Hücrede tekrarları kaldır','tekrarsız',[{k:'sep',t:'text',label:'Ayraç',def:','}],(p)=>{const sep=p.sep||',';return v=>[...new Set(excelStr(v).split(sep).map(x=>x.trim()).filter(Boolean))].join(sep+' ')}),
  patternFind:valTool('Ayıklama ve maskeleme','Desenle bul','desen',[{k:'pat',t:'text',label:'Kalıp: # rakam, ? harf, * herhangi',def:'##-??'}],(p)=>{const pat=p.pat||'';return v=>patternHit(excelStr(v),pat)}),
  dateCheck:{group:'Tarih',label:'Tarih kontrolü',fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>{const c=wsOf(w,p.x);return {header:`${p.x} kontrol`,value:i=>{const v=cellVal(c,i);if(v===null||v==='')return 'Boş';if(isErr(v))return 'Hatalı';return typeof v==='number'&&validSerialDate(v)?'Tarih':'Tarih değil'},formula:r=>{const x=rowRef(w,c,r);return `IF(${x}="","Boş",IF(ISERROR(${x}),"Hatalı",IF(ISNUMBER(${x}),"Tarih","Tarih değil")))`}}}},
  yearQuarter:{group:'Tarih',label:'Yıl ve çeyrek (2024-Ç1)',fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:`${serialPart(n,'y')}-Ç${Math.ceil(serialPart(n,'m')/3)}`},r=>`YEAR(${r})&"-Ç"&ROUNDUP(MONTH(${r})/3,0)`,'çeyrek etiketi')},
  monthStart:{group:'Tarih',label:'Ay başı',fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:n-serialPart(n,'d')+1},r=>`${r}-DAY(${r})+1`,'ay başı',{numFmt:'dd.mm.yyyy'})},
  movingAvg:{group:'Sayı',label:'Hareketli ortalama',fields:[{k:'x',t:'col',label:'Sayı sütunu'},{k:'n',t:'int',label:'Kaç satır',def:'3'}],
    build(p,w){const c=wsOf(w,p.x),n=Math.max(2,parseInt(p.n,10)||3),L=colLetter(idxOf(w,c));return {header:`${p.x} ${n} satır ortalaması`,value:i=>{if(i<n-1)return '';const a=[];for(let k=i-n+1;k<=i;k++){const v=cellVal(c,k);if(typeof v==='number')a.push(v)}return a.length?avgOf(a):''},formula:r=>r-2<n-1?'""':`AVERAGE(${prefixFor(colSheet(w,c))}$${L}${r-n+1}:$${L}${r})`}}},
  prevDiff:{group:'Sayı',label:'Önceki satırdan fark',fields:[{k:'x',t:'col',label:'Sayı sütunu'}],build(p,w){const c=wsOf(w,p.x),L=colLetter(idxOf(w,c));return {header:`${p.x} fark`,value:i=>{if(i===0)return '';const a=cellVal(c,i),b=cellVal(c,i-1);return typeof a==='number'&&typeof b==='number'?a-b:''},formula:r=>r===2?'""':`${prefixFor(colSheet(w,c))}$${L}${r}-${prefixFor(colSheet(w,c))}$${L}${r-1}`}}},
  zscore:{group:'İstatistik',label:'Z puanı',fields:[{k:'x',t:'col',label:'Sayı sütunu'}],build(p,w){const c=wsOf(w,p.x),a=numsIn(w,c),m=avgOf(a),s=stdevS(a);return {header:`${p.x} z puanı`,numFmt:'0.00',value:i=>{const v=cellVal(c,i);return typeof v==='number'?(v-m)/s:''},formula:r=>{const x=rowRef(w,c,r),R=absRange(w,c);return `IF(ISNUMBER(${x}),(${x}-AVERAGE(${R}))/STDEV(${R}),"")`}}}},
  outlier:{group:'İstatistik',label:'Aykırı değer (3 standart sapma)',fields:[{k:'x',t:'col',label:'Sayı sütunu'}],build(p,w){const c=wsOf(w,p.x),a=numsIn(w,c),m=avgOf(a),s=stdevS(a);return {header:`${p.x} aykırı mı`,value:i=>{const v=cellVal(c,i);return typeof v==='number'?(Math.abs(v-m)>3*s?'Aykırı':'Normal'):''},formula:r=>{const x=rowRef(w,c,r),R=absRange(w,c);return `IF(ISNUMBER(${x}),IF(ABS(${x}-AVERAGE(${R}))>3*STDEV(${R}),"Aykırı","Normal"),"")`}}}},
  normalize:{group:'İstatistik',label:'0 ile 1 arasına ölçekle',fields:[{k:'x',t:'col',label:'Sayı sütunu'}],build(p,w){const c=wsOf(w,p.x),a=numsIn(w,c),mn=Math.min(...a),mx=Math.max(...a);return {header:`${p.x} ölçekli`,numFmt:'0.00',value:i=>{const v=cellVal(c,i);return typeof v==='number'?(mx>mn?(v-mn)/(mx-mn):0):''},formula:r=>{const x=rowRef(w,c,r),R=absRange(w,c);return `IF(ISNUMBER(${x}),(${x}-MIN(${R}))/(MAX(${R})-MIN(${R})),"")`}}}},
  percentRank:{group:'İstatistik',label:'Yüzdelik sıra',fields:[{k:'x',t:'col',label:'Sayı sütunu'}],build(p,w){const c=wsOf(w,p.x),a=numsIn(w,c).sort((x,y)=>x-y),n=a.length;return {header:`${p.x} yüzdelik`,numFmt:'0.0%',value:i=>{const v=cellVal(c,i);if(typeof v!=='number'||n<2)return '';let k=a.indexOf(v);return Math.floor(k/(n-1)*1000)/1000},formula:r=>{const x=rowRef(w,c,r);return `IF(ISNUMBER(${x}),PERCENTRANK(${absRange(w,c)},${x}),"")`}}}},
  groupShare:{group:'Grup hesabı',label:'Grup içindeki pay',fields:[{k:'x',t:'col',label:'Sayı sütunu'},{k:'g',t:'col',label:'Grup sütunu'}],build(p,w){const c=wsOf(w,p.x),g=wsOf(w,p.g),t=new Map();for(let i=0;i<w.N;i++){const v=cellVal(c,i),k=cellVal(g,i);if(typeof v==='number')t.set(k,(t.get(k)||0)+v)}return {header:`${p.x} ${p.g} içi pay`,numFmt:'0.0%',value:i=>{const v=cellVal(c,i),s=t.get(cellVal(g,i));return typeof v==='number'&&s?v/s:''},formula:r=>{const x=rowRef(w,c,r);return `IFERROR(${x}/SUMIF(${absRange(w,g)},${rowRef(w,g,r)},${absRange(w,c)}),"")`}}}},
  groupRank:{group:'Grup hesabı',label:'Grup içindeki sıra',fields:[{k:'x',t:'col',label:'Sayı sütunu'},{k:'g',t:'col',label:'Grup sütunu'}],build(p,w){const c=wsOf(w,p.x),g=wsOf(w,p.g),t=new Map();for(let i=0;i<w.N;i++){const v=cellVal(c,i),k=cellVal(g,i);if(typeof v==='number'){if(!t.has(k))t.set(k,[]);t.get(k).push(v)}}return {header:`${p.x} ${p.g} içi sıra`,numFmt:'0',value:i=>{const v=cellVal(c,i);return typeof v==='number'?1+t.get(cellVal(g,i)).filter(x=>x>v).length:''},formula:r=>{const x=rowRef(w,c,r);return `IF(ISNUMBER(${x}),COUNTIFS(${absRange(w,g)},${rowRef(w,g,r)},${absRange(w,c)},">"&${x})+1,"")`}}}},
  groupRun:{group:'Grup hesabı',label:'Grup içinde birikimli',fields:[{k:'x',t:'col',label:'Sayı sütunu'},{k:'g',t:'col',label:'Grup sütunu'}],build(p,w){const c=wsOf(w,p.x),g=wsOf(w,p.g),run=[],t=new Map();for(let i=0;i<w.N;i++){const v=cellVal(c,i),k=cellVal(g,i);if(typeof v==='number')t.set(k,(t.get(k)||0)+v);run.push(t.get(k)||0)}const Lg=colLetter(idxOf(w,g)),Lc=colLetter(idxOf(w,c)),pg=prefixFor(colSheet(w,g)),pc=prefixFor(colSheet(w,c));return {header:`${p.x} ${p.g} içi birikimli`,value:i=>run[i],formula:r=>`SUMIF(${pg}$${Lg}$2:$${Lg}${r},${pg}$${Lg}${r},${pc}$${Lc}$2:$${Lc}${r})`}}},
  groupCount:{group:'Grup hesabı',label:'Gruptaki kayıt sayısı',fields:[{k:'x',t:'col',label:'Grup sütunu'}],build(p,w){const c=wsOf(w,p.x),t=new Map();for(let i=0;i<w.N;i++){const k=cellVal(c,i);t.set(k,(t.get(k)||0)+1)}return {header:`${p.x} kayıt sayısı`,numFmt:'0',value:i=>t.get(cellVal(c,i)),formula:r=>`COUNTIF(${absRange(w,c)},${rowRef(w,c,r)})`}}},
  margin:{group:'Sayı',label:'Oran veya marj (A / B)',fields:[{k:'x',t:'col',label:'Pay (A)'},{k:'y',t:'col',label:'Payda (B)'}],build(p,w){const a=wsOf(w,p.x),b=wsOf(w,p.y);return {header:`${p.x} / ${p.y}`,numFmt:'0.0%',value:i=>{const x=cellVal(a,i),y=cellVal(b,i);return typeof x==='number'&&typeof y==='number'&&y!==0?x/y:''},formula:r=>`IFERROR(${rowRef(w,a,r)}/${rowRef(w,b,r)},"")`}}},
  contains:{group:'Mantık',label:'Metin içeriyor mu',fields:[{k:'x',t:'col',label:'Sütun'},{k:'a',t:'text',label:'Aranan',def:''}],build(p,w){const c=wsOf(w,p.x),a=p.a||'';return {header:`${p.x} içeriyor mu`,value:i=>excelStr(cellVal(c,i)).toLocaleLowerCase('tr-TR').includes(a.toLocaleLowerCase('tr-TR'))?'Evet':'Hayır',formula:r=>`IF(ISNUMBER(SEARCH(${quoteText(a)},${rowRef(w,c,r)})),"Evet","Hayır")`}}},
  bucket:{group:'Mantık',label:'Aralık grubu (0-10, 10-20)',fields:[{k:'x',t:'col',label:'Sayı sütunu'},{k:'n',t:'int',label:'Aralık genişliği',def:'10'}],build(p,w){const c=wsOf(w,p.x),n=Math.max(1,parseInt(p.n,10)||10);return {header:`${p.x} aralığı`,value:i=>{const v=cellVal(c,i);if(typeof v!=='number')return '';const b=Math.floor(v/n)*n;return `${b}-${b+n}`},formula:r=>{const x=rowRef(w,c,r);return `IF(ISNUMBER(${x}),FLOOR(${x},${n})&"-"&(FLOOR(${x},${n})+${n}),"")`}}}},
  pctOfMax:{group:'Sayı',label:'En büyüğe oran',fields:[{k:'x',t:'col',label:'Sayı sütunu'}],build(p,w){const c=wsOf(w,p.x),mx=Math.max(...numsIn(w,c));return {header:`${p.x} en büyüğe oran`,numFmt:'0.0%',value:i=>{const v=cellVal(c,i);return typeof v==='number'&&mx?v/mx:''},formula:r=>`IFERROR(${rowRef(w,c,r)}/MAX(${absRange(w,c)}),"")`}}}
});
/* Tablolar: özetle ve çoklu arama */
function groupSummary(w,keys,cols,agg){
  const m=new Map(),ks=keys.map(n=>wsOf(w,n)),cs=cols.map(n=>wsOf(w,n));
  for(let i=0;i<w.N;i++){
    const kv=ks.map(c=>textOf(c,i));if(kv.some(x=>x===''))continue;
    const key=kv.join('\u0000');let e=m.get(key);
    if(!e){e={kv,n:0,sum:cs.map(()=>0),cnt:cs.map(()=>0),mx:cs.map(()=>-Infinity),mn:cs.map(()=>Infinity)};m.set(key,e)}
    e.n++;
    cs.forEach((c,j)=>{const v=c.values[i];if(typeof v==='number'){e.sum[j]+=v;e.cnt[j]++;e.mx[j]=Math.max(e.mx[j],v);e.mn[j]=Math.min(e.mn[j],v)}});
  }
  const val=(e,j)=>agg==='mean'?(e.cnt[j]?e.sum[j]/e.cnt[j]:null):agg==='max'?(e.cnt[j]?e.mx[j]:null):agg==='min'?(e.cnt[j]?e.mn[j]:null):e.sum[j];
  return [...m.values()].map(e=>[...e.kv,e.n,...cs.map((_,j)=>val(e,j))]);
}
function multiLookup(w,o,key,lkey,ret,sep){
  const a=wsOf(w,key),b=wsOf(o,lkey),c=wsOf(o,ret),m=new Map();
  for(let i=0;i<o.N;i++){const k=textOf(b,i);if(k==='')continue;if(!m.has(k))m.set(k,[]);const v=textOf(c,i);if(v!==''&&!m.get(k).includes(v))m.get(k).push(v)}
  const rows=[];
  for(let i=0;i<w.N;i++){const k=textOf(a,i);const l=m.get(k)||[];rows.push([k,l.length,l.join(sep)])}
  return rows;
}
TOOL_LIST.find(x=>x[0]==='Özet ve dönüştürme')[1].unshift(['groupby','Grupla ve özetle'],['multilookup','Çoklu arama']);
Object.assign(TOOL_VIEWS,{
  groupby(body,w){
    const p=TOOLS.p;p.keys=p.keys||new Set();p.vals=p.vals||new Set();p.agg=p.agg||'sum';
    const box=(set,cols)=>el('div',{class:'perfbar'},cols.map(c=>{const i=el('input',{type:'checkbox',onchange:e=>{e.target.checked?set.add(c.name):set.delete(c.name);TOOLS.res=null}});i.checked=set.has(c.name);return el('label',{class:'toggle'},i,el('span',{text:c.name}))}));
    const sel=el('select',{onchange:e=>{p.agg=e.target.value;TOOLS.res=null}},[['sum','Toplam'],['mean','Ortalama'],['max','En büyük'],['min','En küçük']].map(([v,t])=>el('option',{value:v,text:t})));sel.value=p.agg;
    body.append(el('h3',{text:'Grupla ve özetle'}),el('p',{class:'finding',text:'Grup sütunları'}),box(p.keys,w.cols.filter(c=>c.type!=='number')),el('p',{class:'finding',text:'Hesaplanacak sayı sütunları'}),box(p.vals,w.cols.filter(c=>c.type==='number')),
      el('div',{class:'fxform'},el('label',{class:'field'},el('span',{text:'Hesap'}),sel)),
      el('div',{class:'fxactions'},runBtn('Özetle',()=>{
        if(!p.keys.size) throw new Error('En az bir grup sütunu seç.');
        const k=[...p.keys],v=[...p.vals],rows=groupSummary(w,k,v,p.agg).sort((a,b)=>(b[k.length+1]||0)-(a[k.length+1]||0)),names={sum:'Toplam',mean:'Ortalama',max:'En büyük',min:'En küçük'};
        TOOLS.res=toolResult('Özet',[...k,'Kayıt',...v.map(n=>`${names[p.agg]} ${n}`)],rows,{sheet:'Ozet',table:`${w.label} özet`,num:k.map((_,i)=>k.length+i).slice(0,0).concat(Array.from({length:v.length+1},(_,i)=>k.length+i)),note:`${fmtInt(rows.length)} grup.`});
      })));
    if(TOOLS.res) body.append(TOOLS.res);
  },
  multilookup(body,w){
    const gs=groupsOn(),p=TOOLS.p;
    if(gs.length<2){body.append(el('h3',{text:'Çoklu arama'}),el('p',{class:'fxnote',text:'Bunun için en az iki tablo gerekir.'}));return}
    if(!gs.includes(p.g)||p.g===w.g) p.g=gs.find(g=>g!==w.g);
    const o=getWS(p.g);
    if(!p.y||!wsOf(o,p.y)) p.y=o.cols[0].name;
    if(!p.r||!wsOf(o,p.r)) p.r=(o.cols[1]||o.cols[0]).name;
    if(!p.x||!wsOf(w,p.x)) p.x=w.cols[0].name;
    const gsel=el('select',{onchange:e=>{p.g=e.target.value;p.y=null;p.r=null;TOOLS.res=null;renderTools()}},gs.filter(g=>g!==w.g).map(g=>el('option',{value:g,text:getWS(g).label})));gsel.value=p.g;
    body.append(el('h3',{text:'Çoklu arama'}),el('p',{class:'finding',text:'DÜŞEYARA yalnız ilk eşleşmeyi getirir. Bu araç bütün eşleşmeleri tek hücrede birleştirir.'}),
      el('div',{class:'fxform'},colSelect(w,'Aranacak sütun',p.x,v=>{p.x=v;TOOLS.res=null;renderTools()}),el('label',{class:'field'},el('span',{text:'Hangi tabloda'}),gsel),colSelect(o,'Karşılık sütunu',p.y,v=>{p.y=v;TOOLS.res=null;renderTools()}),colSelect(o,'Getirilecek sütun',p.r,v=>{p.r=v;TOOLS.res=null;renderTools()})),
      el('div',{class:'fxactions'},runBtn('Getir',()=>{
        const rows=multiLookup(w,o,p.x,p.y,p.r,', ');
        TOOLS.res=toolResult('Çoklu arama',[p.x,'Eşleşme',p.r],rows,{sheet:'Coklu',table:`${w.label} çoklu arama`,num:[1],plain:[1],note:`${fmtInt(rows.filter(r=>r[1]>0).length)} satır eşleşti.`});
      })));
    if(TOOLS.res) body.append(TOOLS.res);
  }
});
