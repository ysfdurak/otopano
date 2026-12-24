'use strict';
/* Eklentideki ek formüller ve Araçlar sekmesi */

/* ---------- Değer dönüşümleri ---------- */
function extractEmail(s){const m=String(s).match(/[A-Za-z0-9._+-]+@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+/);return m?m[0]:''}
function extractUrl(s){const m=String(s).match(/(https?:\/\/|www\.)[^\s<>"]+/i);return m?m[0].replace(/[.,;:)]+$/,''):''}
function extractPhone(s){
  let best='';
  (String(s).match(/[0-9 ()\-+./]{10,}/g)||[]).forEach(r=>{const d=r.replace(/\D/g,'');if(d.length>=10&&d.length<=13&&d.length>best.length)best=d});
  if(best.length===12&&best.startsWith('90')) best=best.slice(2);
  if(best.length===11&&best[0]==='0') best=best.slice(1);
  return best;
}
function extractNumber(s){
  const m=String(s).match(/-?\d+(?:[.,]\d+)*/);
  if(!m) return '';
  const t=m[0],n=parseNum(t,textDec(t));
  return n===null?t:n;
}
function betweenMarks(s,a,b){
  s=String(s);const p=s.indexOf(a);if(p<0) return '';
  const st=p+a.length,q=s.indexOf(b,st);return q<0?'':s.slice(st,q);
}
function maskText(s){
  s=String(s);const a=[...s],n=a.length,p=s.indexOf('@');
  if(p>1) return s[0]+'*'.repeat(p-1)+s.slice(p);
  if(n<=2) return '*'.repeat(n);
  if(n<=5) return a[0]+'*'.repeat(n-1);
  return a.slice(0,2).join('')+'*'.repeat(n-4)+a.slice(-2).join('');
}
function fixMojibake(s){
  return fixMojibakePairs(String(s)).replace(/ð/g,'ğ').replace(/Ð/g,'Ğ').replace(/ý/g,'ı').replace(/Ý/g,'İ').replace(/þ/g,'ş').replace(/Þ/g,'Ş');
}
function threeTr(n){
  const o=['','bir','iki','üç','dört','beş','altı','yedi','sekiz','dokuz'],t=['','on','yirmi','otuz','kırk','elli','altmış','yetmiş','seksen','doksan'];
  let s='';const h=Math.floor(n/100);
  if(h) s+=(h>1?o[h]+' ':'')+'yüz ';
  const r=n%100;
  if(r>=10) s+=t[Math.floor(r/10)]+' ';
  if(r%10) s+=o[r%10]+' ';
  return s;
}
function numberWordsTr(x){
  if(typeof x!=='number'||!isFinite(x)) return '';
  const neg=x<0;x=Math.abs(x);
  let w=Math.floor(x);const fr=Math.round((x-w)*100);
  const sc=['','bin ','milyon ','milyar ','trilyon '],parts=[];
  while(w>=1&&parts.length<5){parts.push(w%1000);w=Math.floor(w/1000)}
  let s=parts.length?'':'sıfır ';
  for(let i=parts.length-1;i>=0;i--){
    if(!parts[i]) continue;
    s+=i===1&&parts[i]===1?sc[1]:threeTr(parts[i])+sc[i];
  }
  if(fr) s+='virgül '+threeTr(fr);
  return (neg?'eksi ':'')+s.trim();
}
function parseBands(rule){
  const parts=String(rule||'').split(';').map(x=>x.trim()).filter(Boolean).map(x=>{
    const i=x.indexOf(':');if(i<0) return null;
    const n=numberLiteral(x.slice(0,i));return n?{n,label:x.slice(i+1).trim()}:null;
  });
  if(!parts.length||parts.some(p=>!p)) throw new Error('Kural anlaşılamadı. Örnek: 90:A;70:B;0:C');
  return parts;
}
const serialOf=v=>{const n=toNum(v);return n};
const serialToDate=n=>new Date(Math.round((n-25569)*864e5));
const dateToSerial=d=>Math.round(d.getTime()/864e5)+25569;
function isoWeek(n){
  const d=serialToDate(Math.floor(n)),day=(d.getUTCDay()+6)%7;
  d.setUTCDate(d.getUTCDate()-day+3);
  const y=Date.UTC(d.getUTCFullYear(),0,4),fd=(new Date(y).getUTCDay()+6)%7;
  return 1+Math.round((d.getTime()-(y-fd*864e5+2*864e5))/(7*864e5));
}
function eDate(n,k){
  const d=serialToDate(Math.floor(n)),y=d.getUTCFullYear(),m=d.getUTCMonth()+k,dd=d.getUTCDate();
  const last=new Date(Date.UTC(y,m+1,0)).getUTCDate();
  return dateToSerial(new Date(Date.UTC(y,m,Math.min(dd,last))));
}
function eoMonth(n,k){const d=serialToDate(Math.floor(n));return dateToSerial(new Date(Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+k+1,0)))}
function netDays(a,b){
  a=Math.floor(a);b=Math.floor(b);
  const sign=a<=b?1:-1;if(a>b)[a,b]=[b,a];
  let c=0;
  for(let n=a;n<=b;n++){const wd=serialToDate(n).getUTCDay();if(wd!==0&&wd!==6)c++}
  return c*sign;
}
const DATE_FMT='dd.mm.yyyy';

/* Değer olarak yazılan araçlar: Excel'de karşılığı olan formül yoktur */
function valueDef(group,label,suffix,fv,extra){
  return {group,label,valueOnly:true,fields:[{k:'x',t:'col',label:'Sütun'},...(extra||[])],
    build(p,w){
      const c=wsOf(w,p.x);
      const fn=fv(p,w,c);
      return {header:`${p.x} ${suffix}`.trim(),valueOnly:true,
        value:i=>{const v=cellVal(c,i);if(isErr(v)||v===null||v==='') return isErr(v)?v:null;return fn(v,i)},
        formula:()=>''};
    }};
}
function numOp(group,label,suffix,fv,ff,opt){
  return {group,label,fields:[{k:'x',t:'col',label:'Sütun'}],
    build:(p,w)=>oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:fv(n)},r=>ff(r),suffix,opt)};
}
function numOpN(group,label,nl,def,suffix,fv,ff,opt){
  return {group,label,fields:[{k:'x',t:'col',label:'Sütun'},{k:'n',t:'text',label:nl,def:String(def)}],
    build(p,w){
      const lit0=numberLiteral(p.n);
      if(!lit0) throw new Error(`${nl}: sayı yaz.`);
      const c=wsOf(w,p.x),hdr=typeof suffix==='function'?suffix(p.n):suffix;
      return {header:`${p.x} ${hdr}`,...opt,
        value:i=>{const v=cellVal(c,i);if(isErr(v))return v;const n=toNum(v);return isErr(n)?n:fv(n,lit0.val)},
        formula:r=>ff(rowRef(w,c,r),lit0.text)};
    }};
}
Object.assign(FX,{
  xlookup:{group:'Arama ve koşullu hesap',label:'ÇAPRAZARA (Excel 365 ve 2021)',help:'Excel 2019 ve öncesinde #AD? hatası verir. Eski sürüm için DÜŞEYARA kullan.',
    fields:[{k:'x',t:'col',label:'Aranacak değer'},{k:'g',t:'group',label:'Hangi listede'},{k:'lk',t:'gcol',g:'g',label:'Listede eşleşen sütun',like:'x'},{k:'ret',t:'gcol',g:'g',label:'Getirilecek sütun'},{k:'fb',t:'text',label:'Bulunamazsa ne yazsın',ph:'Boş bırakırsan #YOK'}],
    build(p,w){
      const b=FX.lookup.build(p,w),o=getWS(p.g),c=wsOf(w,p.x),lk=wsOf(o,p.lk),ret=wsOf(o,p.ret),fb=p.fb?lit(p.fb):null;
      return {...b,formula:r=>`_xlfn.XLOOKUP(${rowRef(w,c,r)},${wholeRef(o,lk)},${wholeRef(o,ret)}${fb?','+fb.text:''})`};
    }},
  countself:{group:'Arama ve koşullu hesap',label:'EĞERSAY: bu değer sütunda kaç kez geçiyor',fields:[{k:'x',t:'col',label:'Sütun'}],
    build(p,w){
      const c=wsOf(w,p.x),m=new Map(),key=v=>lowerTr(excelStr(v));
      for(let i=0;i<w.N;i++){const v=cellVal(c,i);if(v===null||isErr(v))continue;const k=key(v);m.set(k,(m.get(k)||0)+1)}
      return {header:`${p.x} tekrar sayısı`,numFmt:'0',value:i=>{const v=cellVal(c,i);return v===null||isErr(v)?0:m.get(key(v))||0},formula:r=>`COUNTIF(${absRange(w,c)},${rowRef(w,c,r)})`};
    }},
  bands:{group:'Mantık',label:'Aralığa göre not ver (iç içe EĞER)',help:'Büyükten küçüğe yaz, sınır:sonuç biçiminde. Örnek: 90:A;70:B;0:C',
    fields:[{k:'x',t:'col',label:'Sayı sütunu'},{k:'rule',t:'text',label:'Kural',def:'90:A;70:B;0:C'}],
    build(p,w){
      const bands=parseBands(p.rule),c=wsOf(w,p.x);
      return {header:`${p.x} aralığı`,
        value:i=>{const v=cellVal(c,i);if(isErr(v))return v;for(const b of bands){if(compare(v,b.n.val)>=0)return lit(b.label).val}return ''},
        formula:r=>{let f='""';[...bands].reverse().forEach(b=>{f=`IF(${rowRef(w,c,r)}>=${b.n.text},${lit(b.label).text},${f})`});return f}};
    }},
  exact:{group:'Mantık',label:'İki sütun aynı mı (ÖZDEŞ)',fields:[{k:'x',t:'col',label:'Birinci sütun'},{k:'y',t:'col',label:'İkinci sütun'}],
    build(p,w){const a=wsOf(w,p.x),b=wsOf(w,p.y);return {header:'Aynı mı?',
      value:i=>{const x=cellVal(a,i),y=cellVal(b,i);if(isErr(x))return x;if(isErr(y))return y;return excelStr(x)===excelStr(y)?'Aynı':'Farklı'},
      formula:r=>`IF(EXACT(${rowRef(w,a,r)},${rowRef(w,b,r)}),"Aynı","Farklı")`}}},
  clean:simple('Metin','TEMİZ + KIRP','(temiz)',v=>excelStr(v).replace(/[\x00-\x1f]/g,'').replace(/ +/g,' ').trim(),r=>`TRIM(CLEAN(${r}))`),
  substitute:{group:'Metin',label:'YERİNEKOY',fields:[{k:'x',t:'col',label:'Sütun'},{k:'a',t:'text',label:'Değiştirilecek metin'},{k:'b',t:'text',label:'Yerine ne yazılsın'}],
    build(p,w){const c=wsOf(w,p.x),a=String(p.a||''),b=String(p.b||'');return {header:`${p.x} (değişmiş)`,
      value:i=>{const v=cellVal(c,i);if(isErr(v))return v;const s=excelStr(v);return a?s.split(a).join(b):s},
      formula:r=>`SUBSTITUTE(${rowRef(w,c,r)},${quoteText(a)},${quoteText(b)})`}}},
  padzero:{group:'Metin',label:'Baştaki sıfırı tamamla',fields:[{k:'x',t:'col',label:'Sütun'},{k:'n',t:'int',label:'Toplam karakter',def:'5'}],
    build(p,w){const c=wsOf(w,p.x),n=Math.max(1,parseInt(p.n,10)||1);return {header:`${p.x} (sıfırlı)`,
      value:i=>{const v=cellVal(c,i);if(isErr(v))return v;const s=excelStr(v);return s.length>=n?s:'0'.repeat(n-s.length)+s},
      formula:r=>{const x=rowRef(w,c,r);return `IF(LEN(${x})>=${n},${x}&"",REPT("0",${n}-LEN(${x}))&${x})`}}}},
  email:valueDef('Ayıklama ve maskeleme','E-posta ayıkla','e-posta',()=>v=>extractEmail(excelStr(v))),
  phone:valueDef('Ayıklama ve maskeleme','Telefon ayıkla','telefon',()=>v=>extractPhone(excelStr(v))),
  url:valueDef('Ayıklama ve maskeleme','Link ayıkla','link',()=>v=>extractUrl(excelStr(v))),
  firstnum:valueDef('Ayıklama ve maskeleme','Sayı ayıkla','sayı',()=>v=>extractNumber(excelStr(v))),
  between:valueDef('Ayıklama ve maskeleme','İki işaret arasını al','arası',p=>v=>betweenMarks(excelStr(v),p.a||'(',p.b||')'),[{k:'a',t:'text',label:'Başlangıç işareti',def:'('},{k:'b',t:'text',label:'Bitiş işareti',def:')'}]),
  mask:valueDef('Ayıklama ve maskeleme','Veriyi maskele','(maskeli)',()=>v=>maskText(excelStr(v))),
  mojibake:valueDef('Ayıklama ve maskeleme','Bozuk Türkçe karakter onar','(onarılmış)',()=>v=>fixMojibake(excelStr(v))),
  words:valueDef('Ayıklama ve maskeleme','Sayıyı yazıya çevir','(yazıyla)',p=>v=>{const n=toNum(v);if(isErr(n))return '';return numberWordsTr(n)+(p.unit?' '+p.unit:'')},[{k:'unit',t:'text',label:'Sonuna ne eklensin',def:'TL'}]),
  filldown:{group:'Ayıklama ve maskeleme',label:'Boşları üstteki değerle doldur',valueOnly:true,fields:[{k:'x',t:'col',label:'Sütun'}],
    build(p,w){
      const c=wsOf(w,p.x),out=[];let last=null;
      for(let i=0;i<w.N;i++){const v=cellVal(c,i);if(v!==null&&v!=='')last=v;out.push(last)}
      return {header:`${p.x} (dolu)`,valueOnly:true,value:i=>out[i],formula:()=>''};
    }},
  quarter:{group:'Tarih',label:'Çeyrek',fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:Math.ceil(serialPart(n,'m')/3)},r=>`ROUNDUP(MONTH(${r})/3,0)`,'çeyrek',num0)},
  week:{group:'Tarih',label:'Hafta numarası',fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:isoWeek(n)},r=>`WEEKNUM(${r},21)`,'hafta',num0)},
  weekday:{group:'Tarih',label:'HAFTANINGÜNÜ (Pazartesi = 1)',fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:((serialToDate(Math.floor(n)).getUTCDay()+6)%7)+1},r=>`WEEKDAY(${r},2)`,'haftanın günü',num0)},
  eomonth:{group:'Tarih',label:'SERİAY: ay sonu',fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:eoMonth(n,0)},r=>`EOMONTH(${r},0)`,'ay sonu',{numFmt:DATE_FMT})},
  edate:{group:'Tarih',label:'SERİTARİH: ay ekle',fields:[{k:'x',t:'col',label:'Sütun'},{k:'n',t:'int',label:'Kaç ay',def:'1'}],
    build(p,w){const k=parseInt(p.n,10)||0;return oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:eDate(n,k)},r=>`EDATE(${r},${k})`,`${k>=0?'+':''}${k} ay`,{numFmt:DATE_FMT})}},
  networkdays:{group:'Tarih',label:'TAMİŞGÜNÜ: iş günü farkı',fields:[{k:'x',t:'col',label:'Başlangıç tarihi'},{k:'y',t:'col',label:'Bitiş tarihi'}],
    build(p,w){const a=wsOf(w,p.x),b=wsOf(w,p.y);return {header:'İş günü',numFmt:'0',
      value:i=>{const x=toNum(cellVal(a,i)),y=toNum(cellVal(b,i));return isErr(x)?x:isErr(y)?y:netDays(x,y)},
      formula:r=>`NETWORKDAYS(${rowRef(w,a,r)},${rowRef(w,b,r)})`}}},
  abs:numOp('Sayı','MUTLAK','mutlak',Math.abs,r=>`ABS(${r})`),
  int:numOp('Sayı','TAMSAYI','tam',Math.floor,r=>`INT(${r})`,num0),
  roundup:withN('Sayı','YUKARIYUVARLA','Virgülden sonra basamak',0,'(yukarı)',(v,n)=>{const x=toNum(v);if(isErr(x))return x;const f=Math.pow(10,n);return Math.sign(x)*Math.ceil(+(Math.abs(x)*f).toFixed(9))/f},(r,n)=>`ROUNDUP(${r},${n})`,true),
  rounddown:withN('Sayı','AŞAĞIYUVARLA','Virgülden sonra basamak',0,'(aşağı)',(v,n)=>{const x=toNum(v);if(isErr(x))return x;const f=Math.pow(10,n);return Math.sign(x)*Math.floor(+(Math.abs(x)*f).toFixed(9))/f},(r,n)=>`ROUNDDOWN(${r},${n})`,true),
  mod:numOpN('Sayı','MOD: kalan','Kaça bölünsün',2,'kalan',(x,n)=>n===0?ERR.DIV:x-n*Math.floor(x/n),(r,n)=>`MOD(${r},${n})`),
  pctadd:numOpN('Sayı','Yüzde ekle veya düş','Yüzde (düşmek için eksi)',20,n=>`${pctS(n)}`,(x,n)=>x*(1+n/100),(r,n)=>`${r}*(1+${n}/100)`),
  median:summaryDef('MEDIAN','ORTANCA','Ortanca'),
  stdev:summaryDef('STDEV','STDSAPMA','Standart sapma'),
  subtotal:summaryDef('SUBTOTAL','ALTTOPLAM: süzgece duyarlı toplam','Görünen toplam')
});

/* ---------- Araçlar sekmesi ---------- */
const TOOLS={id:'rel',res:null,note:null,p:{}};
/* Veriyi düzelt sekmesinde görünen araçlar; geri kalanı Formül ve araçlar > Araçlar'da */
const TOOL_CMP=new Set(['unique','dups','compare','profile']);
const TOOL_LIST=[
  ['Tablolar',[['rel','Tablolar arası ilişki']]],
  ['Karşılaştırma',[['unique','Benzersiz liste'],['dups','Yinelenen değerler'],['compare','İki listeyi karşılaştır']]],
  ['Özet ve dönüştürme',[['split','Değere göre sayfalara böl'],['unpivot','Pivotu aç (uzun biçim)'],['daterange','Tarih aralığı oluştur'],['profile','Veri profili']]],
  ['Denetim',[['audit','Formül denetimi']]]
];
function textOf(c,i){const v=c.values[i];return v===null||v===undefined?'':isErr(v)?v.err:(c.type==='date'&&typeof v==='number'?fmtDate(v):typeof v==='number'?excelStr(v):String(v))}
function toolResult(title,head,rows,opt){
  opt=opt||{};
  const box=el('div',{class:'toolres'},el('div',{class:'fxhead'},el('div',null,el('h3',{text:title}),opt.note?el('p',{class:'finding',text:opt.note}):null),
    el('div',{class:'fxtools'},
      opt.table?el('button',{class:'btn line',type:'button',text:'Yeni tablo olarak ekle',onclick:()=>addGeneratedTable(opt.table,head,rows)}):null,
      rows.length?el('button',{class:'btn main',type:'button',text:"Excel'e aktar",onclick:()=>downloadBook(trS(title),[{name:trS(opt.sheet||title),aoa:[head.map(h=>typeof h==='string'?trS(h):h),...rows],widths:head.map(h=>Math.min(32,String(h).length+8))}])}):null)));
  const shown=rows.slice(0,200);
  if(rows.length) box.append(tableNode({head:head.map(String),rows:shown.map(r=>r.map((x,ci)=>x===null||x===undefined?'':typeof x==='object'&&'v' in x?fmtDate((x.v-25569)*864e5):typeof x==='number'&&!(opt.plain||[]).includes(ci)?nf2.format(x):String(x))),num:opt.num||[],more:Math.max(0,rows.length-200)}));
  else box.append(el('p',{class:'finding',text:opt.empty||'Sonuç yok.'}));
  return box;
}
function addGeneratedTable(name,head,rows){
  const data=rows.map(r=>r.map(x=>x&&typeof x==='object'&&'v' in x?isoDate((x.v-25569)*864e5):x));
  const t=makeTable(name,null,[head,...data]);
  if(!t){TOOLS.note='Tablo oluşturulamadı.';renderTools();return}
  MODEL.tables=MODEL.tables.filter(o=>o.file!==name);
  MODEL.tables.push(t);
  assignGroups();
  MODEL.active=t.group;
  TOOLS.note=`${name} tablosu eklendi ve seçildi.`;
  TOOLS.res=null;
  activate();
  renderTools();
}
function colSelect(w,label,val,fn,pred){
  const cols=w.cols.filter(c=>!pred||pred(c));
  const s=el('select',{onchange:e=>fn(e.target.value)},cols.map(c=>el('option',{value:c.name,text:c.name})));
  s.value=val&&cols.some(c=>c.name===val)?val:(cols[0]?cols[0].name:'');
  return el('label',{class:'fxf'},el('span',{text:label}),s);
}
function renderTools(){
  const box=$('toolPanel');box.textContent='';
  const w=getWS(MODEL.active);
  const cmp=MODE==='compare';
  const view=TOOL_LIST.map(([g,items])=>[g,items.filter(([id])=>TOOL_CMP.has(id)===cmp)]).filter(([,items])=>items.length);
  if(!view.some(([,items])=>items.some(([id])=>id===TOOLS.id))){TOOLS.id=view[0][1][0][0];TOOLS.res=null;TOOLS.note=null;TOOLS.p={}}
  box.append(el('div',{class:'fxhead'},el('div',null,el('h2',{text:cmp?tt('Karşılaştır ve profil','Compare and profile'):tt('Araçlar','Tools')}),el('p',{class:'finding',text:(cmp?tt('Tekrarları, iki liste arasındaki farkı ve sütunların doluluğunu bul. ','Find duplicates, differences between two lists and column fill rates. '):'')+`Çalışılan tablo: ${w.label}. ${fmtInt(w.N)} satır. Soldan tablo değiştirebilirsin.`}))));
  const nav=el('nav',{class:'toolnav','aria-label':'Araçlar'});
  view.forEach(([g,items])=>{
    nav.append(el('div',{class:'toolg',text:g}));
    items.forEach(([id,t])=>nav.append(el('button',{class:'preset'+(TOOLS.id===id?' sel':''),type:'button','aria-current':TOOLS.id===id?'true':'false',text:t,onclick:()=>{TOOLS.id=id;TOOLS.res=null;TOOLS.note=null;TOOLS.p={};renderTools()}})));
  });
  const body=el('div',{class:'toolbody'});
  try{TOOL_VIEWS[TOOLS.id](body,w)}catch(e){console.error(e);body.append(el('p',{class:'fxnote',text:`Araç çalışmadı: ${e.message}`}))}
  if(TOOLS.note) body.append(el('p',{class:'fxnote',text:TOOLS.note}));
  if(TOOLS.res) body.append(TOOLS.res);
  box.append(el('div',{class:'toolgrid'},nav,body));
}
const runBtn=(t,fn)=>el('button',{class:'btn main',type:'button',text:t,onclick:()=>{TOOLS.note=null;try{fn()}catch(e){console.error(e);TOOLS.note=e.message}renderTools()}});
/* Eşleştirme anahtarları: tam (formülün göreceği) ve temiz (boşluk, harf farkı giderilmiş) */
const exactKey=v=>v===null||v===undefined||v===''||isErr(v)?'':(typeof v==='number'?'n:':'s:')+lowerTr(v);
const looseKey=v=>v===null||v===undefined||v===''||isErr(v)?'':foldKey(excelStr(v));
function findRelations(w){
  const out=[];
  groupsOn().filter(g=>g!==w.g).forEach(g=>{
    const o=getWS(g);
    o.cols.forEach(lc=>{
      if(lc.source||lc.spec) return;
      const listE=new Map(),listL=new Set();let dup=false;
      for(let i=0;i<o.N;i++){
        const k=exactKey(cellVal(lc,i));
        if(!k) continue;
        if(listE.has(k)) dup=true;else listE.set(k,1);
        listL.add(looseKey(cellVal(lc,i)));
      }
      if(!listE.size) return;
      w.cols.forEach(c=>{
        if(c.source||c.spec||c.type==='number'&&fold(c.name)!==fold(lc.name)) return;
        let n=0,e=0,l=0;const seen=new Set();let many=false;
        for(let i=0;i<w.N;i++){
          const v=cellVal(c,i),k=exactKey(v);
          if(!k) continue;
          n++;
          if(seen.has(k)) many=true;else seen.add(k);
          if(listE.has(k)) e++;
          if(listL.has(looseKey(v))) l++;
        }
        if(!n) return;
        const same=fold(c.name)===fold(lc.name),pe=e/n,pl=l/n;
        if(!((same&&pl>.2)||(!dup&&pl>.6))) return;
        out.push({key:c.name,g,label:o.label,list:lc.name,exact:pe,loose:pl,listUnique:!dup,many,same,score:(dup?0:10)+(same?2:0)+pl});
      });
    });
  });
  return out.sort((a,b)=>b.score-a.score);
}
const pctT=x=>'%'+nf2.format(x*100);
const TOOL_VIEWS={
  rel(body,w){
    body.append(el('h3',{text:'Tablolar arası ilişki'}));
    if(groupsOn().length<2){
      body.append(el('p',{class:'finding',text:'İlişki için ikinci bir tablo gerekli. Farklı biçimdeki bir dosyayı ekle.'}),
        el('button',{class:'btn line',type:'button',text:'Dosya ekle',onclick:()=>$('addFile').click()}));
      return;
    }
    const rels=findRelations(w);
    if(!rels.length){body.append(el('p',{class:'finding',text:`${w.label} ile diğer tablolar arasında ortak değerli sütun bulunamadı.`}));return}
    body.append(el('p',{class:'finding',text:'Yüzde, bu tablodaki değerlerin kaçının listede bulunduğudur. Temizlenince oranı yüksekse Eşleşme kontrolü farkları düzeltebilir.'}));
    const sel=TOOLS.p.rel;
    body.append(el('div',{class:'tw ixt'},el('table',{class:'t'},
      el('thead',null,el('tr',null,['Bu tablo','Diğer tablo','Sütun','Eşleşen','Temizlenince','Tür',''].map(h=>el('th',{text:h})))),
      el('tbody',null,rels.map((r,i)=>el('tr',{class:sel===i?'sel':''},
        el('td',{text:r.key}),el('td',{text:r.label}),el('td',{text:r.list}),el('td',{class:'n',text:pctT(r.exact)}),el('td',{class:'n',text:pctT(r.loose)}),
        el('td',{text:tt(`${r.many?'Çoktan':'Birden'} ${r.listUnique?'bire':'çoğa'}`,`${r.many?'Many':'One'} to ${r.listUnique?'one':'many'}`)}),
        el('td',null,el('button',{class:'btn line',type:'button',text:'Kullan','aria-label':`${r.key} ile ${r.label} ${r.list} ilişkisini kullan`,onclick:()=>{TOOLS.p={rel:i,cols:new Set()};TOOLS.res=null;TOOLS.note=null;renderTools()}}))))))));
    if(sel===undefined||!rels[sel]) return;
    const r=rels[sel],o=getWS(r.g),chosen=TOOLS.p.cols||(TOOLS.p.cols=new Set());
    const cand=o.cols.filter(c=>c.name!==r.list&&!c.source);
    if(!r.listUnique) body.append(el('p',{class:'fxnote',text:'Dikkat: listede aynı değer birden çok kez geçiyor. İlk eşleşen satır getirilir, sonuç yanıltıcı olabilir.'}));
    body.append(el('h4',{text:`${r.label} tablosundan hangi sütunlar gelsin?`}),
      el('div',{class:'fxchecks'},cand.map(c=>{
        const i=el('input',{type:'checkbox',onchange:e=>{e.target.checked?chosen.add(c.name):chosen.delete(c.name)}});i.checked=chosen.has(c.name);
        return el('label',{class:'toggle'},i,el('span',{text:c.name}));
      })),
      el('div',{class:'fxactions'},runBtn('Sütunları getir',()=>{
        if(!chosen.size) throw new Error('En az bir sütun seç.');
        const names=[];let errs=0;
        chosen.forEach(ret=>{
          const col=addCalc(w,{id:'lookup',p:{x:r.key,g:r.g,lk:r.list,ret,fb:''}},{});
          names.push(col.name);errs=countErrs(col);
        });
        TOOLS.p={rel:sel,cols:new Set()};
        TOOLS.note=`${names.join(', ')} ${tt('eklendi','added')}.${errs?tt(` ${fmtInt(errs)} satır eşleşmedi, Eşleşme kontrolünden nedenini görebilirsin.`,` ${fmtInt(errs)} rows did not match; Match check shows why.`):tt(' Bütün satırlar eşleşti.',' All rows matched.')} ${tt('Pano ve Formüller bu sütunları görür.','The dashboard and Formulas see these columns.')}`;
        MATCH.key=r.key;MATCH.g=r.g;MATCH.list=r.list;MATCH.items=null;
        TOOLS.matchLink=errs>0;
      }),TOOLS.matchLink?el('button',{class:'btn line',type:'button',text:'Nedenini gör ve düzelt',onclick:()=>{TOOLS.matchLink=false;MATCH.run=true;setMode('match')}}):null));
  },
  unique(body,w){
    const p=TOOLS.p;
    body.append(el('h3',{text:'Benzersiz liste'}),el('div',{class:'fxform'},colSelect(w,'Sütun',p.x,v=>{p.x=v;TOOLS.res=null;renderTools()})),
      el('div',{class:'fxactions'},runBtn('Listeyi çıkar',()=>{
        const c=wsOf(w,p.x)||w.cols[0],m=new Map();
        for(let i=0;i<w.N;i++){const t=textOf(c,i);if(!t)continue;const k=lowerTr(t);const e=m.get(k);if(e)e[1]++;else m.set(k,[t,1])}
        const rows=[...m.values()].sort((a,b)=>b[1]-a[1]);
        TOOLS.res=toolResult(`${c.name} benzersiz`,[c.name,'Kaç kez'],rows,{num:[1],sheet:'Benzersiz',table:`${c.name} benzersiz`,note:`${fmtInt(rows.length)} farklı değer.`});
      })));
  },
  dups(body,w){
    const p=TOOLS.p;
    body.append(el('h3',{text:'Yinelenen değerler'}),el('div',{class:'fxform'},colSelect(w,'Sütun',p.x,v=>{p.x=v;TOOLS.res=null;renderTools()})),
      el('div',{class:'fxactions'},runBtn('Yinelenenleri bul',()=>{
        const c=wsOf(w,p.x)||w.cols[0],cnt=new Map();
        for(let i=0;i<w.N;i++){const t=lowerTr(textOf(c,i));if(t)cnt.set(t,(cnt.get(t)||0)+1)}
        const main=w.cols.filter(x=>!x.out).slice(0,8),rows=[];
        for(let i=0;i<w.N;i++){const t=lowerTr(textOf(c,i));if(t&&cnt.get(t)>1)rows.push([i+2,cnt.get(t),...main.map(x=>textOf(x,i))])}
        TOOLS.res=toolResult(`${c.name} yinelenenler`,['Satır','Kaç kez',...main.map(x=>x.name)],rows,{num:[0,1],plain:[0],sheet:'Yinelenenler',empty:'Yinelenen değer yok.',note:`${fmtInt(rows.length)} satırda yinelenen değer var. Formüllerdeki EĞERSAY aracı aynı bilgiyi sütun olarak ekler.`});
      })));
  },
  compare(body,w){
    const p=TOOLS.p,gs=groupsOn();
    p.g=p.g&&gs.includes(p.g)?p.g:(gs.find(g=>g!==w.g)||w.g);
    const o=getWS(p.g);
    const gsel=el('select',{onchange:e=>{p.g=e.target.value;p.y=null;TOOLS.res=null;renderTools()}},gs.map(g=>el('option',{value:g,text:getWS(g).label})));gsel.value=p.g;
    body.append(el('h3',{text:'İki listeyi karşılaştır'}),el('div',{class:'fxform'},
      colSelect(w,'Bu tablodaki sütun',p.x,v=>{p.x=v;TOOLS.res=null;renderTools()}),
      el('label',{class:'fxf'},el('span',{text:'Diğer tablo'}),gsel),
      colSelect(o,'Karşılaştırılacak sütun',p.y,v=>{p.y=v;TOOLS.res=null;renderTools()})),
      el('div',{class:'fxactions'},runBtn('Karşılaştır',()=>{
        const a=wsOf(w,p.x)||w.cols[0],b=wsOf(o,p.y)||o.cols[0];
        const ma=new Map(),mb=new Map();
        for(let i=0;i<w.N;i++){const t=textOf(a,i);if(t&&!ma.has(lowerTr(t)))ma.set(lowerTr(t),t)}
        for(let i=0;i<o.N;i++){const t=textOf(b,i);if(t&&!mb.has(lowerTr(t)))mb.set(lowerTr(t),t)}
        const onlyA=[...ma].filter(([k])=>!mb.has(k)).map(x=>x[1]),onlyB=[...mb].filter(([k])=>!ma.has(k)).map(x=>x[1]),both=[...ma].filter(([k])=>mb.has(k)).map(x=>x[1]);
        const n=Math.max(onlyA.length,onlyB.length,both.length),rows=[];
        for(let i=0;i<n;i++) rows.push([onlyA[i]??'',onlyB[i]??'',both[i]??'']);
        TOOLS.res=toolResult('Karşılaştırma',['Yalnız bu listede','Yalnız diğer listede','İkisinde de'],rows,{sheet:'Karsilastirma',note:`Yalnız bu listede ${fmtInt(onlyA.length)}, yalnız diğer listede ${fmtInt(onlyB.length)}, ikisinde de ${fmtInt(both.length)} değer.`,empty:'İki liste de boş.'});
      })));
  },
  split(body,w){
    const p=TOOLS.p;
    body.append(el('h3',{text:'Değere göre sayfalara böl'}),el('p',{class:'finding',text:'Seçtiğin sütundaki her değer için ayrı sayfası olan bir Excel dosyası indirilir.'}),
      el('div',{class:'fxform'},colSelect(w,'Sütun',p.x,v=>{p.x=v;TOOLS.res=null;renderTools()})),
      el('div',{class:'fxactions'},runBtn('Bölüp indir',()=>{
        const c=wsOf(w,p.x)||w.cols[0],m=new Map();let blanks=0;
        const cols=w.cols.filter(x=>!x.out);
        for(let i=0;i<w.N;i++){
          const t=textOf(c,i);
          if(!t){blanks++;continue}
          const k=lowerTr(t);
          if(!m.has(k)) m.set(k,{t,rows:[]});
          m.get(k).rows.push(cols.map(x=>{const v=x.values[i];return isErr(v)?v.err:xlCell(x,v)}));
        }
        if(m.size>200) throw new Error(`${fmtInt(m.size)} farklı değer var. En çok 200 sayfaya bölünür.`);
        downloadBook(`${w.label} ${c.name}`,[...m.values()].map(e=>({name:e.t,aoa:[cols.map(x=>x.name),...e.rows],widths:cols.map(x=>Math.min(30,x.name.length+6))})));
        TOOLS.note=tt(`${fmtInt(m.size)} sayfalı dosya indirildi.`,`File with ${fmtInt(m.size)} sheets downloaded.`)+(blanks?tt(` Bu sütunu boş olan ${fmtInt(blanks)} satır sayfalara yazılmadı.`,` ${fmtInt(blanks)} rows with this column empty were not written.`):'');
      })));
  },
  unpivot(body,w){
    const p=TOOLS.p,cols=w.cols.filter(c=>!c.out);
    if(!p.keep) p.keep=new Set(cols.filter(c=>c.type!=='number').map(c=>c.name));
    body.append(el('h3',{text:'Pivotu aç (uzun biçim)'}),el('p',{class:'finding',text:'İşaretli sütunlar sabit kalır, geri kalanlar alt alta açılır. Aylar ayrı sütunlardaysa işe yarar.'}),
      el('div',{class:'fxchecks'},cols.map(c=>{
        const i=el('input',{type:'checkbox',onchange:e=>{e.target.checked?p.keep.add(c.name):p.keep.delete(c.name);TOOLS.res=null}});i.checked=p.keep.has(c.name);
        return el('label',{class:'toggle'},i,el('span',{text:c.name}));
      })),
      el('div',{class:'fxactions'},runBtn('Aç',()=>{
        const k=cols.filter(c=>p.keep.has(c.name)),v=cols.filter(c=>!p.keep.has(c.name));
        if(!k.length||!v.length) throw new Error('En az bir sabit ve bir açılacak sütun olmalı.');
        const rows=[];
        for(let i=0;i<w.N;i++) v.forEach(c=>{
          const x=c.values[i];
          if(x===null||x===undefined||x===''||isErr(x)) return;
          rows.push([...k.map(a=>xlCell(a,a.values[i])),c.name,xlCell(c,x)]);
        });
        TOOLS.res=toolResult('Uzun biçim',[...k.map(c=>c.name),'Başlık','Değer'],rows,{sheet:'Uzun',table:`${w.label} uzun`,note:`${fmtInt(rows.length)} satır oluştu.`});
      })));
  },
  daterange(body,w){
    const p=TOOLS.p;
    const inp=(k,label,def,type)=>{const i=el('input',{type:type||'text',onchange:e=>{p[k]=e.target.value}});i.value=p[k]||(p[k]=def);return el('label',{class:'fxf'},el('span',{text:label}),i)};
    body.append(el('h3',{text:'Tarih aralığı oluştur'}),el('div',{class:'fxform'},inp('a','Başlangıç','01.01.2026'),inp('b','Bitiş','31.01.2026'),inp('s','Kaç günde bir','1','number')),
      el('div',{class:'fxactions'},runBtn('Oluştur',()=>{
        const a=dateLiteral(p.a),b=dateLiteral(p.b),s=parseInt(p.s,10);
        if(!a||!b) throw new Error('Tarihleri 31.01.2026 biçiminde yaz.');
        if(!(s>=1)) throw new Error('Adım en az 1 olmalı.');
        if(b.val<a.val) throw new Error('Bitiş, başlangıçtan önce olamaz.');
        if((b.val-a.val)/s>100000) throw new Error('En çok 100.000 satır oluşturulur.');
        const rows=[];
        for(let n=a.val;n<=b.val;n+=s){const d=serialToDate(n);rows.push([{t:'n',v:n,z:xlDate()},d.getUTCFullYear(),d.getUTCMonth()+1,Math.ceil((d.getUTCMonth()+1)/3),isoWeek(n)])}
        TOOLS.res=toolResult('Tarih aralığı',['Tarih','Yıl','Ay','Çeyrek','Hafta'],rows,{sheet:'Tarihler',table:'Tarih aralığı',num:[1,2,3,4],plain:[1,2,3,4],note:`${fmtInt(rows.length)} satır.`});
      })));
  },
  profile(body,w){
    body.append(el('h3',{text:'Veri profili'}));
    const rows=w.cols.filter(c=>!c.out).map(c=>{
      let filled=0,errs=0,mn=Infinity,mx=-Infinity;const u=new Set();
      for(let i=0;i<w.N;i++){
        const v=c.values[i];
        if(isErr(v)){errs++;continue}
        if(v===null||v===undefined||v==='') continue;
        filled++;u.add(v);
        if(typeof v==='number'){if(v<mn)mn=v;if(v>mx)mx=v}
      }
      const isD=c.type==='date',has=mn!==Infinity;
      return [c.name,c.spec?'Formül':(TYPE_LABEL[c.type]||c.type),filled,w.N-filled-errs,errs,u.size,has?(isD?{t:'n',v:mn/864e5+25569,z:xlDate()}:mn):'',has?(isD?{t:'n',v:mx/864e5+25569,z:xlDate()}:mx):''];
    });
    body.append(toolResult(`${w.label} profili`,['Sütun','Tür','Dolu','Boş','Hata','Farklı değer','En küçük','En büyük'],rows,{num:[2,3,4,5,6,7],sheet:'Veri profili'}));
  },
  audit(body,w){
    body.append(el('h3',{text:'Formül denetimi'}));
    const list=Object.values(MODEL.books||{}).filter(b=>b.sheets.some(s=>s.chosen)).map(b=>auditWorkbook(b.file,b.wb,new Set(b.sheets.filter(s=>s.chosen).map(s=>s.name))));
    if(!list.length){body.append(el('p',{class:'finding',text:'Denetim, seçili Excel sayfalarındaki formüllere bakar. Yüklenmiş Excel sayfası yok.'}));return}
    const rows=[];let total=0,errs=0;
    list.forEach(a=>{
      total+=a.formulas;errs+=a.errors;
      a.items.forEach(x=>rows.push([a.file,x.kind,x.sheet||'',x.cell||'',x.detail||'']));
    });
    const lim=rows.length>=AUDIT_LIMIT*list.length;
    body.append(el('p',{class:'finding',text:tt(`${list.length} dosyada ${fmtInt(total)} formül, ${fmtInt(errs)} hatalı hücre.`,`${fmtInt(total)} formulas in ${list.length} files, ${fmtInt(errs)} cells with errors.`)+(lim?tt(` Her dosyada ilk ${fmtInt(AUDIT_LIMIT)} bulgu listelenir.`,` The first ${fmtInt(AUDIT_LIMIT)} findings of each file are listed.`):'')}));
    body.append(toolResult('Denetim raporu',['Dosya','Tür','Sayfa','Hücre','Ayrıntı'],rows,{sheet:'Denetim',empty:'Sorun bulunamadı.'}));
  }
};

/* ---------- Excel dosyası denetimi ---------- */
const AUDIT_LIMIT=2000;
function normFormula(f,col,row){
  /* Hücre başvurularını göreli hale getirir; aynı desenli komşular aynı metne iner */
  return String(f).split(/("(?:[^"]|"")*")/).map((p,i)=>i%2?p:p.replace(/(\$?)([A-Z]{1,3})(\$?)(\d{1,7})\b(?!\()/g,(m,dc,c,dr,r)=>{
    let n=0;for(const ch of c)n=n*26+ch.charCodeAt(0)-64;
    return `${dc?'$'+c:'C['+(n-1-col)+']'}${dr?'$'+r:'R['+(+r-1-row)+']'}`;
  })).join('');
}
function auditWorkbook(fileName,wb,chosen){
  const out={file:fileName,formulas:0,errors:0,items:[]};
  const add=x=>{if(out.items.length<AUDIT_LIMIT)out.items.push(x)};
  const meta=(wb.Workbook&&wb.Workbook.Sheets)||[];
  const links=new Set(),errKinds=new Map(),longest=[];
  wb.SheetNames.forEach(name=>{
    const ws=wb.Sheets[name],m=meta.find(x=>x.name===name);
    if(m&&m.Hidden) add({kind:m.Hidden===2?'Çok gizli sayfa':'Gizli sayfa',sheet:name});
    if(!ws||(chosen&&!chosen.has(name))) return;
    if(ws['!protect']) add({kind:'Korumalı sayfa',sheet:name});
    (ws['!merges']||[]).forEach(r=>add({kind:'Birleştirilmiş hücre',sheet:name,cell:XLSX.utils.encode_range(r)}));
    (ws['!rows']||[]).forEach((r,i)=>{if(r&&r.hidden)add({kind:'Gizli satır',sheet:name,cell:String(i+1)})});
    (ws['!cols']||[]).forEach((c,i)=>{if(c&&c.hidden)add({kind:'Gizli sütun',sheet:name,cell:XLSX.utils.encode_col(i)})});
    const byCol=new Map();
    Object.keys(ws).forEach(a=>{
      if(a[0]==='!') return;
      const c=ws[a];
      const pos=XLSX.utils.decode_cell(a);
      if(c.t==='e'&&!c.f){out.errors++;add({kind:'Hata değeri',sheet:name,cell:a,detail:c.w||''})}
      if(c.t==='s'&&typeof c.v==='string'&&/^\s*-?\d[\d.,]*\s*$/.test(c.v)&&!/^0\d/.test(c.v.trim())&&c.v.trim().length<16) add({kind:'Metin kayıtlı sayı',sheet:name,cell:a,detail:c.v});
      if(c.l&&c.l.Target) add({kind:'Köprü',sheet:name,cell:a,detail:c.l.Target});
      if(c.c&&c.c.length) add({kind:'Yorum veya not',sheet:name,cell:a,detail:c.c.map(x=>x.t||'').join(' ').slice(0,200)});
      if(!c.f) return;
      out.formulas++;
      if(c.t==='e'){out.errors++;errKinds.set(c.w||'#HATA',(errKinds.get(c.w||'#HATA')||0)+1);add({kind:'Hatalı formül',sheet:name,cell:a,detail:`${c.w||''}  =${c.f}`})}
      const vol=(c.f.replace(/"[^"]*"/g,'').toUpperCase().match(/\b(NOW|TODAY|RAND|RANDBETWEEN|OFFSET|INDIRECT|INFO|CELL)\(/g)||[]);
      if(vol.length) add({kind:'Her hesapta yenilenen formül',sheet:name,cell:a,detail:'='+c.f});
      longest.push({sheet:name,cell:a,f:c.f});
      const ext=c.f.match(/\[[^\]]+\]/);
      if(ext){links.add(ext[0]);add({kind:'Dış bağlantı',sheet:name,cell:a,detail:'='+c.f})}
      if(/\d/.test(c.f)&&/[+\-*/]\s*\d+(?:[.,]\d+)?\s*(?:$|[+\-*/)])/.test(c.f.replace(/"[^"]*"/g,''))&&/[A-Z]+\$?\d/.test(c.f)) add({kind:'Formülde sabit sayı',sheet:name,cell:a,detail:'='+c.f});
      if(!byCol.has(pos.c)) byCol.set(pos.c,new Map());
      byCol.get(pos.c).set(pos.r,{a,n:normFormula(c.f,pos.c,pos.r),f:c.f});
    });
    byCol.forEach(col=>{
      col.forEach((x,r)=>{
        const up=col.get(r-1),dn=col.get(r+1);
        if(up&&dn&&up.n===dn.n&&x.n!==up.n) add({kind:'Tutarsız formül',sheet:name,cell:x.a,detail:'='+x.f});
      });
    });
  });
  ((wb.Workbook&&wb.Workbook.Names)||[]).forEach(n=>{
    if(/#REF!/.test(n.Ref||'')) add({kind:'Bozuk ad',detail:n.Name});
    else add({kind:'Adlandırılmış aralık',detail:`${n.Name} = ${n.Ref||''}`});
  });
  errKinds.forEach((v,k)=>add({kind:'Hata türü özeti',detail:`${k}: ${v} ${tt('formül','formulas')}`}));
  longest.sort((a,b)=>b.f.length-a.f.length).slice(0,10).forEach(x=>add({kind:'En uzun formül',sheet:x.sheet,cell:x.cell,detail:`${x.f.length} karakter: =${x.f}`}));
  return out;
}
