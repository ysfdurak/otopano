'use strict';
/* ---------- Çalışma tablosu: bir grubun temizlenmiş, formül eklenebilir hali ---------- */
const WS={};
let MODE='pano';
const tablesKey=g=>MODEL.tables.filter(t=>t.on&&t.group===g).map(t=>t.id).join(',')+'|'+JSON.stringify(STATE.opts||{});
function buildWS(g){
  const tabs=MODEL.tables.filter(t=>t.on&&t.group===g);
  const m=mergeTables(tabs);
  const saved={...STATE};
  const key=tablesKey(g);
  ingestRaw(m.names,m.data,m.notes,'');
  STATE.sourceNames=m.sourceNames;STATE.forceNum=tabs.flatMap(t=>t.tidy?t.nums||[]:[]);
  if(saved.opts) STATE.opts=saved.opts;
  buildDataset();
  const ov=typedReads();if(ov){STATE.overrides=ov;buildDataset()}
  const cols=STATE.columns.map(c=>({name:c.name,type:c.type,values:c.values.slice(),unit:c.unit,source:!!c.source}));
  const N=STATE.N;
  Object.keys(STATE).forEach(k=>delete STATE[k]);
  Object.assign(STATE,saved);
  const label=tabs.length===1?tabs[0].file.replace(/\.[^.]+$/,'')+(tabs[0].sheet&&MODEL.tables.filter(t=>t.file===tabs[0].file).length>1?' '+tabs[0].sheet:''):`Grup ${g}`;
  return {g,key,label,cols,N,summary:[],dirty:false};
}
/* Elle seçilen tür, yalnız yazımı koruyacaksa bu tabloya da geçer: Kimlik seçilince 150.6.19.177 ve 0047 yazıldığı gibi kalır,
   kod okunan 1.250.000 Sayı seçilince sayı olur. Öteki seçimler panoya aittir, hücreleri değiştirmez. */
function typedReads(){
  layoutKey();let ov=OV_MEM[STATE.key];
  if(!ov){try{ov=(JSON.parse(store(STATE.key)||'null')||{}).overrides}catch(e){}}
  const o={};for(const n in ov||{}){const c=STATE.byName.get(n);if(!c) continue;
    if(ov[n]==='id'?c.type==='number'&&STATE.rawData.some(r=>typeof r[c.index]==='string'&&r[c.index].trim()!==String(parseNum(r[c.index],c.dec))):ov[n]==='number'&&c.dots&&c.type!=='number') o[n]=ov[n]}
  return Object.keys(o).length?o:null;
}
/* Rayda tür değişince eşleşme ve formül ekranındaki sütun da yeniden okunur. Tabloda düzeltme ya da formül varsa onlar kalır, yalnız bu sütun
   yenilenir (true döner: pano yeniden kurulmuştur). */
function retypeWS(name){
  const g=MODEL.active,w=WS[g];MATCH.items=null;MATCH.msg=null;
  if(!w||w.key!==tablesKey(g)||!w.dirty){delete WS[g];if(MODE==='match') renderMatch();return false}
  const f=buildWS(g),a=wsOf(w,name),b=wsOf(f,name);
  if(a&&b&&!a.spec&&f.N===w.N&&a.type!==b.type){
    a.type=b.type;a.values=b.values;
    MATCH.changes=MATCH.changes.filter(c=>!c.cells.some(x=>x[0]===a));
    if((MATCH.undo||[]).some(x=>x[0]===a)) MATCH.undo=MATCH.undoEntry=null;
    recomputeAll();
  }
  activate();return true;
}
function getWS(g){
  const key=tablesKey(g);
  if(!WS[g]||WS[g].key!==key) WS[g]=buildWS(g);
  return WS[g];
}
const wsOf=(w,name)=>w.cols.find(c=>c.name===name);
const groupsOn=()=>groupList().filter(g=>MODEL.tables.some(t=>t.on&&t.group===g));
function wsToRaw(w){
  const names=w.cols.map(c=>c.name),data=[];
  for(let i=0;i<w.N;i++) data.push(w.cols.map(c=>{
    const v=c.values[i];
    if(v===null||v===undefined||typeof v==='object') return null;
    return c.type==='date'?isoDate(v):v;
  }));
  return {names,data,notes:[],sourceNames:w.cols.filter(c=>c.source).map(c=>c.name)};
}

/* ---------- Excel hesap kuralları ---------- */
const ERR={NA:{err:'#YOK',code:42},VAL:{err:'#DEĞER!',code:15},DIV:{err:'#BÖL/0!',code:7},NUM:{err:'#SAYI!',code:36}};
const isErr=v=>v&&typeof v==='object'&&'err' in v;
const cellVal=(c,i)=>{const v=c.values[i];if(v===undefined) return null;return c.type==='date'&&typeof v==='number'?v/864e5+25569:v};
/* 9000'in üstünde v*1e12 tam sayı sınırını (2^53) aşar: 8690696831125 "8690696831125.001" çıkıyordu (26 Aralık 2026).
   Tam sayı olduğu gibi yazılır; büyük ondalıklı sayı Excel gibi 15 anlamlı basamakla. */
const excelStr=v=>v===null?'':typeof v==='number'?(Number.isInteger(v)?String(v):Math.abs(v)<9000?String(Math.round(v*1e12)/1e12):String(parseFloat(v.toPrecision(15)))):String(v);
function toNum(v){
  if(isErr(v)) return v;
  if(v===null||v==='') return v===null?0:ERR.VAL;
  if(typeof v==='number') return v;
  const n=parseNum(String(v).trim(),textDec(String(v).trim()));
  return n===null?ERR.VAL:n;
}
/* Excel sayıları 15 anlamlı haneyle karşılaştırır: 4116,48+270,54 = 4387,0199999999995, hücredeki 4387,02 ile aynı tutardır (1 Ocak 2027).
   İki yanı tam sayı olan çift olduğu gibi kalır: 16 haneli iki kod eşit sayılmaz (eklentideki eşi: Same15) */
const same15=(a,b)=>a===b||(Math.abs(a-b)<=1e-14*Math.max(Math.abs(a),Math.abs(b))&&!(Number.isInteger(a)&&Number.isInteger(b))&&a.toPrecision(15)===b.toPrecision(15));
/* Toplama ve çıkarmada da: iki yan aynıysa fark 9E-13 değil 0'dır */
const add15=(a,b)=>same15(a,-b)?0:a+b;
const lowerTr=s=>String(s).toLocaleLowerCase('tr');
function compare(a,b){
  /* sayı < metin; boş, karşısındakine göre 0 veya "" */
  if(a===null) a=typeof b==='string'?'':0;
  if(b===null) b=typeof a==='string'?'':0;
  const ta=typeof a==='number'?0:1,tb=typeof b==='number'?0:1;
  if(ta!==tb) return ta-tb;
  if(ta===0) return same15(a,b)?0:a-b;
  const x=lowerTr(a),y=lowerTr(b);
  return x<y?-1:x>y?1:0;
}

/* ---------- Yazılan değeri formül parçasına çevirme ---------- */
function numberLiteral(s){
  let t=String(s).trim(),neg=false,pct=false;
  if(t[0]==='%'){pct=true;t=t.slice(1)}else if(t.endsWith('%')){pct=true;t=t.slice(0,-1)}
  if(t[0]==='-'){neg=true;t=t.slice(1)}
  if(!t||(/^0\d+$/.test(t))) return null;
  const c=(t.match(/,/g)||[]).length,d=(t.match(/\./g)||[]).length;
  if(!sepsOk(t)) return null;
  if(c&&d) t=t.lastIndexOf(',')>t.lastIndexOf('.')?t.replace(/\./g,'').replace(',','.'):t.replace(/,/g,'');
  else if(c===1) t=t.replace(',','.');
  else if(c>1) t=t.replace(/,/g,'');
  else if(d>1) t=t.replace(/\./g,'');
  else if(d===1&&/^[1-9]\d{0,2}\.\d{3}$/.test(t)) t=t.replace('.','');
  if(!/^\d*\.?\d+$/.test(t)) return null;
  const n=(neg?-1:1)*parseFloat(t)/(pct?100:1);
  return {text:(neg?'-':'')+t+(pct?'/100':''),val:n};
}
function dateLiteral(s){
  const p=String(s).trim().replace(/[/-]/g,'.').split('.');
  if(p.length!==3||!p.every(x=>/^\d+$/.test(x))) return null;
  let y,m,d;
  if(p[0].length===4)[y,m,d]=p.map(Number);
  else if(p[2].length===4)[d,m,y]=p.map(Number);
  else return null;
  const t=utc(y,m-1,d);
  return t===null?null:{text:`DATE(${y},${m},${d})`,val:t/864e5+25569};
}
const quoteText=s=>'"'+String(s).replace(/"/g,'""')+'"';
function lit(raw){
  const s=raw===undefined||raw===null?'':String(raw);
  return dateLiteral(s)||numberLiteral(s)||{text:quoteText(s),val:s};
}
function critLit(raw){
  const s=String(raw===undefined?'':raw);
  return dateLiteral(s)||numberLiteral(s)||{text:quoteText(s),val:s};
}
/* ÇOKETOPLA ölçütü: >100, <>Ege, Ege*, sayı veya metin */
function critMatcher(c){
  let op='=',val=c;
  if(typeof c==='string'){
    const m=c.match(/^(<>|>=|<=|>|<|=)(.*)$/);
    if(m){op=m[1];val=m[2]}
    const n=numberLiteral(val)||dateLiteral(val);
    if(n) val=n.val;
  }
  if(typeof val==='number') return x=>{
    const y=typeof x==='number'?x:(typeof x==='string'&&numberLiteral(x)?numberLiteral(x).val:null);
    if(op==='<>') return y===null||!same15(y,val);
    if(y===null) return false;
    const es=same15(y,val);return op==='='?es:op==='>'?y>val&&!es:op==='>='?y>val||es:op==='<'?y<val&&!es:y<val||es;
  };
  if(val===null||val===undefined) val='';
  const text=lowerTr(val);
  if(/[*?]/.test(text)&&(op==='='||op==='<>')){
    const re=new RegExp('^'+text.replace(/[.+^${}()|[\]\\]/g,'\\$&').replace(/\*/g,'.*').replace(/\?/g,'.')+'$','s');
    const f=x=>typeof x==='string'&&re.test(lowerTr(x));
    return op==='='?f:x=>!f(x);
  }
  if(op==='='||op==='<>'){
    const f=x=>(x===null?'':lowerTr(excelStr(x)))===text;
    return op==='='?f:x=>!f(x);
  }
  return x=>{
    if(typeof x!=='string') return false;
    const a=lowerTr(x);
    return op==='>'?a>text:op==='>='?a>=text:op==='<'?a<text:a<=text;
  };
}
function evalCond(a,op,rhs){
  if(isErr(a)) return a;
  if(op==='contains') return lowerTr(excelStr(a)).includes(lowerTr(excelStr(rhs)));
  if(op==='blank') return a===null||a==='';
  if(op==='filled') return !(a===null||a==='');
  const c=compare(a,rhs);
  return op==='='?c===0:op==='<>'?c!==0:op==='>'?c>0:op==='>='?c>=0:op==='<'?c<0:c<=0;
}
function condFormula(ref,op,rhs){
  if(op==='contains') return `ISNUMBER(SEARCH(${rhs},${ref}))`;
  if(op==='blank') return `${ref}=""`;
  if(op==='filled') return `${ref}<>""`;
  return ref+op+rhs;
}
function properTr(s){
  let up=true,r='';
  for(const ch of String(s)){
    const isL=ch.toLocaleLowerCase('tr')!==ch.toLocaleUpperCase('tr');
    r+=isL?(up?ch.toLocaleUpperCase('tr'):ch.toLocaleLowerCase('tr')):ch;
    up=!isL;
  }
  return r;
}
function roundX(v,n){const f=Math.pow(10,n);const a=Math.abs(v)*f;return Math.sign(v)*Math.round(a+1e-9)/f}
function serialParts(s){const d=new Date(Math.round((s-25569)*864e5));return {y:d.getUTCFullYear(),m:d.getUTCMonth()+1,d:d.getUTCDate()}}
function dateDiff(a,b,u){
  if(a>b) return ERR.NUM;
  a=Math.floor(a);b=Math.floor(b);
  if(u==='d') return b-a;
  const x=serialParts(a),y=serialParts(b);
  let m=(y.y-x.y)*12+y.m-x.m;
  if(y.d<x.d) m--;
  return u==='m'?m:Math.floor(m/12);
}

/* ---------- Başvurular ---------- */
function colLetter(n){let r='';n++;while(n>0){const m=(n-1)%26;r=String.fromCharCode(65+m)+r;n=(n-m-1)/26}return r}
const sheetNameOf=g=>{
  const used=new Map();
  groupsOn().forEach(x=>{
    let s=getWS(x).label.replace(/[\\/?*[\]:]/g,' ').trim().slice(0,28)||'Sayfa';
    let c=s,i=1;while([...used.values()].includes(c)){i++;c=`${s} ${i}`}
    used.set(x,c);
  });
  return used.get(g);
};
let CURS=null;
const quoteSheet=n=>"'"+n.replace(/'/g,"''")+"'!";
const safeSheet=n=>String(n).replace(/[\\/?*[\]:]/g,' ').trim().slice(0,31)||'Hesap';
const colSheet=(w,c)=>c.out||sheetNameOf(w.g);
const prefixFor=n=>n===CURS?'':quoteSheet(n);
/* Ana sayfada ayrı sayfaya giden sütunlar yer kaplamaz; ayrı sayfada A sütunu satır etiketidir */
function idxOf(w,c){
  if(c.out) return w.cols.filter(x=>x.out===c.out).indexOf(c)+1;
  return w.cols.filter(x=>!x.out).indexOf(c);
}
const rowRef=(w,c,row)=>prefixFor(colSheet(w,c))+'$'+colLetter(idxOf(w,c))+row;
const absRange=(w,c)=>{const L=colLetter(idxOf(w,c));return `${prefixFor(colSheet(w,c))}$${L}$2:$${L}$${w.N+1}`};
const wholeRef=(w,c)=>{const L=colLetter(idxOf(w,c));return `${prefixFor(colSheet(w,c))}$${L}:$${L}`};
const formulaIn=(w,c,r)=>{CURS=colSheet(w,c);return c.build.formula(r)};

/* ---------- Formül tanımları ---------- */
const num0={numFmt:'0'};
function oneCol(p,w,fnVal,fnF,suffix,opt){
  const c=wsOf(w,p.x);
  return {header:`${p.x} ${suffix}`.trim(),...opt,
    value:i=>{const v=cellVal(c,i);return isErr(v)?v:fnVal(v,i,c)},
    formula:r=>fnF(rowRef(w,c,r),c)};
}
function strFn(f){return v=>f(excelStr(v))}
function dateOp(pick){return v=>{const n=toNum(v);return isErr(n)?n:n<0?ERR.NUM:serialPart(n,pick)}}
function serialPart(n,pick){if(n===0)return pick==='y'?1900:pick==='m'?1:0;return serialParts(n)[pick]}
function numCols(w){return w.cols.filter(c=>c.type==='number'||c.calcNum).map(c=>c.name)}

const FX={
  lookup:{group:'Arama ve koşullu hesap',label:'DÜŞEYARA: başka listeden değer getir',help:'Sütun numarası saymana gerek yok. Getirilecek sütun soldaysa İNDİS + KAÇINCI yazılır.',
    fields:[{k:'x',t:'col',label:'Aranacak değer'},{k:'g',t:'group',label:'Hangi listede'},{k:'lk',t:'gcol',g:'g',label:'Listede eşleşen sütun',like:'x'},{k:'ret',t:'gcol',g:'g',label:'Getirilecek sütun'},{k:'fb',t:'text',label:'Bulunamazsa ne yazsın',ph:'Boş bırakırsan #YOK'}],
    build(p,w){
      const o=getWS(p.g),c=wsOf(w,p.x),lk=wsOf(o,p.lk),ret=wsOf(o,p.ret);
      const map=new Map();
      for(let i=0;i<o.N;i++){const v=cellVal(lk,i);if(v===null||isErr(v))continue;const k=(typeof v==='number'?'n:':'s:')+lowerTr(v);if(!map.has(k))map.set(k,i)}
      const fb=p.fb?lit(p.fb):null;
      /* Getirilen sütun tarihse yeni sütun da tarihtir; biçimsiz kalınca 45.823 görünüyordu (OTO-03) */
      return {header:p.ret,numFmt:ret.type==='date'?'dd.mm.yyyy':ret.numFmt||'',lookupInfo:{g:p.g,key:p.x,list:p.lk},
        value:i=>{
          const v=cellVal(c,i);
          const hit=(v===null||isErr(v))?undefined:map.get((typeof v==='number'?'n:':'s:')+lowerTr(v));
          if(hit===undefined) return fb?fb.val:ERR.NA;
          const r=cellVal(ret,hit);
          return r===null?0:r;
        },
        formula:r=>{
          let f;
          const key=rowRef(w,c,r);
          const a=idxOf(o,lk),b=idxOf(o,ret);
          if(colSheet(o,lk)===colSheet(o,ret)&&b>=a) f=`VLOOKUP(${key},${prefixFor(colSheet(o,lk))}$${colLetter(a)}:$${colLetter(b)},${b-a+1},FALSE)`;
          else f=`INDEX(${wholeRef(o,ret)},MATCH(${key},${wholeRef(o,lk)},0))`;
          return fb?`IFERROR(${f},${fb.text})`:f;
        }};
    }},
  sumifs:{group:'Arama ve koşullu hesap',label:'ÇOKETOPLA: koşullu toplam',fields:condFields(true),build:(p,w)=>condBuild('SUMIFS',p,w)},
  countifs:{group:'Arama ve koşullu hesap',label:'ÇOKEĞERSAY: koşullu sayım',fields:condFields(false),build:(p,w)=>condBuild('COUNTIFS',p,w)},
  averageifs:{group:'Arama ve koşullu hesap',label:'ÇOKEĞERORTALAMA: koşullu ortalama',fields:condFields(true),build:(p,w)=>condBuild('AVERAGEIFS',p,w)},
  if:{group:'Mantık',label:'EĞER: koşula göre yaz (VE, YADA dahil)',
    fields:[{k:'x',t:'col',label:'Bakılacak sütun'},{k:'op',t:'op',label:'Koşul'},{k:'v',t:'text',label:'Değer',ph:'Sayı, metin veya tarih'},
      {k:'link',t:'select',label:'İkinci koşul',options:[['','Yok'],['AND','VE: ikisi de doğru olsun'],['OR','YADA: biri doğru olsun yeter']]},
      {k:'x2',t:'col',label:'İkinci sütun',show:p=>p.link},{k:'op2',t:'op',label:'İkinci koşul',show:p=>p.link},{k:'v2',t:'text',label:'İkinci değer',show:p=>p.link},
      {k:'yes',t:'text',label:'Doğruysa ne yazsın',def:'Evet'},{k:'no',t:'text',label:'Yanlışsa ne yazsın',def:'Hayır'},{k:'name',t:'text',label:'Yeni sütunun adı',def:'Sonuç'}],
    build(p,w){
      const c=wsOf(w,p.x),r1=lit(p.v),c2=p.link?wsOf(w,p.x2):null,r2=p.link?lit(p.v2):null,y=lit(p.yes),n=lit(p.no);
      return {header:p.name||'Sonuç',
        value:i=>{
          let a=evalCond(cellVal(c,i),p.op,r1.val);
          if(isErr(a)) return a;
          if(c2){
            const b=evalCond(cellVal(c2,i),p.op2,r2.val);
            if(isErr(b)) return b;
            a=p.link==='AND'?a&&b:a||b;
          }
          return a?y.val:n.val;
        },
        formula:r=>{
          let f=condFormula(rowRef(w,c,r),p.op,r1.text);
          if(c2) f=`${p.link}(${f},${condFormula(rowRef(w,c2,r),p.op2,r2.text)})`;
          return `IF(${f},${y.text},${n.text})`;
        }};
    }},
  wrap:{group:'Mantık',label:'EĞERHATA: eklediğin formüldeki hataları gizle',wrapOnly:true,
    fields:[{k:'x',t:'calc',label:'Formül sütunu'},{k:'fb',t:'text',label:'Hata yerine ne yazsın',ph:'Boş bırakırsan boş görünür'}]},
  sum:summaryDef('SUM','TOPLA','Toplam'),average:summaryDef('AVERAGE','ORTALAMA','Ortalama'),count:summaryDef('COUNT','BAĞ_DEĞ_SAY: sayı adedi','Sayı adedi'),counta:summaryDef('COUNTA','BAĞ_DEĞ_DOLU_SAY: dolu hücre','Dolu hücre'),max:summaryDef('MAX','MAK: en büyük','En büyük'),min:summaryDef('MIN','MİN: en küçük','En küçük'),
  trim:simple('Metin','KIRP: fazla boşlukları sil','(temiz)',v=>excelStr(v).replace(/ +/g,' ').trim(),r=>`TRIM(${r})`),
  concat:{group:'Metin',label:'Sütunları birleştir',fields:[{k:'x',t:'col',label:'Birinci sütun'},{k:'y',t:'col',label:'İkinci sütun'},{k:'z',t:'colopt',label:'Üçüncü sütun'},{k:'sep',t:'text',label:'Araya ne konsun',def:' '}],
    build(p,w){
      const list=[p.x,p.y,p.z].filter(Boolean).map(n=>wsOf(w,n));
      return {header:list.map(c=>c.name).join(' + '),
        value:i=>{const vs=list.map(c=>cellVal(c,i));const e=vs.find(isErr);return e||vs.map(excelStr).join(p.sep||'')},
        formula:r=>list.map(c=>rowRef(w,c,r)).join(p.sep?`&${quoteText(p.sep)}&`:'&')};
    }},
  upper:simple('Metin','BÜYÜKHARF','(büyük)',v=>excelStr(v).toLocaleUpperCase('tr'),r=>`UPPER(${r})`),
  lower:simple('Metin','KÜÇÜKHARF','(küçük)',v=>excelStr(v).toLocaleLowerCase('tr'),r=>`LOWER(${r})`),
  proper:simple('Metin','YAZIM.DÜZENİ','(düzgün)',v=>properTr(excelStr(v)),r=>`PROPER(${r})`),
  left:withN('Metin','SOLDAN','Kaç karakter',3,'ilk',(v,n)=>[...excelStr(v)].slice(0,n).join(''),(r,n)=>`LEFT(${r},${n})`),
  right:withN('Metin','SAĞDAN','Kaç karakter',3,'son',(v,n)=>{const a=[...excelStr(v)];return a.slice(Math.max(0,a.length-n)).join('')},(r,n)=>`RIGHT(${r},${n})`),
  mid:{group:'Metin',label:'PARÇAAL',fields:[{k:'x',t:'col',label:'Sütun'},{k:'s',t:'int',label:'Başlangıç karakteri',def:'1'},{k:'n',t:'int',label:'Kaç karakter',def:'3'}],
    build(p,w){const c=wsOf(w,p.x),s=+p.s||1,n=+p.n||0;return {header:`${p.x} parça`,value:i=>{const v=cellVal(c,i);return isErr(v)?v:[...excelStr(v)].slice(s-1,s-1+n).join('')},formula:r=>`MID(${rowRef(w,c,r)},${s},${n})`}}},
  len:simple('Metin','UZUNLUK','uzunluk',v=>[...excelStr(v)].length,r=>`LEN(${r})`,num0),
  value:simple('Metin','SAYIYAÇEVİR','(sayı)',v=>{const n=toNum(typeof v==='string'?v.trim():v);return n},r=>`VALUE(TRIM(${r}))`),
  year:simple('Tarih','YIL','yıl',dateOp('y'),r=>`YEAR(${r})`,num0),
  month:simple('Tarih','AY','ay',dateOp('m'),r=>`MONTH(${r})`,num0),
  day:simple('Tarih','GÜN','gün',dateOp('d'),r=>`DAY(${r})`,num0),
  today:simple('Tarih','BUGÜN: üzerinden geçen gün','üzerinden geçen gün',v=>{const n=toNum(v);return isErr(n)?n:Math.floor(Date.now()/864e5)+25569-n},r=>`TODAY()-${r}`,num0),
  datedif:{group:'Tarih',label:'ETARİHLİ: iki tarih farkı',fields:[{k:'x',t:'col',label:'Başlangıç tarihi'},{k:'y',t:'col',label:'Bitiş tarihi'},{k:'u',t:'select',label:'Sonuç',options:[['d','Gün'],['m','Ay'],['y','Yıl']]}],
    build(p,w){const a=wsOf(w,p.x),b=wsOf(w,p.y),u=p.u||'d',nm={d:'gün',m:'ay',y:'yıl'}[u];return {header:`Fark (${nm})`,numFmt:'0',
      value:i=>{const x=toNum(cellVal(a,i)),y=toNum(cellVal(b,i));return isErr(x)?x:isErr(y)?y:dateDiff(x,y,u)},
      formula:r=>`DATEDIF(${rowRef(w,a,r)},${rowRef(w,b,r)},"${u}")`}}},
  round:withN('Sayı','YUVARLA','Virgülden sonra basamak',2,'(yuvarlanmış)',(v,n)=>{const x=toNum(v);return isErr(x)?x:roundX(x,n)},(r,n)=>`ROUND(${r},${n})`,true),
  share:{group:'Sayı',label:'Toplam içindeki pay',fields:[{k:'x',t:'col',label:'Sayı sütunu'}],
    build(p,w){const c=wsOf(w,p.x);let s=0;for(let i=0;i<w.N;i++){const v=cellVal(c,i);if(typeof v==='number')s+=v}
      return {header:`${p.x} payı`,numFmt:'0.0%',value:i=>{const x=toNum(cellVal(c,i));return isErr(x)?x:s===0?ERR.DIV:x/s},formula:r=>`${rowRef(w,c,r)}/SUM(${absRange(w,c)})`}}},
  change:{group:'Sayı',label:'Yüzde değişim',fields:[{k:'x',t:'col',label:'Yeni değer'},{k:'y',t:'col',label:'Eski değer'}],
    build(p,w){const a=wsOf(w,p.x),b=wsOf(w,p.y);return {header:`${p.x} değişim`,numFmt:'0.0%',
      value:i=>{const n=toNum(cellVal(a,i)),o=toNum(cellVal(b,i));if(isErr(o))return o;if(o===0)return '';return isErr(n)?n:n/o-1},
      formula:r=>`IF(${rowRef(w,b,r)}=0,"",${rowRef(w,a,r)}/${rowRef(w,b,r)}-1)`}}},
  rank:{group:'Sayı',label:'Sıra: büyükten küçüğe',fields:[{k:'x',t:'col',label:'Sayı sütunu'}],
    build(p,w){const c=wsOf(w,p.x);const nums=[];for(let i=0;i<w.N;i++){const v=cellVal(c,i);if(typeof v==='number')nums.push(v)}
      return {header:`${p.x} sırası`,numFmt:'0',value:i=>{const v=cellVal(c,i);if(typeof v!=='number')return ERR.NA;return 1+nums.filter(x=>x>v).length},formula:r=>`RANK(${rowRef(w,c,r)},${absRange(w,c)},0)`}}},
  running:{group:'Sayı',label:'Birikimli toplam',fields:[{k:'x',t:'col',label:'Sayı sütunu'}],
    build(p,w){const c=wsOf(w,p.x);const run=[];let s=0;for(let i=0;i<w.N;i++){const v=cellVal(c,i);if(typeof v==='number')s+=v;run.push(s)}
      return {header:`${p.x} birikimli`,value:i=>run[i],formula:r=>{const L=colLetter(idxOf(w,c));return `SUM(${prefixFor(colSheet(w,c))}$${L}$2:$${L}${r})`}}}}
};
function simple(group,label,suffix,fv,ff,opt){
  return {group,label,fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>oneCol(p,w,fv,r=>ff(r),suffix,opt)};
}
function withN(group,label,nl,def,suffix,fv,ff,isNum){
  return {group,label,fields:[{k:'x',t:'col',label:'Sütun'},{k:'n',t:'int',label:nl,def:String(def)}],
    build(p,w){const n=Math.max(0,parseInt(p.n,10)||0);const c=wsOf(w,p.x);
      return {header:isNum?`${p.x} ${suffix}`:`${p.x} ${suffix} ${n}`,value:i=>{const v=cellVal(c,i);return isErr(v)?v:fv(v,n)},formula:r=>ff(rowRef(w,c,r),n)}}};
}
function summaryDef(fn,label,rowLabel){
  return {group:'Toplam satırı',label,summary:{fn,rowLabel},fields:[{k:'x',t:'col',label:'Sütun'}]};
}
function condFields(needsTarget){
  const f=[{k:'g',t:'group',label:'Hangi listede hesaplansın'}];
  if(needsTarget) f.push({k:'s',t:'gcol',g:'g',label:'Hesaplanacak sayı sütunu',numeric:true});
  for(let n=1;n<=3;n++){
    const on=n===1?null:p=>p['more'+n];
    if(n>1) f.push({k:'more'+n,t:'check',label:`${n}. koşulu ekle`,show:n===3?p=>p.more2:null});
    f.push({k:'c'+n,t:'gcol',g:'g',label:`${n}. koşulun sütunu`,show:on});
    f.push({k:'m'+n,t:'select',label:`${n}. ölçüt`,show:on,options:[['col','Bu tablodaki sütundan, her satıra ayrı'],['val','Yazacağım değer']]});
    f.push({k:'a'+n,t:'col',label:'Bu tablodaki sütun',show:p=>(n===1||p['more'+n])&&(p['m'+n]||'col')==='col'});
    f.push({k:'v'+n,t:'text',label:'Değer',ph:'Ege, >100, <>0, Ege*',show:p=>(n===1||p['more'+n])&&p['m'+n]==='val'});
  }
  return f;
}
function condBuild(fn,p,w){
  const o=getWS(p.g),crit=[];
  for(let n=1;n<=3;n++){
    if(n>1&&!p['more'+n]) continue;
    if(n===3&&!p.more2) continue;
    const cc=wsOf(o,p['c'+n]);
    if((p['m'+n]||'col')==='col') crit.push({cc,src:wsOf(w,p['a'+n])});
    else{const l=critLit(p['v'+n]);crit.push({cc,lit:l,m:critMatcher(typeof l.val==='number'?l.val:String(p['v'+n]))})}
  }
  const tgt=p.s?wsOf(o,p.s):null;
  const L=c=>wholeRef(o,c);
  const cache=new Map();
  const base=fn==='COUNTIFS'?'Kayıt sayısı':(fn==='SUMIFS'?'Toplam ':'Ortalama ')+p.s;
  return {header:base,
    value:i=>{
      const vals=crit.map(c=>c.src?cellVal(c.src,i):null);
      if(vals.some(isErr)) return vals.find(isErr);
      const k=vals.map(v=>typeof v+':'+v).join('\u0001');
      if(cache.has(k)) return cache.get(k);
      const ms=crit.map((c,j)=>c.m||critMatcher(vals[j]));
      let s=0,n=0;
      for(let r=0;r<o.N;r++){
        if(!crit.every((c,j)=>ms[j](cellVal(c.cc,r)))) continue;
        if(fn==='COUNTIFS'){n++;continue}
        const x=cellVal(tgt,r);
        if(typeof x==='number'){s+=x;n++}
      }
      const res=fn==='COUNTIFS'?n:fn==='SUMIFS'?s:n===0?ERR.DIV:s/n;
      cache.set(k,res);
      return res;
    },
    formula:r=>{
      const parts=crit.map(c=>`${L(c.cc)},${c.src?rowRef(w,c.src,r):c.lit.text}`);
      return `${fn}(${tgt?L(tgt)+',':''}${parts.join(',')})`;
    }};
}

/* ---------- Hesaplama ve yeniden hesaplama ---------- */
function compute(spec,w){
  const b=FX[spec.id].build(spec.p,w);
  if(spec.fallback!==undefined){
    const fb=spec.fallback===''?{text:'""',val:''}:lit(spec.fallback),v0=b.value,f0=b.formula;
    b.value=i=>{const v=v0(i);return isErr(v)?fb.val:v};
    if(!b.valueOnly) b.formula=r=>`IFERROR(${f0(r)},${fb.text})`;
  }
  return b;
}
function recomputeAll(){
  /* Listeler değişince bağlı formüller de güncellenir */
  for(let pass=0;pass<2;pass++) groupsOn().forEach(g=>{
    const w=getWS(g);
    w.cols.forEach(c=>{
      if(!c.spec) return;
      const b=compute(c.spec,w);
      c.build=b;
      c.values=Array.from({length:w.N},(_,i)=>b.value(i));
      c.calcNum=c.values.some(v=>typeof v==='number');
    });
  });
}
function uniqueCol(w,want){
  const names=new Set(w.cols.map(c=>fold(c.name)));
  let nm=want,i=1;
  while(names.has(fold(nm))){i++;nm=`${want} ${i}`}
  return nm;
}
function addCalc(w,spec,opt){
  opt=opt||{};
  const b=compute(spec,w);
  const col={name:uniqueCol(w,opt.name||b.header),type:'calc',spec,build:b,numFmt:b.numFmt||'',out:opt.out||undefined,values:Array.from({length:w.N},(_,k)=>b.value(k))};
  col.calcNum=col.values.some(v=>typeof v==='number');
  w.cols.push(col);
  (w.log=w.log||[]).push({type:'calc',col});
  w.dirty=true;
  return col;
}
function specDeps(spec){
  const def=FX[spec.id],deps=new Set();
  (def.fields||[]).forEach(f=>{if(['col','colopt','calc'].includes(f.t)&&spec.p[f.k]) deps.add(spec.p[f.k])});
  return deps;
}
function moveCalc(w,c,dir){
  const calc=w.cols.filter(x=>x.spec);
  const i=calc.indexOf(c),j=i+dir;
  if(j<0||j>=calc.length) return null;
  const other=calc[j];
  const first=dir<0?other:c,second=dir<0?c:other;
  /* Bağımlı formül, kullandığı sütunun önüne geçemez */
  if(specDeps(second.spec).has(first.name)) return `${second.name} sütunu ${first.name} sonucunu kullandığı için önüne alınamaz.`;
  const a=w.cols.indexOf(c),bb=w.cols.indexOf(other);
  w.cols[a]=other;w.cols[bb]=c;
  const la=w.log.findIndex(e=>e.col===c),lb=w.log.findIndex(e=>e.col===other);
  if(la>=0&&lb>=0){const t=w.log[la];w.log[la]=w.log[lb];w.log[lb]=t}
  recomputeAll();
  return null;
}
const countErrs=c=>c.values.reduce((a,v)=>a+(isErr(v)?1:0),0);

/* ---------- Formül metnini Türkçe göster ---------- */
const TR_FN={SQRT:'KAREKÖK',POWER:'KUVVET',CEILING:'TAVANAYUVARLA',FLOOR:'TABANAYUVARLA',FIND:'BUL',CHOOSE:'ELEMAN',WORKDAY:'İŞGÜNÜ',DATE:'TARİH',TODAY:'BUGÜN',PMT:'DEVRESEL_ÖDEME',MODE:'ENÇOK_OLAN',VAR:'VAR',QUARTILE:'DÖRTTEBİRLİK',SUM:'TOPLA',AVERAGE:'ORTALAMA',MAX:'MAK',MIN:'MİN',XLOOKUP:'ÇAPRAZARA',COUNTIF:'EĞERSAY',EXACT:'ÖZDEŞ',CLEAN:'TEMİZ',SUBSTITUTE:'YERİNEKOY',REPT:'YİNELE',ROUNDUP:'YUKARIYUVARLA',ROUNDDOWN:'AŞAĞIYUVARLA',WEEKNUM:'HAFTASAY',WEEKDAY:'HAFTANINGÜNÜ',EOMONTH:'SERİAY',EDATE:'SERİTARİH',NETWORKDAYS:'TAMİŞGÜNÜ',ABS:'MUTLAK',INT:'TAMSAYI',MOD:'MOD',MEDIAN:'ORTANCA',STDEV:'STDSAPMA',SUBTOTAL:'ALTTOPLAM',VLOOKUP:'DÜŞEYARA',INDEX:'İNDİS',MATCH:'KAÇINCI',IFERROR:'EĞERHATA',SUMIFS:'ÇOKETOPLA',COUNTIFS:'ÇOKEĞERSAY',AVERAGEIFS:'ÇOKEĞERORTALAMA',IF:'EĞER',AND:'VE',OR:'YADA',ISNUMBER:'ESAYIYSA',SEARCH:'MBUL',TRIM:'KIRP',UPPER:'BÜYÜKHARF',LOWER:'KÜÇÜKHARF',PROPER:'YAZIM.DÜZENİ',LEFT:'SOLDAN',RIGHT:'SAĞDAN',MID:'PARÇAAL',LEN:'UZUNLUK',VALUE:'SAYIYAÇEVİR',YEAR:'YIL',MONTH:'AY',DAY:'GÜN',TODAY:'BUGÜN',DATEDIF:'ETARİHLİ',ROUND:'YUVARLA',SUM:'TOPLA',AVERAGE:'ORTALAMA',COUNT:'BAĞ_DEĞ_SAY',COUNTA:'BAĞ_DEĞ_DOLU_SAY',MAX:'MAK',MIN:'MİN',RANK:'RANK',DATE:'TARİH'};
function formulaTr(f){
  f=f.replace(/_xlfn\./g,'');
  /* İngilizce arayüzde formül İngilizce Excel'deki gibi gösterilir (işlev adları ve virgül) */
  if(LANG==='en') return '='+f;
  return '='+f.split(/("(?:[^"]|"")*")/).map((p,i)=>i%2?p:p.replace(/\b[A-Z]+\b(?=\()/g,m=>TR_FN[m]||m).replace(/,/g,';').replace(/\bFALSE\b/g,'YANLIŞ').replace(/(\d)\.(\d)/g,'$1,$2')).join('');
}

/* ---------- Formüller sekmesi ---------- */
/* Tek satırda yazılabilen basit formüller listede gösterilmez. Eski senaryolar çalışsın diye tanımları durur. */
const FX_HIDDEN=new Set('sum average count counta max min trim concat upper lower proper left right mid len value year month day today datedif round share change rank running countself exact clean substitute quarter week weekday eomonth edate networkdays abs int roundup rounddown mod pctadd median stdev subtotal arith rowcalc sqrt power ceiling floorm find firstword isblank isnum betweenv yearmonth workday datebuild age fxrate vatout vatadd pmt modev varv q1 q3 sentence addfix dateCheck yearQuarter monthStart prevDiff normalize groupCount margin contains bucket pctOfMax'.split(' '));
let FXS={id:'lookup',p:{},note:null,out:'right',outName:'',name:'',also:new Set(),edit:null};
const fxEl=()=>$('fxPanel');
function ensureDefaults(w){
  const def=FX[FXS.id];
  (def.fields||[]).forEach(f=>{
    if(f.show&&!f.show(FXS.p)) return;
    const cur=FXS.p[f.k];
    if(f.t==='col'){
      if(!wsOf(w,cur)) FXS.p[f.k]=defaultCol(w,def,f);
    }else if(f.t==='group'){
      if(!groupsOn().includes(cur)) FXS.p[f.k]=groupsOn().find(g=>g!==w.g&&f.k==='g'&&FXS.id==='lookup')||w.g;
    }else if(f.t==='gcol'){
      const o=getWS(FXS.p[f.g]);
      if(!wsOf(o,cur)){
        let c=null;
        if(f.like){const me=fold(FXS.p[f.like]||'');c=o.cols.find(x=>fold(x.name)===me)}
        if(!c&&f.numeric) c=o.cols.find(x=>x.type==='number');
        if(!c&&f.k==='ret'){const lk=FXS.p.lk;c=o.cols.find(x=>x.name!==lk&&!x.source)}
        FXS.p[f.k]=(c||o.cols[0]).name;
      }
    }else if(f.t==='calc'){
      const list=w.cols.filter(c=>c.spec);
      if(!list.some(c=>c.name===cur)&&list[0]) FXS.p[f.k]=list[0].name;
    }else if(f.t==='op'){
      if(!cur) FXS.p[f.k]='>';
    }else if(f.t==='select'){
      if(cur===undefined) FXS.p[f.k]=f.options[0][0];
    }else if(cur===undefined&&f.def!==undefined) FXS.p[f.k]=f.def;
  });
}
function defaultCol(w,def,f){
  const g=def.group;
  if(g==='Tarih'){const d=w.cols.filter(c=>c.type==='date');if(f.k==='y'&&d[1])return d[1].name;if(d[0])return d[0].name}
  if(g==='Sayı'||g==='Toplam satırı'||g==='Finans'){const d=w.cols.filter(c=>c.type==='number');if(f.k==='y'&&d[1])return d[1].name;if(d[0])return d[0].name}
  if(g==='Metin'){const d=w.cols.filter(c=>c.type==='category'||c.type==='text');if(f.k==='y'&&d[1])return d[1].name;if(d[0])return d[0].name}
  const d=w.cols.filter(c=>!c.source);
  return ((f.k==='y'||f.k==='x2')&&d[1]?d[1]:d[0]).name;
}
const OPS=[['=','Eşittir'],['<>','Eşit değil'],['>','Büyüktür'],['>=','Büyük veya eşit'],['<','Küçüktür'],['<=','Küçük veya eşit'],['contains','İçerir'],['blank','Boş'],['filled','Dolu']];
function fieldNode(f,w){
  const p=FXS.p;
  const set=v=>{p[f.k]=v;FXS.note=null;renderFx()};
  const sel=(opts,val)=>{const s=el('select',{onchange:e=>set(e.target.value)},opts.map(([v,t])=>el('option',{value:v,text:t})));s.value=val;return s};
  let ctl;
  if(f.t==='col') ctl=sel(w.cols.map(c=>[c.name,c.name]),p[f.k]);
  else if(f.t==='colopt') ctl=sel([['','Yok'],...w.cols.map(c=>[c.name,c.name])],p[f.k]||'');
  else if(f.t==='calc'){
    const list=w.cols.filter(c=>c.spec);
    ctl=list.length?sel(list.map(c=>[c.name,c.name]),p[f.k]):el('span',{class:'finding',text:'Henüz eklediğin formül yok.'});
  }
  else if(f.t==='group') ctl=sel(groupsOn().map(g=>[g,g===w.g?`Bu tablo (${getWS(g).label})`:getWS(g).label]),p[f.k]);
  else if(f.t==='gcol') ctl=sel(getWS(p[f.g]).cols.map(c=>[c.name,c.name]),p[f.k]);
  else if(f.t==='op') ctl=sel(OPS,p[f.k]);
  else if(f.t==='select') ctl=sel(f.options,p[f.k]);
  else if(f.t==='check'){
    const i=el('input',{type:'checkbox',onchange:e=>set(e.target.checked)});i.checked=!!p[f.k];
    return el('label',{class:'toggle'},i,el('span',{text:f.label}));
  }else{
    ctl=el('input',{type:f.t==='int'?'number':'text',placeholder:f.ph||'',min:f.t==='int'?'0':null,onchange:e=>set(e.target.value)});
    ctl.value=p[f.k]===undefined?'':p[f.k];
  }
  return el('label',{class:'fxf'},el('span',{text:f.label}),ctl);
}
function fxShowCell(v,c){
  if(isErr(v)) return v.err;
  if(v===null||v===undefined) return '';
  if(c&&c.type==='date'&&typeof v==='number') return fmtDate(v);
  if(typeof v==='number'){
    const f=c&&(c.numFmt||(c.build&&c.build.numFmt));
    if(f==='0.0%') return '%'+nf2.format(v*100);
    if(f==='dd.mm.yyyy') return fmtDate((v-25569)*864e5);
    return nf2.format(v);
  }
  return String(v);
}
function renderFx(){
  const box=fxEl();box.textContent='';
  const w=getWS(MODEL.active);
  box.append(el('div',{class:'fxhead'},
    el('div',null,el('h2',{text:'Formüller'}),el('p',{class:'finding',text:`Çalışılan tablo: ${w.label}. ${fmtInt(w.N)} satır, temizlenmiş veri üzerinde. Soldan tablo değiştirebilirsin.`})),
    el('div',{class:'fxtools'},
      fxDownloadControls(w))));
  const fxShown=([k])=>location.hash==='#tumformuller'||!FX_HIDDEN.has(k)||k===FXS.id;
  const groups=[...new Set(Object.entries(FX).filter(fxShown).map(([,f])=>f.group))];
  const sel=el('select',{'aria-label':'Formül',onchange:e=>{FXS.id=e.target.value;FXS.p={};FXS.note=null;renderFx()}},
    groups.map(g=>{const og=document.createElement('optgroup');og.label=g;Object.entries(FX).filter(e=>e[1].group===g&&fxShown(e)).forEach(([k,f])=>og.append(el('option',{value:k,text:f.label})));return og}));
  sel.value=FXS.id;
  ensureDefaults(w);
  const def=FX[FXS.id];
  const form=el('div',{class:'fxform'},el('label',{class:'fxf wide'},el('span',{text:'Formül'}),sel));
  if(def.help) form.append(el('p',{class:'finding',style:'grid-column:1/-1',text:def.help}));
  def.fields.forEach(f=>{if(!f.show||f.show(FXS.p)) form.append(fieldNode(f,w))});
  const isCol=!def.wrapOnly&&!def.summary;
  if(isCol) form.append(...outputFields(w));
  if(isCol&&!FXS.edit&&def.fields.filter(f=>f.t==='col').length===1&&def.fields.every(f=>['col','int'].includes(f.t))){
    const cand=w.cols.filter(c=>c.name!==FXS.p.x&&!c.source);
    form.append(el('details',{class:'fxalso',style:'grid-column:1/-1',open:FXS.also.size>0},
      el('summary',{text:FXS.also.size?`Şu sütunlara da uygula (${FXS.also.size})`:'Aynı formülü başka sütunlara da uygula'}),
      el('div',{class:'fxchecks'},cand.map(c=>{
        const i=el('input',{type:'checkbox',onchange:e=>{e.target.checked?FXS.also.add(c.name):FXS.also.delete(c.name);renderFx()}});i.checked=FXS.also.has(c.name);
        return el('label',{class:'toggle'},i,el('span',{text:c.name}));
      }))));
  }
  const prev=el('div',{class:'fxprev'});
  let addBtn;
  if(def.wrapOnly){
    const c=wsOf(w,FXS.p.x);
    addBtn=el('button',{class:'btn main',type:'button',text:'Hataları gizle',disabled:!c,onclick:()=>{c.spec.fallback=FXS.p.fb||'';recomputeAll();w.dirty=true;FXS.note={text:`${c.name} sütunundaki hatalar gizlendi.`};renderFx()}});
    if(c) prev.append(el('p',{class:'finding',text:`Şu an ${countErrs(c)} satırda hata var.`}));
  }else if(def.summary){
    const c=wsOf(w,FXS.p.x);
    addBtn=el('button',{class:'btn main',type:'button',text:'Toplam satırına ekle',onclick:()=>{const z={col:c.name,fn:def.summary.fn,label:def.summary.rowLabel};w.summary.push(z);(w.log=w.log||[]).push({type:'sum',sum:z});w.dirty=true;FXS.note={text:`${def.summary.rowLabel} satırı eklendi. İndirilen Excel'de tablonun altında yer alır.`};renderFx()}});
    const r=summaryValue(w,c,def.summary.fn);
    prev.append(el('div',{class:'fxresult'},el('span',{class:'kl',text:`${def.summary.rowLabel}, ${c.name}`}),el('b',{text:fxShowCell(r,c.type==='date'?null:c)})));
    prev.append(el('code',{class:'fxcode',text:formulaTr(sumFormula(def.summary.fn,`${colLetter(idxOf(w,c))}2:${colLetter(idxOf(w,c))}${w.N+1}`))}));
  }else{
    let b=null,err=null;
    try{b=compute({id:FXS.id,p:FXS.p},w)}catch(e){err=e;console.error(e)}
    if(b){
      if(FXS.edit){
        addBtn=el('button',{class:'btn main',type:'button',text:'Değişikliği kaydet',onclick:()=>{
          const c=wsOf(w,FXS.edit);
          if(c){
            c.spec={id:FXS.id,p:{...FXS.p},fallback:c.spec.fallback};
            c.out=FXS.out==='sheet'?safeSheet(FXS.outName||defaultOut(w)):undefined;
            if(FXS.name&&FXS.name!==c.name) renameCol(w,c,uniqueCol(w,FXS.name));
            recomputeAll();
            FXS.note={text:`${c.name} güncellendi.`};
          }
          FXS.edit=null;FXS.name='';renderFx();
        }});
      }else addBtn=el('button',{class:'btn main',type:'button',text:FXS.also.size?`${FXS.also.size+1} sütun olarak ekle`:'Sütun olarak ekle',onclick:()=>{
        const outName=FXS.out==='sheet'?safeSheet(FXS.outName||defaultOut(w)):undefined;
        const col=addCalc(w,{id:FXS.id,p:{...FXS.p}},{name:FXS.name,out:outName});
        const many=[...FXS.also];
        many.forEach(x=>addCalc(w,{id:FXS.id,p:{...FXS.p,x}},{out:outName}));
        FXS.also=new Set();FXS.name='';
        const n=countErrs(col);
        FXS.note={text:(many.length?`${many.length+1} sütun eklendi.`:`${col.name} sütunu eklendi.`)+(n?` ${fmtInt(n)} satırda hata var.`:''),col:col.name};
        if(b.lookupInfo){
          const items=diagnose(wsOf(w,b.lookupInfo.key),wsOf(getWS(b.lookupInfo.g),b.lookupInfo.list));
          const rows=items.reduce((a,x)=>a+x.cnt,0);
          if(rows){
            MATCH.key=b.lookupInfo.key;MATCH.g=b.lookupInfo.g;MATCH.list=b.lookupInfo.list;MATCH.items=null;
            FXS.note={text:`${col.name} sütunu eklendi. ${fmtInt(rows)} satır listede eşleşmedi.`,action:true,col:col.name};
          }
        }
        renderFx();
      }});
      prev.append(fxPreview(w,def,b));
      CURS=FXS.out==='sheet'?safeSheet(FXS.outName||defaultOut(w)):sheetNameOf(w.g);
      prev.append(el('div',{class:'fxlabel',text:'Excel\'de böyle görünür'}),el('code',{class:'fxcode',text:b.valueOnly?'Formül yok, değer olarak yazılır':formulaTr(b.formula(2))}));
    }else prev.append(el('p',{class:'finding',text:`Önizleme yapılamadı: ${err&&err.message}`}));
  }
  const actions=el('div',{class:'fxactions'},addBtn);
  if(FXS.note){
    actions.append(el('span',{class:'fxnote',text:FXS.note.text}));
    if(FXS.note.action) actions.append(el('button',{class:'btn line',type:'button',text:'Nedenini gör ve düzelt',onclick:()=>{MATCH.run=true;setMode('match')}}));
  }
  box.append(el('div',{class:'fxgrid'},el('div',null,form,actions),prev));
  box.append(addedList(w));
}
const defaultOut=w=>safeSheet(`${sheetNameOf(w.g).slice(0,24)} hesap`);
function outputFields(w){
  const nameI=el('input',{type:'text',placeholder:'Boş bırakırsan otomatik',onchange:e=>{FXS.name=e.target.value;renderFx()}});nameI.value=FXS.name||'';
  const o=el('select',{'aria-label':'Nereye yazılsın',onchange:e=>{FXS.out=e.target.value;renderFx()}},[['right','Tablonun sağına, yeni sütun'],['sheet','Ayrı sayfaya']].map(([v,t])=>el('option',{value:v,text:t})));o.value=FXS.out;
  const out=[el('label',{class:'fxf'},el('span',{text:'Sütun adı'}),nameI),el('label',{class:'fxf'},el('span',{text:'Nereye yazılsın'}),o)];
  if(FXS.out==='sheet'){
    const n=el('input',{type:'text',onchange:e=>{FXS.outName=e.target.value;renderFx()}});n.value=FXS.outName||defaultOut(w);
    out.push(el('label',{class:'fxf'},el('span',{text:'Sayfa adı'}),n));
  }
  return out;
}
function renameCol(w,c,nm){
  const old=c.name;
  c.name=nm;
  groupsOn().forEach(g=>getWS(g).cols.forEach(x=>{
    if(!x.spec) return;
    const def=FX[x.spec.id];
    def.fields.forEach(f=>{
      const same=(['col','colopt','calc'].includes(f.t)&&g===w.g)||(f.t==='gcol'&&x.spec.p[f.g]===w.g);
      if(same&&x.spec.p[f.k]===old) x.spec.p[f.k]=nm;
    });
  }));
  w.summary.forEach(z=>{if(z.col===old)z.col=nm});
}
function fxPreview(w,def,b){
  const ids=(def.fields||[]).filter(f=>(f.t==='col'||f.t==='colopt')&&(!f.show||f.show(FXS.p))).map(f=>FXS.p[f.k]).filter(Boolean);
  const cols=[...new Set(ids)].slice(0,3).map(n=>wsOf(w,n)).filter(Boolean);
  const tb=el('table',{class:'t'},
    el('thead',null,el('tr',null,cols.map(c=>el('th',{text:c.name})),el('th',{class:'new',text:b.header}))),
    el('tbody',null,Array.from({length:Math.min(8,w.N)},(_,i)=>{
      const v=b.value(i);
      return el('tr',null,cols.map(c=>el('td',{text:fxShowCell(c.values[i],c)})),el('td',{class:'new'+(isErr(v)?' bad':''),text:fxShowCell(v,{numFmt:b.numFmt})}));
    })));
  return el('div',{class:'tw'},tb);
}
function sumFormula(fn,rng){
  if(fn==='SUBTOTAL') return `SUBTOTAL(109,${rng})`;
  if(fn==='QUARTILE1') return `QUARTILE(${rng},1)`;
  if(fn==='QUARTILE3') return `QUARTILE(${rng},3)`;
  return `${fn}(${rng})`;
}
function summaryValue(w,c,fn){
  const nums=[];let filled=0;
  for(let i=0;i<w.N;i++){const v=cellVal(c,i);if(v!==null&&v!=='')filled++;if(typeof v==='number')nums.push(v)}
  if(fn==='COUNTA') return filled;
  if(fn==='COUNT') return nums.length;
  if(fn==='SUM'||fn==='SUBTOTAL') return nums.reduce((a,b)=>a+b,0);
  if(fn==='MODE'){const m=new Map();let best=null,bn=1;nums.forEach(x=>{const k=(m.get(x)||0)+1;m.set(x,k);if(k>bn){bn=k;best=x}});return best===null?ERR.NA:best}
  if(fn==='VAR'){if(nums.length<2)return ERR.DIV;const m=nums.reduce((a,b)=>a+b,0)/nums.length;return nums.reduce((a,b)=>a+(b-m)*(b-m),0)/(nums.length-1)}
  if(fn==='QUARTILE1'||fn==='QUARTILE3'){if(!nums.length)return ERR.NUM;return quartileInc(nums,fn==='QUARTILE1'?1:3)}
  if(fn==='MEDIAN'){if(!nums.length)return ERR.NUM;const s=nums.slice().sort((a,b)=>a-b),h=s.length>>1;return s.length%2?s[h]:(s[h-1]+s[h])/2}
  if(fn==='STDEV'){if(nums.length<2)return ERR.DIV;const m=nums.reduce((a,b)=>a+b,0)/nums.length;return Math.sqrt(nums.reduce((a,b)=>a+(b-m)*(b-m),0)/(nums.length-1))}
  if(!nums.length) return fn==='AVERAGE'?ERR.DIV:0;
  if(fn==='AVERAGE') return nums.reduce((a,b)=>a+b,0)/nums.length;
  return fn==='MAX'?enBuyuk(nums):enKucuk(nums);
}
function addedList(w){
  const calc=w.cols.filter(c=>c.spec);
  if(!calc.length&&!w.summary.length) return el('div');
  const list=el('div',{class:'fxadded'},el('div',{class:'fxhead'},el('h3',{text:'Sırayla eklediklerin'}),el('button',{class:'btn line',type:'button',text:'Senaryo olarak kaydet',onclick:()=>{SC.prompt=true;setMode('scen')}})));
  calc.forEach((c,i)=>{
    list.append(el('div',{class:'fxrow'},
      el('div',{class:'fxord',text:String(i+1)}),
      el('div',null,el('b',{text:c.name}),el('span',{class:'finding',text:c.out?`  ${c.out} sayfasında`:'  tablonun sağında'}),el('code',{class:'fxcode',text:c.build.valueOnly?'Formül yok, değer olarak yazılır':formulaTr(formulaIn(w,c,2))})),
      el('span',{class:'finding',text:countErrs(c)?`${fmtInt(countErrs(c))} hata`:''}),
      el('div',{class:'fxbtns'},
        el('button',{class:'btn',type:'button',text:'Yukarı','aria-label':`${c.name} yukarı`,disabled:i===0,onclick:()=>{const m=moveCalc(w,c,-1);FXS.note=m?{text:m}:null;renderFx()}}),
        el('button',{class:'btn',type:'button',text:'Aşağı','aria-label':`${c.name} aşağı`,disabled:i===calc.length-1,onclick:()=>{const m=moveCalc(w,c,1);FXS.note=m?{text:m}:null;renderFx()}}),
        el('button',{class:'btn',type:'button',text:'Düzenle',onclick:()=>{FXS.id=c.spec.id;FXS.p={...c.spec.p};FXS.edit=c.name;FXS.name=c.name;FXS.out=c.out?'sheet':'right';FXS.outName=c.out||'';FXS.note=null;renderFx();window.scrollTo(0,0)}}),
        el('button',{class:'btn',type:'button',text:'Kaldır',onclick:()=>{
          if(w.cols.some(o=>o.spec&&o!==c&&specDeps(o.spec).has(c.name))&&!confirm('Başka formüller bu sütunu kullanıyor. Yine de kaldırılsın mı?')) return;
          w.cols.splice(w.cols.indexOf(c),1);w.log=(w.log||[]).filter(e=>e.col!==c);w.dirty=w.cols.some(x=>x.spec)||w.summary.length>0||w.edited;renderFx();
        }}))));
  });
  w.summary.forEach((s,i)=>{
    const c=wsOf(w,s.col);
    list.append(el('div',{class:'fxrow'},
      el('div'),el('div',null,el('b',{text:`${s.label}: ${s.col}`}),el('span',{class:'finding',text:' '+(c?fxShowCell(summaryValue(w,c,s.fn),c):'')})),el('span'),
      el('div',{class:'fxbtns'},el('button',{class:'btn',type:'button',text:'Kaldır',onclick:()=>{const z=w.summary.splice(i,1)[0];w.log=(w.log||[]).filter(e=>e.sum!==z);renderFx()}}))));
  });
  return list;
}
let VALUES_ONLY=false;
function fxDownloadControls(w){
  const i=el('input',{type:'checkbox',onchange:e=>{VALUES_ONLY=e.target.checked}});i.checked=VALUES_ONLY;
  return [el('label',{class:'toggle'},i,el('span',{text:'Formülleri değere çevir'})),
    el('button',{class:'btn main',type:'button',text:"Excel'e aktar",onclick:()=>downloadXlsx()})];
}

/* ---------- Excel dosyası yazma ---------- */
function cellFor(v,col){
  if(isErr(v)) return {t:'e',v:v.code,w:v.err};
  if(v===null||v===undefined) return null;
  if(col.type==='date'&&typeof v==='number') return {t:'n',v:v/864e5+25569,z:xlDate()};
  if(typeof v==='number'){
    const c={t:'n',v};
    const f=col.numFmt||(col.build&&col.build.numFmt);
    if(f) c.z=f==='dd.mm.yyyy'?xlDate():f; else if(col.unit==='%') c.z='#,##0.##"%"'; else if(col.unit) c.z=`#,##0.00 "${col.unit}"`;
    return c;
  }
  return {t:'s',v:String(v)};
}
function buildWorkbook(){
  const wb=XLSX.utils.book_new();
  const put=(ws,r,c,cell)=>{ws[XLSX.utils.encode_cell({r,c})]=cell};
  const widths=cols=>cols.map(c=>{
    let m=c.name.length;
    for(let i=0;i<Math.min(c.values.length,200);i++){const v=fxShowCell(c.values[i],c);if(v.length>m)m=v.length}
    return {wch:Math.min(40,m+2)};
  });
  groupsOn().forEach(g=>{
    const w=getWS(g);
    const main=w.cols.filter(c=>!c.out);
    const outs=[...new Set(w.cols.filter(c=>c.out).map(c=>c.out))];
    const label=w.cols.find(c=>!c.out&&!c.source&&(c.type==='category'||c.type==='text'||c.type==='id'))||main[0];
    const writeCol=(ws,c,x)=>{
      put(ws,0,x,{t:'s',v:c.name});
      for(let i=0;i<w.N;i++){
        const cell=cellFor(c.values[i],c);
        if(c.spec&&!VALUES_ONLY&&!c.build.valueOnly){
          const out=cell||{t:'s',v:''};
          out.f=formulaIn(w,c,i+2);
          put(ws,i+1,x,out);
        }else if(cell) put(ws,i+1,x,cell);
      }
    };
    const finish=(ws,name,cols,extraWidth)=>{
      /* Toplam satırları ilgili sütunun bulunduğu sayfaya yazılır */
      let r=w.N+1;
      const here=w.summary.filter(z=>{const c=wsOf(w,z.col);return c&&colSheet(w,c)===name});
      [...new Set(here.map(z=>z.label))].forEach(lbl=>{
        put(ws,r,0,{t:'s',v:lbl});
        here.filter(z=>z.label===lbl).forEach(z=>{
          const c=wsOf(w,z.col),x=idxOf(w,c),L=colLetter(x),val=summaryValue(w,c,z.fn);
          const cell=cellFor(val,z.fn==='COUNT'||z.fn==='COUNTA'?{}:c)||{t:'n',v:0};
          if(!VALUES_ONLY) cell.f=sumFormula(z.fn,`${L}2:${L}${w.N+1}`);
          put(ws,r,x,cell);
        });
        r++;
      });
      const nC=cols.length+(extraWidth?1:0);
      ws['!ref']=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:Math.max(r-1,w.N),c:Math.max(nC-1,0)}});
      ws['!autofilter']={ref:XLSX.utils.encode_range({s:{r:0,c:0},e:{r:w.N,c:Math.max(nC-1,0)}})};
      XLSX.utils.book_append_sheet(wb,ws,name);
    };
    const ws={};
    CURS=sheetNameOf(g);
    main.forEach((c,x)=>writeCol(ws,c,x));
    ws['!cols']=widths(main);
    finish(ws,sheetNameOf(g),main,false);
    outs.forEach(name=>{
      const sh={},cols=w.cols.filter(c=>c.out===name);
      CURS=name;
      /* A sütunu: satırları tanımak için ana tablodan etiket */
      put(sh,0,0,{t:'s',v:label.name});
      for(let i=0;i<w.N;i++){
        const cell=cellFor(label.values[i],label);
        const out=cell||{t:'s',v:''};
        if(!VALUES_ONLY) out.f=rowRef(w,label,i+2);
        put(sh,i+1,0,out);
      }
      cols.forEach((c,k)=>writeCol(sh,c,k+1));
      sh['!cols']=[{wch:Math.min(28,label.name.length+10)},...widths(cols)];
      finish(sh,name,cols,true);
    });
  });
  return wb;
}
function downloadXlsx(){
  const wb=buildWorkbook();
  const buf=XLSX.write(wb,{bookType:'xlsx',type:'array',compression:true});
  const blob=new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const url=URL.createObjectURL(blob);
  const a=el('a',{download:tt('Otopano-formullu.xlsx','Otopano-formulas.xlsx'),href:url});
  document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),2000);
}

/* ---------- Eşleşme teşhisi ---------- */
const MATCH={open:new Set(),key:null,g:null,list:null,items:null,run:false,undo:null,msg:null,changes:[],seq:0};
const cleanInvisible0=s=>String(s).replace(/[     ​‌‍﻿\t\r\n]/g,' ').replace(/ +/g,' ').trim();
/* Eşleşme hesabı sürerken aynı değerin sadeleştirilmiş hâli yeniden hesaplanmaz (diagnose açar ve kapatır) */
let ES_MEMO=null;
const memo=(ad,fn)=>s=>{if(!ES_MEMO||typeof s!=='string') return fn(s);const m=ES_MEMO[ad]||(ES_MEMO[ad]=new Map());let v=m.get(s);if(v===undefined){v=fn(s);m.set(s,v)}return v};
const cleanInvisible=memo('c',cleanInvisible0);
const foldKey=memo('f',s=>fold(cleanInvisible(s)).replace(/̇/g,''));
const alnumOnly=s=>s.replace(/[^a-z0-9]/g,'');
/* Eksi yazılmış sayı: "-250", "250-", "(250)", "[-250]", "-(250)", "'-250". Tire biçimlerinin hepsi eksidir: Word ve PDF'ten kopyalanan
   eksi çoğunlukla kısa ya da uzun çizgidir. İşaret ve parantez anlam taşır, "-250" ile 250 noktalama farkı diye kendiliğinden
   düzeltilmez (27 Aralık 2026, ortak kural K3). Eklentideki eşi: SignNeg. */
const DASHES='-\u00ad\u2010\u2011\u2012\u2013\u2014\u2015\u2212\ufe58\ufe63\uff0d',SIGN_SKIP=' \u00a0\u202f\t\'"\u2018\u2019\u201c\u201d';
function signNeg(v){
  let t=String(v==null?'':v),neg=false;
  while(t.length){
    const a=t[0],z=t[t.length-1];
    if(SIGN_SKIP.includes(a)) t=t.slice(1);
    else if(SIGN_SKIP.includes(z)) t=t.slice(0,-1);
    else if(DASHES.includes(a)){neg=true;t=t.slice(1)}
    else if(DASHES.includes(z)){neg=true;t=t.slice(0,-1)}
    else if(t.length>2&&(a==='('&&z===')'||a==='['&&z===']')){neg=true;t=t.slice(1,-1)}
    else break;
  }
  return neg&&/^[0-9][0-9., \u00a0\u202f]*$/.test(t);
}
/* I, İ, ı, i farkı güvenli mi (ortak kural K3 "Harf", eklentideki eşi: DotSame). Türkçe küçültmede (I=ı, İ=i) ya da düz küçültmede
   (I=i) aynıysa evet: ISI ile ısı, IST-01 ile ist-01. KIL ile KİL ayrı sözcüktür. Bir taraf bütünüyle Türkçe harfsiz yazılmış, öbüründe
   ç, ğ, ö, ş, ü varsa (Cagdas Yapi, Çağdaş Yapı) fark yazım eksiğidir, yine güvenlidir. */
const ES_IL=new Set(ESLESME_SOZLUK.il);
const dropPlaces=s=>s.replace(/\u0307/g,'').replace(/[A-Za-zçğıöşüÇĞİÖŞÜ]+/g,w=>ES_IL.has(foldKey(w))?'':w);
function dotSame(a,b){
  a=dropPlaces(String(a).normalize('NFC'));b=dropPlaces(String(b).normalize('NFC'));
  const pick=s=>s.replace(/[^Iİıi]/g,''),tr=s=>pick(s).replace(/I/g,'ı').replace(/İ/g,'i'),pl=s=>pick(s).replace(/I/g,'i');
  /* ç, ğ, ö, ş, ü farkı ancak bir taraf bütünüyle Türkçe harfsizse yazım eksiğidir: Cagdas Yapi. Ege Yapı ile Eğe Yapı iki ayrı addır */
  const g=s=>lowerTr(s).replace(/[^\p{L}]/gu,'').replace(/ı/g,'i');
  if(g(a)!==g(b)){const plain=s=>!/[çğıöşüÇĞİÖŞÜ]/.test(s);return plain(a)||plain(b)}
  if(tr(a)===tr(b)||pl(a)===pl(b)) return true;
  return false;
}
/* Okurken "farklı yazım" sayılıp tek değere indirilebilir mi: harf farkı güvenli ve anlam taşıyan işaretler aynı. 250 ile -250, C ile C++,
   KIL ile KİL aynı sütunda ayrı kalır; önce tek yazıma iniyor, toplamlar sessizce karışıyordu (27 Aralık 2026). Eklentideki eşi: SameSpell. */
function sameSpell(a,b){
  const x=foldKey(a),y=foldKey(b);
  if(lowerTr(cleanInvisible(a))===lowerTr(cleanInvisible(b))) return true;
  const eksi=signNeg(a);if(eksi!==signNeg(b)||!dotSame(a,b)) return false;
  const bare=t=>eksi?t.replace(/[^0-9., ]/g,'').trim():t;
  return markSig(bare(x))===markSig(bare(y));
}
/* Listede yazımı aynı sayılan iki kayıt gerçekten iki ayrı kayıt mı (KIL ile KİL, Cagdas ile Çağdaş); ISTANBUL ile istanbul değil */
const oneRec=(a,b)=>{const g=s=>lowerTr(cleanInvisible(s)).replace(/ı/g,'i').replace(/\u0307/g,''),q=(s,m)=>s.normalize('NFC').replace(/[^Iİıi]/g,'').replace(/[Iİ]/g,c=>m[c]);
  return g(a)===g(b)&&(q(a,{I:'ı',İ:'i'})===q(b,{I:'ı',İ:'i'})||q(a,{I:'i',İ:'İ'})===q(b,{I:'i',İ:'İ'}))};
/* Anlam taşıyan işaretler (eklentideki eşi: MarkSig). Zararsız sayılan: boşluk, tire (eksi değilse), sözcük içindeki nokta, virgül, kesme, ayraç,
   alt çizgi, noktalı virgül. Geri kalan her işaret (ondalık nokta ve virgül, kesir, inç, + % * # & × ° …) harf ve rakam sırasındaki yeriyle yazılır;
   iki yazının işaretleri aynı değilse fark güvenli değildir: "83,5 mm" ile "835 mm", "C++" ile "C", "-25 C" ile "25 C" (tur 6 denetimi). */
/* Yüzde işareti sayının önünde de arkasında da aynıdır: "%70", "70%", "% 70" → "70%" (eklentideki eşi: PctNorm) */
function pctNorm(f){
  if(!f.includes('%')) return f;
  const dg=c=>c!==undefined&&c.length===1&&c>='0'&&c<='9';let out='';
  for(let i=0;i<f.length;i++){
    if(f[i]!=='%'){out+=f[i];continue}
    let j=i+1;while(f[j]===' ')j++;
    const b=j;while(j<f.length&&DASHES.includes(f[j]))j++;
    const onda=f[i-1]===' '?f[i-2]:f[i-1];
    if(!dg(f[j])||dg(f[i-1])||(dg(onda)&&f[i+1]===' ')){out+='%';continue}
    while(dg(f[j])||((f[j]==='.'||f[j]===',')&&dg(f[j+1])))j++;
    out+=f.slice(b,j)+'%';i=j-1;
  }
  return out;
}
/* Grup ayırıcısı: bütün yazı tek tür ayırıcıyla (boşluk, nokta, tire, alt çizgi) bölünmüş en az üç gruptan oluşuyorsa gruplar, değilse ''.
   264 06 008 = 264.06.008 = 264-06-008. İlk grup kısa harf kodu olabilir (D.13.03), o zaman rakam grupları en az iki haneli: M.2.5 ondalık
   olabilir. Tek ayırıcıda (28.2) ve karışık ayırıcıda (12.5-13.5) uygulanmaz (eklentideki eşi: ChainOf). */
function chainOf(f){
  const g=[];let cur='',ay='';
  for(let i=0;i<=f.length;i++){
    let c=i<f.length?f[i]:'';
    if(c>='a'&&c<='z'&&c.length===1||c>='0'&&c<='9'&&c.length===1){cur+=c;continue}
    if(!/^([a-z]{1,4}|[0-9]+)$/.test(cur)) return '';
    g.push(cur);cur='';if(!c) break;
    if(DASHES.includes(c)) c='-';
    if(!' .-_'.includes(c)||(ay&&ay!==c)) return '';ay=c;
  }
  if(g.length<3) return '';
  const harf=/[a-z]/.test(g[0]);
  if(g.some((x,i)=>i&&(/[a-z]/.test(x)||harf&&x.length<2))) return '';
  return g.join('|');
}
function markSig(f){
  f=pctNorm(f);
  let out='',n=0,q=0,harf=false;const dg=c=>c>='0'&&c<='9'&&c.length===1,al=c=>c.length===1&&(dg(c)||c>='a'&&c<='z');
  for(const c of f) if(c>='a'&&c<='z') harf=true;
  for(let i=0;i<f.length;i++){
    let c=f[i];const p=i?f[i-1]:'',s=i+1<f.length?f[i+1]:'';
    if(al(c)){n++;continue}
    if(c===' ') continue;
    if(DASHES.includes(c)){
      let j=i+1;while(j<f.length&&(DASHES.includes(f[j])||f[j]===' '&&!n))j++;
      const bas=!i||' ([$\u20ac\u20ba\u00a3'.includes(p),k=j<f.length?f[j]:'';
      if(bas&&(dg(k)||k&&'$\u20ac\u20ba\u00a3'.includes(k))||!k&&dg(p)) out+=n+'-|';
      i=j-1;continue}
    if('"\'\u2019\u201c\u201d\u2032\u2033'.includes(c)){if(dg(p)&&q%2===0) out+=n+'"|';else q++;continue}
    if(c==='.'||c===','){if(dg(s)&&(dg(p)||!i||p===' ')) out+=n+c+'|';continue}
    if(c===':'){if(dg(p)&&dg(s)) out+=n+c+'|';continue}
    if('([)]'.includes(c)){if(!harf||!n&&dg(s)) out+=n+'(|';continue}
    if(c==='_'||c===';') continue;
    out+=n+c+'|';
  }
  return out;
}
/* "1 250" gibi üçlü gruplanmış boşluklar atılır; başka boşluklar kalır (eklentideki eşi: Squeeze) */
function squeeze(f){
  let out='',run=0,zincir=false;const dg=c=>c>='0'&&c<='9'&&c.length===1;
  for(let i=0;i<f.length;i++){
    const c=f[i];
    if(c===' '&&run>0&&(zincir||run<=3)){let j=i+1;while(j<f.length&&dg(f[j]))j++;if(j-i-1===3){zincir=true;continue}}
    out+=c;if(dg(c)) run++;else{run=0;zincir=false}
  }
  return out;
}
/* Rakamların arasındaki ayırma yeri: biri hiç ayraçsızsa (A0103 ile A-01-03) ya da fark yalnız binlik boşluğuysa aynıdır. Yalnız rakamdan
   oluşan yazıda (510 ile 5-10) ve öbüründe başka bir ayraç varken (A-33225 ile A3322-5) değildir (eklentideki eşi: SplitSame). */
function splitSame(a,b){
  const x=digitCuts(squeeze(a)).join('|'),y=digitCuts(squeeze(b)).join('|');if(x===y) return true;
  const u=x.length<y.length?a:b,v=x.length<y.length?b:a;
  if(alnumOnly(u)!==u) return false;
  return /[a-z]/.test(u)||alnumOnly(v.replace(/ /g,''))===v.replace(/ /g,'');
}
/* Kod biçimi: harf ve rakam öbekleri arasında tek ayırıcı ( . - / \\ _ boşluk ), harf öbeği en çok dört harf, en az beş harf ve rakam, üçü
   rakam, ölçü (4x250/75) değil. Değilse null. dd: iki rakamın arasındaki ayırıcılar, ll: iki harfin arasındakiler [yeri, ayırıcı] (eklentideki eşi: CodeShape) */
const CODE_UNIT=/^(mm|cm|dm|m|mt|km|mg|g|gr|kg|ml|cl|l|lt|v|w|kw|a|ah|mah|hz|hp|inc|bar|x)$/;
function codeShape(f){
  const dd=[],ll=[];let n=0,rk=0,sep='',son='',harf='',ek='';const al=c=>c.length===1&&(isDig(c)||c>='a'&&c<='z');
  for(let c of f){
    if(!al(c)){if(DASHES.includes(c)) c='-';if(!' .-/\\_'.includes(c)||sep||!n) return null;sep=c;continue}
    if(sep){if(isDig(son)&&isDig(c)) dd.push([n,sep]);else if(!isDig(son)&&!isDig(c)) ll.push([n,sep])}
    if(isDig(c)){rk++;harf=''}else{harf=son&&!isDig(son)&&!sep?harf+c:c;if(harf.length>4) return null}
    ek=harf;n++;son=c;sep='';
  }
  return sep||n<5||rk<3||/\dx\d/.test(f)?null:{n,dd,ll,ek};
}
/* İki kodun farkı yalnız ayırıcının türü ya da olup olmaması mı (eklentideki eşi: CodeSame). TR-31936/L = TR31936L, 2026/90161 = 2026-90161.
   Ondalık (12.505), ölçü (6/9", M10-80) ve tek ayırıcısı düşmüş sayı (202690161) bu kurala girmez: karar kullanıcının.
   sira: yerler yerine ayırıcı sayısı karşılaştırılır (320.6.3215 ile 320.06.3215, sıfır düşünce yerler kayar). */
function codeSame(a,b,sira){
  const x=codeShape(a),y=codeShape(b);
  if(!x||!y||a.includes(' ')&&b.includes(' ')||/^m\d{1,2}\D\d+$/.test(a)) return false;
  const onda=q=>q.dd.some(t=>t[1]==='.')&&(q.dd.length<2||q.dd.some(t=>t[1]!=='.'));
  if(onda(x)||onda(y)||(x.dd.length||y.dd.length)&&(CODE_UNIT.test(x.ek)||CODE_UNIT.test(y.ek))) return false;
  if(sira) return x.dd.length===y.dd.length&&x.ll.length===y.ll.length;
  const yer=l=>l.map(t=>t[0]);
  if(!cutsOk(yer(x.ll),yer(y.ll))||x.ll.length!==y.ll.length&&x.ll.concat(y.ll).some(t=>t[1]==='/')) return false;
  if(yer(x.dd).join()===yer(y.dd).join()) return true;
  /* bir yanda hiç ayırıcı yok: en az iki ayırıcı düşmüş ya da harfli kodda nokta olmayan tek ayırıcı (SIP/24/66441 = SIP2466441) */
  const d=x.dd.length?x.dd:y.dd;return Math.min(x.dd.length,y.dd.length)===0&&x.n>6&&(d.length>1||d[0][1]!=='.'&&/[a-z]/.test(a));
}
/* Uzun kodda (en az yedi harf ve rakam) ayırıcı yalnız bir yanda ya da nokta yerine başka ayırıcı: 202690161 ile 2026/90161, 2026.90161 ile
   2026/90161. Kendiliğinden düzeltilmez ama aynı kalıp tek onayda toplanır; ondalık olabilen (nokta ile bitişik) girmez (eklentideki eşi: CodeNear) */
function codeNear(a,b){
  const x=codeShape(a),y=codeShape(b);
  if(!x||!y||x.n<7||a.includes(' ')&&b.includes(' ')||(x.dd.length||y.dd.length)&&(CODE_UNIT.test(x.ek)||CODE_UNIT.test(y.ek))) return false;
  const nokta=(p,q)=>new Set(p.dd.map(t=>t[1]==='.')).size<2&&p.dd.every(t=>t[1]!=='.'||q.dd.some(u=>u[0]===t[0]&&u[1]!=='.')),yer=q=>q.dd.concat(q.ll).map(t=>t[0]);
  return nokta(x,y)&&nokta(y,x)&&cutsOk(yer(x),yer(y));
}
/* Noktayla ayrılmış, harfle başlayan kod: N.36.07, PRD.1443.05 (eklentideki eşi: DotCode) */
const dotCode=f=>/^[a-z]{1,4}(\.\d+){2,}$/.test(f);
/* Rakamların ayrıldığı yerler; kod biçimindeyse harflerinki de (A-BC123 ile AB-C123) */
const codeCuts=f=>{const q=codeShape(f);return q?q.dd.concat(q.ll).map(t=>t[0]).sort((a,b)=>a-b):digitCuts(f)};
const SPLIT_NOTE='Rakamlar aynı ama ayrıldıkları yer farklı; başka bir kod olabilir. Önerileni kontrol et.';
const NEAR_NOTE='Kodun harf ve rakamları aynı, ayırıcısı farklı ya da yalnız bir yanda. Önerileni kontrol et.';
const MARK_NOTE='Anlam taşıyan işaret farklı (ondalık, kesir, eksi, + gibi). Önerileni kontrol et.';
const ZERO_NOTE='Sıfırlı ve sıfırsız yazım bu tabloda birlikte geçiyor; iki ayrı kod olabilir. Önerileni kontrol et.';
const DOT_NOTE='Türkçe harfi farklı; başka değer olabilir.';
const digitsIn=s=>s.replace(/\D/g,'');
function editDistance(a,b,limit){
  if(Math.abs(a.length-b.length)>limit) return limit+1;
  const d=[];for(let i=0;i<=a.length;i++){d[i]=[i]}
  for(let j=0;j<=b.length;j++) d[0][j]=j;
  for(let i=1;i<=a.length;i++){
    let best=limit+1;
    for(let j=1;j<=b.length;j++){
      const cost=a[i-1]===b[j-1]?0:1;
      let v=Math.min(d[i-1][j]+1,d[i][j-1]+1,d[i-1][j-1]+cost);
      if(i>1&&j>1&&a[i-1]===b[j-2]&&a[i-2]===b[j-1]) v=Math.min(v,d[i-2][j-2]+1);
      d[i][j]=v;if(v<best)best=v;
    }
    if(best>limit) return limit+1;
  }
  return d[a.length][b.length];
}
function trScore(s){
  let n=0;for(const ch of 'çğıöşüÇĞİÖŞÜ') if(s.includes(ch)) n+=2;
  if(s!==s.toLocaleUpperCase('tr')&&s!==s.toLocaleLowerCase('tr')) n+=1;
  return n;
}
function spaceProblem(s){
  if(cleanInvisible(s)===s) return '';
  if(s[0]===' '&&s.endsWith(' ')) return 'başında ve sonunda boşluk var';
  if(s.endsWith(' ')) return 'sonunda boşluk var';
  if(s[0]===' ') return 'başında boşluk var';
  if(s.includes('  ')) return 'içinde fazladan boşluk var';
  return 'görünmez karakter var';
}
const plainOf=(c,i)=>{const v=cellVal(c,i);if(v===null||v===''||isErr(v))return null;return v};
/* ---- Tarih, baştaki sıfır, ek ve kısaltma (eklentide aynı kurallar: Otoformul.vba ClassifyOne; ortak sınama html/test/eslesme) ---- */
const ES_SON=new Set(ESLESME_SOZLUK.son),ES_BAG=new Set(ESLESME_SOZLUK.bag),ES_GENEL=new Set(ESLESME_SOZLUK.genel),ES_KIS=ESLESME_SOZLUK.kisaltma;
const dateTxt=n=>{const d=new Date(Math.round((n-25569)*864e5));return String(d.getUTCDate()).padStart(2,'0')+'.'+String(d.getUTCMonth()+1).padStart(2,'0')+'.'+d.getUTCFullYear()};
const DATE_RE=/^(\d{1,4})([./-])(\d{1,2})\2(\d{1,4})$/;
/* Metin olarak yazılmış tarih: 1.1.2026, 01.01.2026, 1/1/26, 2026-01-01. Noktalı yazım gün-ay'dır; eğik çizgi ve tirede
   sıra sütundan anlaşılır (order), anlaşılamıyorsa gün-ay denenir ve amb=true döner (1/2/2026: 1 Şubat mı, 2 Ocak mı). */
function parseDateText(s,order){
  const m=DATE_RE.exec(cleanInvisible(s).replace(/ 0?0:00(:00)?$/,''));
  if(!m) return null;
  let a=+m[1],b=+m[3],y=+m[4],d,mo,amb=false;
  if(m[1].length>2){if(m[1].length!==4||m[4].length>2) return null;y=a;mo=b;d=+m[4]}
  else{
    if(m[4].length!==2&&m[4].length!==4) return null;
    if(m[4].length===2) y+=y<30?2000:1900;
    d=a;mo=b;
    if(m[2]!=='.'){
      if(order==='mdy'||(order!=='dmy'&&b>12&&a<=12)){mo=a;d=b}
      else if(order!=='dmy'&&a<=12&&b<=12&&a!==b) amb=true;
    }
  }
  if(y<1900||y>9999||mo<1||mo>12||d<1||d>new Date(Date.UTC(y,mo,0)).getUTCDate()) return null;
  return {serial:Date.UTC(y,mo-1,d)/864e5+25569,amb};
}
function esDateOrder(col){
  let dmy=false,mdy=false;
  for(let i=0;i<col.values.length;i++){
    const v=col.values[i];if(typeof v!=='string') continue;
    const m=DATE_RE.exec(cleanInvisible(v).replace(/ 0?0:00(:00)?$/,''));
    if(!m||m[2]==='.'||m[1].length>2) continue;
    if(+m[1]>12) dmy=true;
    if(+m[3]>12) mdy=true;
  }
  return dmy===mdy?'?':dmy?'dmy':'mdy';
}
const dateOf=(v,isD,order)=>typeof v==='number'?(isD&&Math.abs(v-Math.round(v))<1e-9?{serial:Math.round(v),amb:false}:null):parseDateText(v,order);
const stripZeros=c=>/^\d+$/.test(c)?(c.replace(/^0+/,'')||'0'):'';
/* Ad belirteçleri: harf ve rakam öbekleri, noktayla bitenler işaretli; tek harfler birleşir (A.Ş. → as);
   bağlaçlar atılır, sondaki şirket türü ekleri atılır. */
function nameTokens(s){
  const f=foldKey(s),raw=[];let cur='';
  for(const ch of f){
    if((ch>='a'&&ch<='z')||(ch>='0'&&ch<='9')) cur+=ch;
    else if(cur){raw.push({t:cur,dot:ch==='.'});cur=''}
  }
  if(cur) raw.push({t:cur,dot:false});
  const out=[];
  for(const x of raw){
    const p=out[out.length-1];
    if(p&&p.one&&x.t.length===1&&x.t>='a'){p.t+=x.t;p.dot=true}
    else out.push({t:x.t,dot:x.dot,one:x.t.length===1&&x.t>='a'});
  }
  let T=out.filter((x,i)=>i===0||!ES_BAG.has(x.t));
  T.tur=[];
  while(T.length>1&&ES_SON.has(T[T.length-1].t)){const w=T.pop().t;if(!/^(sirket|sirketi|co|company)$/.test(w)) T.tur.push(FIRM_SAME[w]||w)}
  return T;
}
/* Kod parçaları, telefon, sözcük sırası (eklentide aynısı: DigitCuts, PartKey, PhoneOf, OrderKey) */
const isDig=ch=>ch>='0'&&ch<='9';
/* İşaretler atılınca oluşan yazıda, iki rakamın arasına işaret düşen yerler: A-1-23 → [2], A-12-3 → [3] */
function digitCuts(f){
  const cuts=[];let n=0,sep=false,last='';
  for(const ch of f){
    if((ch>='a'&&ch<='z')||isDig(ch)){if(sep&&n&&isDig(last)&&isDig(ch)) cuts.push(n);n++;last=ch;sep=false}
    else sep=true;
  }
  return cuts;
}
const cutsOk=(a,b)=>a.every(x=>b.includes(x))||b.every(x=>a.includes(x));
/* Harf ve rakam öbekleri, rakam öbeklerinde baştaki sıfır atılmış: A-01-03 ve A-1-3 → a|1|3 */
function partKey(s){
  const m=foldKey(s).match(/[a-z]+|[0-9]+/g);
  if(!m||m.length<2||!m.some(x=>isDig(x[0]))) return '';
  return m.map(x=>isDig(x[0])?(x.replace(/^0+/,'')||'0'):x).join('|');
}
/* Kodun kalıbı (harf ve rakam öbeklerinin sırası) ve öbeklerin uzunluğu: 320.06.3215 → ['999', [3,2,4]] */
const codeWidths=s=>{const m=foldKey(s).match(/[a-z]+|[0-9]+/g)||[];return [m.map(x=>isDig(x[0])?'9':'a').join(''),m.map(x=>x.length)]};
/* Farklı olan öbek, listede aynı kalıptaki en az 20 kodun hepsinde aynı uzunlukta mı (eklentideki eşi: WidthFixed) */
function widthFixed(list,it){
  if(!list.genis){const g=list.genis=new Map();for(const o of list){const [k,w]=codeWidths(o.raw),e=g.get(k);if(!e) g.set(k,{n:1,w});else{e.n++;e.w=e.w.map((x,i)=>x===w[i]?x:-1)}}}
  const [k,a]=codeWidths(it.keyRaw),[k2,b]=codeWidths(it.listRaw),e=list.genis.get(k);
  return k===k2&&!!e&&e.n>=20&&a.every((x,i)=>x===b[i]||e.w[i]>0);
}
const zeroKey=s=>stripZeros(cleanInvisible(s))||partKey(s);
/* Telefon: son 10 hane ve önek ('', '0' ya da '+90'). Ülke kodu yalnız + ya da 00 ile yazılmışsa tanınır. */
function phoneOf(v,s){
  if(typeof v==='number') return Number.isInteger(v)&&s.length===10?{nat:s,pre:''}:null;
  const c=cleanInvisible(s);
  if(!/^\+?[0-9 ()\-./]+$/.test(c)) return null;
  let d=digitsIn(c),plus=c[0]==='+';
  if(!plus&&d.startsWith('00')){plus=true;d=d.slice(2)}
  let pre;
  if(plus){if(d.length<11||d.length>13) return null;pre='+'+d.slice(0,d.length-10);d=d.slice(-10)}
  else if(d.length===11&&d[0]==='0'){pre='0';d=d.slice(1)}
  else if(d.length===10) pre='';
  else return null;
  return d[0]==='0'?null:{nat:d,pre};
}
/* Aynı sözcükler başka sırada: yalnız harften oluşan en az iki sözcük (YILMAZ, Ayşe ↔ Ayşe Yılmaz) */
function orderKey(s){
  const m=foldKey(s).match(/[a-z0-9]+/g);
  if(!m||m.length<2||m.some(x=>!/^[a-z]+$/.test(x))) return '';
  return m.slice().sort().join(' ');
}
/* Şirket türü farklı mı: A.Ş. ile Ltd. Şti. iki ayrı şirkettir; tür yalnız bir yanda yazılıysa fark sayılmaz (eklentideki eşi: FirmDiff) */
const FIRM_SAME={anonim:'as',limited:'ltd',sti:'ltd',ls:'ltd',incorporated:'inc',corporation:'corp',kollektif:'koll',komandit:'kom',unlimited:'unltd'};
const firmDiff=(a,b)=>{const x=nameTokens(a).tur,y=nameTokens(b).tur;return x.length>0&&y.length>0&&!x.some(w=>y.includes(w))};
const FIRM_NOTE='Şirket türü farklı (A.Ş., Ltd. Şti. gibi); başka şirket olabilir. Önerileni kontrol et.';
const softTokens=T=>T.filter((x,i)=>i===0||!ES_GENEL.has(x.t));
function isSubseq(x,y){let j=0;for(let i=0;i<y.length&&j<x.length;i++) if(y[i]===x[j]) j++;return j===x.length}
/* Kısaltma mı: noktayla bitiyorsa harfleri sırayla karşı sözcükte geçmeli (Müh. → Mühendislik, Ürn. → Ürünleri);
   noktasızsa sözlükte olmalı ve karşı sözcük sözlükteki karşılığıyla başlamalı (TIC → Ticaret; TEL → Tekstil olmaz). */
const abbrevOf=(x,y)=>x.t.length>=2&&x.t.length<y.t.length&&x.t[0]===y.t[0]&&/^[a-z]+$/.test(x.t)&&(x.dot?isSubseq(x.t,y.t):Object.prototype.hasOwnProperty.call(ES_KIS,x.t)&&ES_KIS[x.t].some(k=>y.t.startsWith(k)));
const tokensMatch=(A,B)=>A.length===B.length&&A.length>0&&A.reduce((n,x)=>n+x.t.length,0)>=2&&A.every((a,i)=>a.t===B[i].t||(i>0&&(abbrevOf(a,B[i])||abbrevOf(B[i],a))));
function diagnose(keyCol,listCol){ES_MEMO={};try{return diagnoseCols(keyCol,listCol)}finally{ES_MEMO=null}}
function diagnoseCols(keyCol,listCol){
  const list=[],exact=new Set(),clean=new Map(),other=new Map(),byFold=new Map(),byAl=new Map();
  const kD=keyCol.type==='date',lD=listCol.type==='date',kOrd=esDateOrder(keyCol),lOrd=esDateOrder(listCol);
  const X={dates:new Map(),zeros:new Map(),zeroN:new Map(),names:null,list,kD,kOrd,alN:new Map(),foldDup:new Set(),parts:new Map(),partN:new Map(),phones:new Map(),phoneN:new Map(),codes:new Set(),ords:new Map(),ordN:new Map()};
  const bump=(m,k)=>m.set(k,(m.get(k)||0)+1);
  for(let i=0;i<keyCol.values.length;i++){const v=plainOf(keyCol,i);if(v===null) continue;const ph=phoneOf(v,typeof v==='number'?excelStr(v):String(v));if(ph&&ph.pre[0]==='+') X.codes.add(ph.pre)}
  for(let i=0;i<listCol.values.length;i++){
    const v=plainOf(listCol,i);if(v===null) continue;
    const isN=typeof v==='number',s=isN?excelStr(v):String(v),tag=(isN?'n:':'s:')+lowerTr(s);
    if(exact.has(tag)) continue;
    exact.add(tag);
    const o={raw:s,isN,val:v,fold:foldKey(s)};
    list.push(o);
    if(!isN){const ct=lowerTr(cleanInvisible(s));if(!clean.has(ct)) clean.set(ct,o)}
    other.set((isN?'n:':'s:')+cleanInvisible(s),other.get((isN?'n:':'s:')+cleanInvisible(s))||o);
    if(!byFold.has(o.fold)) byFold.set(o.fold,o);else if(!oneRec(byFold.get(o.fold).raw,s)) X.foldDup.add(o.fold);
    const al=alnumOnly(o.fold);if(al&&!byAl.has(al)) byAl.set(al,o);
    if(al) bump(X.alN,al);
    if(!isN){
      const pk=partKey(s);if(pk){bump(X.partN,pk);if(!X.parts.has(pk)) X.parts.set(pk,o)}
      const ok=orderKey(s);if(ok){bump(X.ordN,ok);if(!X.ords.has(ok)) X.ords.set(ok,o)}
    }
    const ph=phoneOf(v,s);
    if(ph){o.pre=ph.pre;bump(X.phoneN,ph.nat);if(!X.phones.has(ph.nat)) X.phones.set(ph.nat,o);if(ph.pre[0]==='+') X.codes.add(ph.pre)}
    const dt=dateOf(v,lD,lOrd);
    if(dt){o.isD=isN;o.amb=dt.amb;if(isN) o.raw=dateTxt(dt.serial);if(!X.dates.has(dt.serial)) X.dates.set(dt.serial,o)}
    const z=stripZeros(cleanInvisible(s));
    if(z){X.zeroN.set(z,(X.zeroN.get(z)||0)+1);if(!X.zeros.has(z)) X.zeros.set(z,o)}
  }
  const seen=new Map(),items=[],tutan=new Set();
  for(let i=0;i<keyCol.values.length;i++){
    const v=plainOf(keyCol,i);if(v===null) continue;
    const isN=typeof v==='number',s=isN?excelStr(v):String(v);
    const tag=(isN?'n:':'s:')+lowerTr(s);if(exact.has(tag)){tutan.add(tag);continue}
    const id=(isN?'n:':'s:')+s;
    if(seen.has(id)){seen.get(id).cnt++;continue}
    const it={id:items.length,keyRaw:s,keyVal:v,keyIsNum:isN,listRaw:'',listVal:null,cnt:1,reason:'Listede yok',detail:'Yakın bir değer bulunamadı. Doğrusunu biliyorsan Yeni değer alanına yaz.',safe:false,fixKey:true};
    classifyMis(it,s,isN,list,clean,other,byFold,byAl,X);
    seen.set(id,it);items.push(it);
  }
  /* Bu tabloda (listede bulunanlar dahil) aynı harf ve rakamların iki ayrı gruplanışı varsa (1-2-34 ile 12-3-4, listede 1234) hangisinin
     doğru olduğu bilinemez; sorulur (eklentideki eşi: KeyClash) */
  const nk=items.filter(x=>x.reason==='Noktalama farkı'&&!x.detail.startsWith('Eksi ')).map(x=>[x,alnumOnly(foldKey(x.keyRaw))]);
  if(nk.length){
    const gr=new Map(nk.map(x=>[x[1],[]])),rk=new Set(nk.map(x=>digitsIn(x[1]))),gor=new Set(),cak=new Set();
    for(let i=0;i<keyCol.values.length;i++){
      const v=keyCol.values[i];if(typeof v!=='string'||gor.has(v)) continue;gor.add(v);if(!rk.has(digitsIn(v))) continue; /* rakamı tutmayan sadeleştirilmez: süre */
      const f=foldKey(v),l=gr.get(alnumOnly(f));if(!l) continue;
      const c=codeCuts(f);if(l.some(y=>!cutsOk(y,c))) cak.add(alnumOnly(f));l.push(c);
    }
    for(const [x,al] of nk) if(cak.has(al)){x.safe=false;x.detail='Birden fazla benzer değer var. Önerileni kontrol et.'}
  }
  /* Düşen sıfır: iki yazım (320.6.3215 ve 320.06.3215) bu tabloda birlikte duruyorsa iki ayrı kod olabilir; tek toplu onayla sorulur.
     Listedeki kodlar o parçayı hep aynı hanede yazıyorsa kısa yazım başka kod olamaz, kesin kalır (eklentideki eşi: ZeroClash) */
  const zk=items.filter(x=>x.safe&&x.reason==='Baştaki sıfır eksik').map(x=>[x,zeroKey(x.keyRaw)]);
  if(zk.length){
    const yz=new Map(zk.map(x=>[x[1],new Set()])),gor=new Set();
    for(let i=0;i<keyCol.values.length;i++){
      const v=plainOf(keyCol,i);if(v===null||gor.has(v)) continue;gor.add(v);
      const s=typeof v==='number'?excelStr(v):String(v),l=yz.get(zeroKey(s));if(l) l.add(alnumOnly(foldKey(s)));
    }
    for(const [x,k] of zk) if(yz.get(k).size>1&&!widthFixed(list,x)){x.safe=false;x.detail=ZERO_NOTE}
  }
  sideFix(items,keyCol,listCol,tutan,kOrd,lOrd);
  items.forEach(it=>{
    it.side=it.fixKey?'key':'list';
    it.newVal=it.fixKey?it.listVal:it.keyVal;
    it.newText=it.reason==='Listede yok'?'':it.dateFix&&typeof it.newVal==='number'?dateTxt(it.newVal):excelStr(it.newVal);
    it.newShown=it.newText;
    it.apply=it.safe;
  });
  return items;
}
/* Hangi taraf değişir? Bu tablodaki değer şu an eşleşmediği için onu listedeki gibi yazmak hiçbir satırı bozmaz. Listeyi değiştirmek, o liste değerini
   kullanan başka satır varsa onları bozar (gerçek Excel, 28 Aralık 2026: barkodun yarısı sayı yarısı metin; liste sayıya çevrilince metin olan 50.141
   satır eşleşmez oldu). Kural: liste değeri şu an bir satırla eşleşiyorsa ya da iki ayrı değer aynı liste değerine bakıyorsa bu tablo değişir. Tür farkında
   (sayı, metin, tarih) karışık olan taraf düzelir: bu tablo karışıksa bu tablo; yalnız liste karışıksa ve aykırı olan azınlıktaysa liste. Eklentideki eşi: SideFix */
function sideFix(items,keyCol,listCol,tutan,kOrd,lOrd){
  if(!items.length) return;
  const etiket=v=>typeof v==='number'?'n:'+lowerTr(excelStr(v)):'s:'+lowerTr(String(v)),bakan=new Map();
  for(const it of items) if(it.listVal!==null){const t=etiket(it.listVal),k=etiket(it.keyVal);bakan.set(t,bakan.has(t)&&bakan.get(t)!==k?null:k)}
  const say=(col,tarih,ord)=>{let n=0,m=0;for(let i=0;i<col.values.length;i++){const v=plainOf(col,i);if(v===null) continue;
    if(typeof v==='number') n+=(col.type==='date')===tarih?1:0;else if(tarih?parseDateText(v,ord):/^-?\d+([.,]\d+)?$/.test(cleanInvisible(v))) m++}return {n,m,karisik:n>0&&m>0}};
  const sayim={},S=tarih=>sayim[tarih]||(sayim[tarih]={k:say(keyCol,tarih,kOrd),l:say(listCol,tarih,lOrd)});
  for(const it of items){
    if(it.listVal===null) continue;
    const t=etiket(it.listVal),serbest=!tutan.has(t)&&bakan.get(t)!==null,tarih=it.reason==='Tarih farklı yazılmış',tur=(tarih||it.reason==='Sayı metin olarak kayıtlı')&&typeof it.keyVal!==typeof it.listVal;
    if(!it.fixKey){if(!serbest||(tur&&S(tarih).k.karisik)) it.fixKey=true}
    else if(tur&&it.safe&&serbest){
      const {k,l}=S(tarih),sayi=typeof it.listVal==='number';
      if(!k.karisik&&l.karisik&&(sayi?l.n<l.m:l.m<l.n)&&(typeof it.keyVal!=='string'||cleanInvisible(it.keyVal)===it.keyVal)) it.fixKey=false;
    }
  }
}
function classifyExtra(it,s,isN,X){
  const hit=o=>{it.listRaw=o.raw;it.listVal=o.val;it.listIsNum=o.isN};
  /* Tarih: aynı gün, biri metin ya da yazımı farklı */
  const kd=dateOf(isN?it.keyVal:s,X.kD,X.kOrd);
  if(kd){
    if(isN) it.keyRaw=dateTxt(kd.serial);
    const o=X.dates.get(kd.serial);
    if(o){
      hit(o);it.reason='Tarih farklı yazılmış';it.dateFix=true;it.safe=!(kd.amb||o.amb);
      if(isN){it.fixKey=false;it.detail='Listedeki tarih metin olarak yazılmış, bu tablodaki gerçek tarih.'}
      else if(o.isD){it.fixKey=true;it.detail='Bu tablodaki tarih metin olarak yazılmış, listedeki gerçek tarih.'}
      else{it.fixKey=true;it.detail='Aynı gün, yazımı farklı.'}
      if(!it.safe) it.detail+=' Gün ile ay yer değiştirmiş olabilir. Önerileni kontrol et.';
      return true;
    }
    if(isN) return false;
  }
  /* Baştaki sıfır: iki taraf da yalnız rakam, sıfırlar atılınca aynı */
  const c=cleanInvisible(s),z=stripZeros(c);
  if(z){
    const o=X.zeros.get(z);
    if(o&&cleanInvisible(o.raw)!==c){
      hit(o);it.reason='Baştaki sıfır eksik';it.safe=X.zeroN.get(z)===1;
      it.fixKey=c.length<cleanInvisible(o.raw).length;
      it.detail=(it.fixKey?'Bu tablodaki değerde baştaki sıfır yok.':'Listedeki değerde baştaki sıfır yok.')+(it.safe?'':' Listede buna uyan birden fazla değer var. Önerileni kontrol et.');
      return true;
    }
  }
  /* Telefon: son 10 hane aynı, önek ya da işaretler farklı */
  const ph=phoneOf(isN?it.keyVal:s,s);
  if(ph){
    const o=X.phones.get(ph.nat);
    if(o&&o.pre!==undefined&&(o.pre!==ph.pre||!isN)&&!(o.pre[0]==='+'&&ph.pre[0]==='+'&&o.pre!==ph.pre)&&String(o.raw)!==s){
      const yerel=p=>p===''||p==='0',tek=X.phoneN.get(ph.nat)===1;
      hit(o);it.reason='Telefon farklı yazılmış';it.fixKey=true;
      const kod=yerel(o.pre)&&yerel(ph.pre)||X.codes.size===1;
      it.safe=tek&&kod;
      it.detail='Aynı numara, yazımı farklı.'+(!tek?' Listede buna uyan birden fazla değer var. Önerileni kontrol et.':!kod?' Ülke kodu farklı olabilir. Önerileni kontrol et.':'');
      return true;
    }
  }
  return false;
}
/* Ek ve kısaltma: şirket türü eki (A.Ş., Ltd. Şti., Inc.), noktalı ya da bilinen kısaltma (San., Tic., Müh., Intl) dışında aynı ad */
function classifyNames(it,s,X){
  if(!X.names){
    X.names=new Map();
    for(const o of X.list){if(o.isN) continue;o.tok=nameTokens(o.raw);if(!o.tok.length) continue;
      const k=o.tok[0].t;if(!X.names.has(k)) X.names.set(k,[]);X.names.get(k).push(o)}
  }
  const K=nameTokens(s);if(!K.length) return false;
  const cand=X.names.get(K[0].t);if(!cand) return false;
  const K2=softTokens(K);let l1=[],l2=[];
  for(const o of cand){
    if(tokensMatch(K,o.tok)) l1.push(o);
    else if(tokensMatch(K2,softTokens(o.tok))) l2.push(o);
  }
  const best=l1.length?l1:l2;if(!best.length) return false;
  const o=best[0];it.listRaw=o.raw;it.listVal=o.val;it.listIsNum=o.isN;
  it.reason='Ek veya kısaltma farkı';it.safe=false;it.fixKey=true;
  it.detail=best.length>1?'Birden fazla benzer değer var. Önerileni kontrol et.':firmDiff(s,o.raw)?FIRM_NOTE:l1.length?'Şirket türü eki ya da kısaltma dışında aynı. Önerileni kontrol et.':'Sanayi, Ticaret gibi genel sözcükler dışında aynı. Önerileni kontrol et.';
  return true;
}
function classifyMis(it,s,isN,list,clean,other,byFold,byAl,X){
  const hit=o=>{it.listRaw=o.raw;it.listVal=o.val;it.listIsNum=o.isN};
  let o=other.get((isN?'s:':'n:')+cleanInvisible(s));
  if(o){hit(o);it.reason='Sayı metin olarak kayıtlı';it.fixKey=!isN;it.safe=true;it.detail=it.fixKey?'Bu tablodaki değer metin, listedeki sayı.':'Listedeki değer metin, bu tablodaki sayı.';if(!isN) it.listVal=o.val;else it.toNumList=true;return}
  if(classifyExtra(it,s,isN,X)) return;
  if(isN) return;
  o=clean.get(lowerTr(cleanInvisible(s)));
  if(o){
    hit(o);it.reason='Boşluk veya görünmez karakter';it.safe=true;
    const sp=spaceProblem(s);
    if(sp){it.fixKey=true;it.detail=`Bu tablodaki değerin ${sp}.`}
    else{it.fixKey=false;it.detail=`Listedeki değerin ${spaceProblem(o.raw)}.`}
    return;
  }
  const f=foldKey(s);
  o=byFold.get(f);
  if(o){
    hit(o);const iki=X.foldDup.has(f);it.safe=!iki&&dotSame(s,o.raw);
    it.reason=lowerTr(cleanInvisible(s))===lowerTr(cleanInvisible(o.raw))?'Büyük/küçük harf farkı':'Türkçe karakter farkı';
    if(trScore(s)>trScore(o.raw)){it.fixKey=false;it.detail=`Listedeki yazım eksik görünüyor: ${o.raw}`}
    else{it.fixKey=true;it.detail=`Bu tablodaki yazım eksik görünüyor: ${s}`}
    if(!it.safe) it.detail=iki?'Birden fazla benzer değer var. Önerileni kontrol et.':DOT_NOTE;
    return;
  }
  const fa=alnumOnly(f);
  if(fa&&byAl.has(fa)){
    /* İşaretler atılınca aynı kalan iki kod aynı kod olmayabilir: A-1-23 ile A-12-3, 12.505 ile 125,05 (26 Aralık 2026).
       Rakamların ayrıldığı yer çelişiyorsa, karşı taraf sayıysa ya da listede iki aday varsa öneri kendiliğinden uygulanmaz. */
    const o2=byAl.get(fa);hit(o2);it.reason='Noktalama farkı';it.fixKey=true;
    /* iki yanda da eksi olan sayıda eksinin yazımı (-250, (250), 250-) fark sayılmaz */
    const eksi=signNeg(s)&&signNeg(o2.raw),bare=t=>eksi?t.replace(/[^0-9., ]/g,'').trim():t;
    const cut=!cutsOk(digitCuts(f),digitCuts(o2.fold)),ayri=!splitSame(f,o2.fold),mark=markSig(bare(f))!==markSig(bare(o2.fold)),num=o2.isN&&/[.,]/.test(s),dup=X.alN.get(fa)>1,sgn=signNeg(s)!==signNeg(o2.raw),dot=!dotSame(s,o2.raw);
    const zincir=chainOf(f),z2=chainOf(o2.fold),bitisik=t=>alnumOnly(t)===t;
    /* aynı gruplar başka ayırıcıyla ya da bir yanda hiç ayırıcısız (218.27.227 ile 21827227); listede başka gruplanışı varsa dup sorar */
    const grup=!!zincir&&(zincir===z2||bitisik(o2.fold))||!!z2&&bitisik(f);
    const kod=!sgn&&!num&&codeSame(f,o2.fold),ayni=grup||kod;
    it.safe=!((sgn||cut||mark||ayri||num)&&!ayni||dup||dot);
    it.detail=ayni?dup?'Birden fazla benzer değer var. Önerileni kontrol et.':dot?DOT_NOTE:'Harfler aynı, nokta veya işaretler farklı.':sgn?'Eksi işareti ya da parantez farklı; eksi bir değer olabilir. Önerileni kontrol et.':dup?'Birden fazla benzer değer var. Önerileni kontrol et.':!it.safe&&!num&&!dot&&codeNear(f,o2.fold)?NEAR_NOTE:cut?SPLIT_NOTE:num?'Sayının yazımı farklı; ondalık yerini kontrol et.':mark?MARK_NOTE:ayri?SPLIT_NOTE:dot?DOT_NOTE:'Harfler aynı, nokta veya işaretler farklı.';
    return;
  }
  const pk=partKey(s);
  if(pk&&X.parts.has(pk)){
    const o2=X.parts.get(pk);hit(o2);it.reason='Baştaki sıfır eksik';const im=markSig(f).replace(/\d+(?=\D\|)/g,''),mark=(im!==markSig(o2.fold).replace(/\d+(?=\D\|)/g,'')||/[.,]/.test(im))&&!codeSame(f,o2.fold,true);it.safe=X.partN.get(pk)===1&&dotSame(s,o2.raw)&&!mark;
    it.fixKey=fa.length<alnumOnly(o2.fold).length;
    it.detail='Kodun parçalarında baştaki sıfır farklı.'+(X.partN.get(pk)===1?it.safe?'':' '+(!dotSame(s,o2.raw)?DOT_NOTE:dotCode(f)&&dotCode(o2.fold)?'Önerileni kontrol et.':MARK_NOTE):' Listede buna uyan birden fazla değer var. Önerileni kontrol et.');
    return;
  }
  if(classifyNames(it,s,X)) return;
  const ok=orderKey(s);
  if(ok&&X.ords.has(ok)){
    hit(X.ords.get(ok));it.reason='Sözcük sırası farklı';it.safe=false;it.fixKey=true;
    it.detail=X.ordN.get(ok)>1?'Birden fazla benzer değer var. Önerileni kontrol et.':'Aynı sözcükler, sırası farklı. Önerileni kontrol et.';
    return;
  }
  /* Kodda (rakam var, uzun sözcük yok) bir harf farkı yazım hatası değil başka koddur: F-11-12 ile E-11-12 */
  if(fa.length>=4&&!(/[0-9]/.test(fa)&&!/[a-z]{4}/.test(fa))){
    const limit=fa.length>=8?2:1;
    let best=limit+1,bo=null,ties=0;
    for(const x of list){
      if(x.isN) continue;
      const al=alnumOnly(x.fold);
      const d=editDistance(fa,al,limit);
      if(d<=limit&&digitsIn(fa)===digitsIn(al)){
        if(d<best){best=d;bo=x;ties=1}else if(d===best)ties++;
      }
    }
    if(bo){hit(bo);it.reason='Olası yazım hatası';it.fixKey=true;it.safe=false;it.detail=ties>1?'Birden fazla benzer değer var. Önerileni kontrol et.':`${best} harf farklı. Önerileni kontrol et.`}
  }
}
/* Sütundaki her değerin satırları: binlerce düzeltmede sütun her seferinde baştan gezilmez */
const valKey=v=>typeof v+':'+excelStr(v);
function rowIndex(col){const m=new Map();for(let i=0;i<col.values.length;i++){const v=cellVal(col,i);if(v===null) continue;const k=valKey(v),l=m.get(k);if(l) l.push(i);else m.set(k,[i])}return m}
function replaceIn(col,oldVal,newVal,log,idx){
  const oldIsDate=col.type==='date',rows=(idx||rowIndex(col)).get(valKey(oldVal))||[];
  for(const i of rows){
    log.push([col,i,col.values[i]]);
    col.values[i]=oldIsDate&&typeof newVal==='number'?(newVal-25569)*864e5:newVal;
  }
  if(idx) idx.delete(valKey(oldVal));
  return rows.length;
}
function applyMatch(onlySafe,only){
  const w=getWS(MODEL.active),o=getWS(MATCH.g),kc=wsOf(w,MATCH.key),lc=wsOf(o,MATCH.list);
  const log=[],made=[],kx=rowIndex(kc),lx=rowIndex(lc);let total=0;const batch=++MATCH.seq;
  MATCH.items.forEach(it=>{
    if(!(only?only.includes(it):onlySafe?it.safe:it.apply)) return;
    const txt=it.newText;
    if(txt===''||txt===undefined) return;
    const one=[];let nv;
    if(it.side==='list'){
      nv=it.dateFix&&txt===it.newShown?it.keyVal:it.reason==='Sayı metin olarak kayıtlı'&&it.keyIsNum?it.keyVal:(typeof it.keyVal==='number'&&txt===excelStr(it.keyVal)?it.keyVal:txt);
      total+=replaceIn(lc,it.listVal,nv,one,lx);
    }else{
      nv=it.dateFix&&txt===it.newShown?it.listVal:(typeof it.listVal==='number'&&txt===excelStr(it.listVal))?it.listVal:txt;
      total+=replaceIn(kc,it.keyVal,nv,one,kx);
    }
    if(!one.length) return;
    one.forEach(x=>{x.push(x[0].values[x[1]]);log.push(x)});
    /* Değişenler listesi: her düzeltmenin eski ve yeni değeri; satır satır geri alınır */
    made.push({id:++MATCH.seq,batch,side:it.side,where:(it.side==='list'?o.label+' · '+MATCH.list:w.label+' · '+MATCH.key),from:it.side==='list'?it.listRaw:it.keyRaw,to:txt,n:one.length,reason:it.reason,cells:one,
      pair:{side:it.side,from:it.side==='list'?it.listVal:it.keyVal,to:it.newText,reason:it.reason},ws:[w,o]});
  });
  if(log.length){
    const entry=onlySafe?{type:'autofix',key:MATCH.key,g:MATCH.g,list:MATCH.list}:{type:'fix',key:MATCH.key,g:MATCH.g,list:MATCH.list,pairs:made.map(c=>c.pair)};
    (w.log=w.log||[]).push(entry);
    made.forEach(c=>{c.entry=entry;c.key=MATCH.key;c.g=MATCH.g;c.list=MATCH.list});
    MATCH.changes.push(...made);
    MATCH.undoEntry=entry;
    MATCH.undo=log;MATCH.undoBatch=batch;
    w.dirty=true;o.dirty=true;w.edited=true;o.edited=true;
    recomputeAll();
  }
  const left=diagnose(kc,lc).reduce((a,x)=>a+x.cnt,0);
  MATCH.msg=tt(`${fmtInt(total)} hücre düzeltildi. `+(left?`${fmtInt(left)} satır hâlâ eşleşmiyor.`:'Tüm satırlar eşleşti.'),
    `${fmtInt(total)} ${total===1?'cell':'cells'} fixed. `+(left?`${fmtInt(left)} ${left===1?'row still does':'rows still do'} not match.`:'All rows matched.'));
  MATCH.items=diagnose(kc,lc);
  renderMatch();
}
function undoMatch(){
  if(!MATCH.undo) return;
  for(let i=MATCH.undo.length-1;i>=0;i--){const [c,r,v]=MATCH.undo[i];c.values[r]=v}
  MATCH.undo=null;recomputeAll();
  const w=getWS(MODEL.active);
  if(MATCH.undoEntry){w.log=(w.log||[]).filter(e=>e!==MATCH.undoEntry);MATCH.undoEntry=null}
  MATCH.changes=MATCH.changes.filter(c=>c.batch!==MATCH.undoBatch);
  MATCH.items=diagnose(wsOf(w,MATCH.key),wsOf(getWS(MATCH.g),MATCH.list));
  MATCH.msg='Son düzeltme geri alındı.';
  renderMatch();
}
/* Değişenler listesinden tek satırı (ya da hepsini) geri alır. Düzeltmeden sonra elle değişmiş hücreye dokunmaz. */
function undoChanges(ids){
  let back=0,skip=0;
  const pick=MATCH.changes.filter(c=>ids.includes(c.id)).reverse();
  pick.forEach(c=>{
    for(let i=c.cells.length-1;i>=0;i--){const [col,r,old,now]=c.cells[i];
      if(col.values[r]===now||(typeof col.values[r]===typeof now&&excelStr(col.values[r])===excelStr(now))){col.values[r]=old;back++}else skip++}
    const e=c.entry,rest=MATCH.changes.filter(x=>x.entry===e&&x!==c&&!ids.includes(x.id));
    if(e){
      if(rest.length){e.type='fix';e.pairs=rest.map(x=>x.pair)}
      else c.ws.forEach(w=>{if(w.log) w.log=w.log.filter(x=>x!==e)});
    }
    c.ws.forEach(w=>{w.dirty=true});
  });
  MATCH.changes=MATCH.changes.filter(c=>!ids.includes(c.id));
  if(MATCH.undoBatch&&!MATCH.changes.some(c=>c.batch===MATCH.undoBatch)){MATCH.undo=null;MATCH.undoEntry=null}
  else if(pick.some(c=>c.batch===MATCH.undoBatch)) MATCH.undo=MATCH.changes.filter(c=>c.batch===MATCH.undoBatch).flatMap(c=>c.cells);
  recomputeAll();
  const w=getWS(MODEL.active),kc=wsOf(w,MATCH.key),lc=groupsOn().includes(MATCH.g)?wsOf(getWS(MATCH.g),MATCH.list):null;
  if(kc&&lc) MATCH.items=diagnose(kc,lc);
  MATCH.msg=`${fmtInt(back)} hücre eski değerine döndü.`+(skip?` ${fmtInt(skip)} hücre düzeltmeden sonra değiştiği için dokunulmadı.`:'');
  renderMatch();
}
/* Okurken birleştirilen yazımlar (Veri kontrolü > Farklı yazımları birleştir): bu ekran onları eşleşmiş sayar,
   ama Excel'deki dosyada DÜŞEYARA'nın ne yapacağı ayrıca söylenir. Eklentideki eşleşme kontrolüyle aynı sonuç:
   boşluk ve Türkçe karakter farkı #YOK verir; yalnız büyük/küçük harf farkını Excel eşleştirir. */
function matchReadFixes(lc){
  const col=STATE.byName&&STATE.byName.get(MATCH.key);
  if(!col||!lc) return null;
  const inList=new Set();for(let i=0;i<lc.values.length;i++){const v=cellVal(lc,i);if(v!==null&&v!==undefined&&v!=='')inList.add(excelStr(v))}
  const cnt=new Map();for(const r of STATE.rawData){const v=r[col.index];if(typeof v==='string')cnt.set(v,(cnt.get(v)||0)+1)}
  const na=[],cs=[];
  /* Okurken kırpılan boşluklar (dosyada "AY-101 " yazıyor) */
  MODEL.tables.filter(t=>t.on&&t.group===MODEL.active).forEach(t=>{const m=(t.trims||{})[MATCH.key];if(!m)return;
    m.forEach((n,v)=>{const to=v.replace(/\s+/g,' ').trim();const canon=STATE.opts.mergeVariants&&col.merged?((col.merged.find(x=>x.variants.includes(to))||{}).to||to):to;
      if(inList.has(canon))na.push([v,canon,n])})});
  /* Farklı yazımları birleştir açıkken birleşen değerler */
  if(STATE.opts.mergeVariants&&col.merged) col.merged.forEach(m=>{if(!inList.has(m.to))return;m.variants.forEach(v=>{const n=cnt.get(v)||0;if(!n)return;
    if(v.toLocaleLowerCase('tr')===m.to.toLocaleLowerCase('tr')||v.toLowerCase()===m.to.toLowerCase())cs.push([v,m.to,n]);else na.push([v,m.to,n])})});
  if(!na.length&&!cs.length) return null;
  const sum=a=>a.reduce((x,y)=>x+y[2],0);
  const wrap=el('div',{class:'fxnote'},el('b',{text:tt('Okurken düzeltilenler. ','Fixed while reading. ')}),
    tt(`Program farklı yazımları okurken birleştirdi, bu yüzden aşağıdaki kontrol onları eşleşmiş sayar. Excel'deki dosyada: `,`The program merged spelling variants while reading, so the check below counts them as matched. In the Excel file: `)+
    (na.length?tt(`DÜŞEYARA ${fmtInt(sum(na))} satırda #YOK verir (boşluk veya harf farkı; okunurken düzeltildi, dosyada duruyor). `,`VLOOKUP returns #N/A on ${fmtInt(sum(na))} rows (spaces or letter differences). `):'')+
    (cs.length?tt(`${fmtInt(sum(cs))} satır yalnız büyük/küçük harfle farklı; Excel bunları eşleştirir, başka sistemlerde (SQL, Python) eşleşmez.`,`${fmtInt(sum(cs))} rows differ only in upper/lower case; Excel matches them, other systems (SQL, Python) do not.`):''));
  if(na.length) wrap.append(el('div',{class:'tw',style:'max-height:none'},el('table',{class:'t mx'},
    el('thead',null,el('tr',null,[tt('Dosyadaki değer','Value in file'),tt('Listedeki değer','Value in list'),tt('Satır','Rows'),tt('Excel\'de','In Excel')].map(h=>el('th',{text:h})))),
    el('tbody',null,na.map(([v,t,n])=>el('tr',null,el('td',{text:showSpaces(v)}),el('td',{text:t}),el('td',{class:'n',text:fmtInt(n)}),el('td',{text:'#YOK'})))))));
  return wrap;
}
/* Aynı türden onaylar tek onayda toplanır; aday belirsizse ya da fark harf (KIL, KİL), eksi, ondalık, ayrılma yeri (10-20, 1020) ya da şirket türüyse
   toplu onay düğmesi verilmez (eklentideki eşi: GroupOf) */
const wordsOf=s=>String(s).normalize('NFC').split(/[^\p{L}\p{N}]+/u).filter(Boolean);
const letterRisk=(a,b)=>{const m=new Map(wordsOf(b).map(w=>[foldKey(w),w]));return wordsOf(a).some(w=>m.has(foldKey(w))&&!dotSame(w,m.get(foldKey(w))))};
/* Fark yalnız şapkadaysa (Kar payı, Kâr payı) yazım hatası değil başka sözcük olabilir */
const hatOnly=(a,b)=>{const g=s=>lowerTr(cleanInvisible(s).normalize('NFC')),h=s=>g(s).replace(/â/g,'a').replace(/î/g,'i').replace(/û/g,'u');return g(a)!==g(b)&&h(a)===h(b)};
const bulkRisk=it=>/^Eksi işareti|ondalık/.test(it.detail)||it.detail.includes(DOT_NOTE)||it.reason==='Noktalama farkı'&&it.detail!==NEAR_NOTE&&/\d[.,]\d/.test(it.keyRaw+' '+it.listRaw)||it.detail===SPLIT_NOTE||hatOnly(it.keyRaw,it.listRaw)||letterRisk(it.keyRaw,it.listRaw)||firmDiff(it.keyRaw,it.listRaw);
const MATCH_AMBIG=/ birden fazla | yer değiştirmiş olabilir|^Birden fazla /;
function matchGroups(items){
  const m=new Map();
  for(const it of items){
    if(it.safe) continue;
    const yok=it.reason==='Listede yok',cok=!yok&&MATCH_AMBIG.test(it.detail),ozel=it.reason==='Noktalama farkı'&&!cok;
    const risk=!yok&&!cok&&bulkRisk(it),k=yok?'yok':cok?'cok':it.reason+(ozel?'|'+it.detail:'')+(risk?'|tek':'');
    let g=m.get(k);
    if(!g){g={k,items:[],rows:0,bulk:!yok&&!cok&&!risk,title:cok?tt('Birden fazla aday var','More than one candidate'):it.reason,note:yok||cok?'':it.detail};m.set(k,g)}
    if(g.note!==it.detail) g.note='';
    g.items.push(it);g.rows+=it.cnt;
  }
  return [...m.values()].sort((a,b)=>(a.k==='yok')-(b.k==='yok')||(b.bulk-a.bulk)||b.rows-a.rows);
}
function renderMatch(){
  const box=$('matchPanel');box.textContent='';
  const w=getWS(MODEL.active);
  if(!wsOf(w,MATCH.key)) MATCH.key=(w.cols.find(c=>c.type==='category'&&!c.source)||w.cols[0]).name;
  if(!groupsOn().includes(MATCH.g)) MATCH.g=groupsOn().find(g=>g!==w.g)||w.g;
  const o=getWS(MATCH.g);
  if(!wsOf(o,MATCH.list)){
    const me=fold(MATCH.key);
    MATCH.list=(o.cols.find(c=>fold(c.name)===me)||o.cols[0]).name;
  }
  const reset=()=>{MATCH.items=null;MATCH.msg=null;renderMatch()};
  const pick=(label,opts,val,fn)=>{const s=el('select',{onchange:e=>{fn(e.target.value);reset()}},opts.map(([v,t])=>el('option',{value:v,text:t})));s.value=val;return el('label',{class:'fxf'},el('span',{text:label}),s)};
  box.append(el('div',{class:'fxhead'},el('div',null,el('h2',{text:'Eşleşme kontrolü'}),el('p',{class:'finding',text:'İki sütun neden eşleşmiyor? Boşluk, Türkçe karakter, büyük/küçük harf, metin olarak kayıtlı sayı, noktalama ve olası yazım hatalarını bulur.'}))));
  box.append(el('div',{class:'fxform'},
    pick(`Kontrol edilecek sütun (${w.label})`,w.cols.map(c=>[c.name,c.name]),MATCH.key,v=>{MATCH.key=v}),
    pick('Karşılaştırılacak liste',groupsOn().map(g=>[g,g===w.g?`Bu tablo (${getWS(g).label})`:getWS(g).label]),MATCH.g,v=>{MATCH.g=v;MATCH.list=null}),
    pick('Listedeki sütun',o.cols.map(c=>[c.name,c.name]),MATCH.list,v=>{MATCH.list=v}),
    el('div',{class:'fxf',style:'align-self:end'},el('button',{class:'btn main',type:'button',text:'Kontrol et',onclick:()=>{MATCH.items=diagnose(wsOf(w,MATCH.key),wsOf(o,MATCH.list));MATCH.msg=null;renderMatch()}}))));
  if(MATCH.run){MATCH.items=diagnose(wsOf(w,MATCH.key),wsOf(o,MATCH.list));MATCH.run=false}
  if(MATCH.msg) box.append(el('p',{class:'fxnote',text:MATCH.msg}));
  if(MATCH.undo) box.append(el('button',{class:'btn line',type:'button',text:'Son düzeltmeyi geri al',onclick:undoMatch}));
  if(MATCH.changes.length){
    const ch=MATCH.changes;
    box.append(el('div',{class:'mxsum'},el('b',{text:`Değişenler: ${fmtInt(ch.reduce((a,c)=>a+c.n,0))} hücre`}),el('span',{text:'Yanlış düzeltileni buradan tek tek geri alabilirsin.'}),
      el('button',{class:'btn line',type:'button',text:'Tümünü geri al',onclick:()=>undoChanges(ch.map(c=>c.id))})));
    box.append(el('div',{class:'tw',style:'max-height:260px'},el('table',{class:'t mx',id:'matchChanges'},
      el('thead',null,el('tr',null,['Nerede','Eski değer','Yeni değer','Hücre','Neden',''].map(h=>el('th',{text:h})))),
      el('tbody',null,ch.slice().reverse().map(c=>el('tr',null,el('td',{translate:'no',text:c.where}),el('td',{translate:'no',text:showSpaces(c.from)}),el('td',{translate:'no',text:showSpaces(c.to)}),el('td',{class:'n',text:fmtInt(c.n)}),el('td',{text:c.reason}),
        el('td',null,el('button',{class:'btn line',type:'button','aria-label':`${c.from} düzeltmesini geri al`,text:'Geri al',onclick:()=>undoChanges([c.id])}))))))));
  }
  if(!MATCH.items) return;
  const items=MATCH.items;
  const rf=matchReadFixes(wsOf(o,MATCH.list));
  if(rf) box.append(rf);
  if(!items.length){box.append(el('p',{class:'fxnote',text:'Tüm değerler listede bulundu.'}));return}
  const rows=items.reduce((a,x)=>a+x.cnt,0);
  const sum={};items.forEach(x=>{sum[x.reason]=(sum[x.reason]||0)+x.cnt});
  box.append(el('div',{class:'mxsum'},el('b',{text:`${fmtInt(rows)} satır eşleşmedi`}),Object.entries(sum).map(([k,v])=>el('span',{text:`${k}: ${fmtInt(v)}`}))));
  const say=(n,r)=>tt(`${fmtInt(n)} değer, ${fmtInt(r)} satır`,`${fmtInt(n)} ${n===1?'value':'values'}, ${fmtInt(r)} ${r===1?'row':'rows'}`);
  const safeN=items.filter(x=>x.safe).reduce((a,x)=>a+x.cnt,0);
  const actions=el('div',{class:'fxactions'});
  if(safeN) actions.append(el('button',{class:'btn main',type:'button',text:`Kesin olan ${fmtInt(safeN)} satırı düzelt`,onclick:()=>applyMatch(true)}));
  actions.append(el('button',{class:'btn line',type:'button',text:'İşaretlileri uygula',onclick:()=>applyMatch(false)}));
  box.append(actions);
  const table=list=>el('table',{class:'t mx'},
    el('thead',null,el('tr',null,['Düzelt','Bu tablodaki değer','Listedeki değer','Satır','Neden','Değişecek taraf','Yeni değer'].map(h=>el('th',{text:h})))),
    el('tbody',null,list.map(it=>{
      const c=el('input',{type:'checkbox','aria-label':`${it.keyRaw} düzeltilsin`,onchange:e=>{it.apply=e.target.checked}});c.checked=it.apply;
      const side=el('select',{'aria-label':'Değişecek taraf',onchange:e=>{it.side=e.target.value;it.newText=excelStr(it.side==='key'?it.listVal:it.keyVal);renderMatch()}},[['key','Bu tablo'],['list','Liste']].map(([v,t])=>el('option',{value:v,text:t})));side.value=it.side;
      const nv=el('input',{type:'text','aria-label':'Yeni değer',onchange:e=>{it.newText=e.target.value;if(e.target.value)it.apply=true;renderMatch()}});nv.value=it.newText||'';
      return el('tr',null,el('td',null,c),el('td',{text:showSpaces(it.keyRaw)}),el('td',{text:showSpaces(it.listRaw)}),el('td',{class:'n',text:fmtInt(it.cnt)}),
        el('td',null,el('div',{text:it.reason}),el('div',{class:'caption',text:it.detail})),el('td',null,side),el('td',null,nv));
    })));
  const detay=(k,list,label)=>{const d=el('details',{class:'mxdet',ontoggle:e=>{e.target.open?MATCH.open.add(k):MATCH.open.delete(k);if(e.target.open&&!e.target.querySelector('table')) e.target.append(el('div',{class:'tw',style:'max-height:420px'},table(list)))}},
    el('summary',{text:label}));if(MATCH.open.has(k)){d.append(el('div',{class:'tw',style:'max-height:420px'},table(list)));d.open=true}return d};
  const kesin=items.filter(x=>x.safe);
  if(kesin.length) box.append(detay('kesin',kesin,tt('Kesin olanların listesi','List of the certain ones')+' ('+say(kesin.length,safeN)+')'));
  for(const g of matchGroups(items)){
    const ex=g.items.slice().sort((a,b)=>b.cnt-a.cnt).slice(0,3).map(x=>g.k==='yok'?showSpaces(x.keyRaw):showSpaces(x.keyRaw)+' → '+showSpaces(x.listRaw)).join(', ');
    box.append(el('div',{class:'mxgrp','data-k':g.k},el('div',{class:'mxsum'},el('b',{text:g.title}),el('span',{text:say(g.items.length,g.rows)}),
      g.bulk?el('button',{class:'btn line',type:'button',text:tt('Hepsini eşleştir','Match all'),'aria-label':tt(`${g.title}: hepsini eşleştir`,'Match all in this group'),onclick:()=>applyMatch(false,g.items)}):null),
      g.note?el('p',{class:'caption',text:g.note}):null,el('p',{class:'caption',translate:'no',text:ex}),detay(g.k,g.items,tt('Ayrıntı','Details'))));
  }
}
const showSpaces=s=>String(s).replace(/ /g,(m,i,a)=>(i===0||i===a.length-1)?'␠':m).replace(/ /g,'␠');

/* ---------- Sekmeler ---------- */
/* Üst sekmeler kullanıcının sorusuna göre: Pano, Özet, Veriyi düzelt, Formül ve araçlar, Küp arşivi.
   İç bölümlerin adları (fx, match, tools ...) değişmedi; yalnız hangi sekmenin altında durdukları değişti. */
const MODE_GROUPS={duzelt:['check','match','compare'],arac:['fx','tools','scen','perf']};
const GROUP_LAST={duzelt:'check',arac:'fx'};
const SUB_LABEL={check:['Veri kontrolü','Data check'],match:['Eşleşme kontrolü','Match check'],compare:['Karşılaştır ve profil','Compare and profile'],
  fx:['Formüller','Formulas'],tools:['Araçlar','Tools'],scen:['Senaryolar','Scenarios'],perf:['Enflasyon ve bütçe','Inflation and budget']};
const XL_MODES=[].concat(MODE_GROUPS.duzelt,MODE_GROUPS.arac);
const groupOf=m=>m==='rep'?'pano':Object.keys(MODE_GROUPS).find(g=>MODE_GROUPS[g].includes(m))||m;
function renderSubmodes(g,m){
  const nav=$('submodes');nav.textContent='';
  const subs=MODE_GROUPS[g];nav.hidden=!subs;
  if(!subs) return;
  const tabs=el('div',{class:'subtabs',role:'tablist','aria-label':tt('Alt bölümler','Sections')},subs.map(k=>el('button',{type:'button',role:'tab','data-m':k,'aria-selected':String(k===m),text:tt(...SUB_LABEL[k]),onclick:()=>setMode(k)})));
  nav.append(tabs,cmdSearch());
}
function setMode(m){
  if(MODE_GROUPS[m]) m=GROUP_LAST[m];
  if(m==='xl') m=GROUP_LAST.arac;
  const prev=MODE;
  MODE=m;
  const g=groupOf(m);if(MODE_GROUPS[g]) GROUP_LAST[g]=m;
  document.querySelectorAll('#modes button').forEach(b=>b.setAttribute('aria-selected',String(b.dataset.m===g||b.dataset.m===m)));
  renderSubmodes(g,m);
  $('kpis').hidden=$('sheet').hidden=$('askBar').hidden=m!=='pano';
  $('filters').style.visibility=(m==='pano'||m==='ozet')?'':'hidden';
  $('filters').style.display=(m==='pano'||m==='ozet')?'':'none';
  $('panoTools').style.display=m==='pano'?'':'none';
  $('ddExport').hidden=m!=='pano';
  ['addChart','resetLayout','exportCsv','exportPano','printBtn'].forEach(id=>{const e=$(id);if(m!=='pano')e.dataset.keep=e.hidden?'1':'';if(m!=='pano')e.hidden=true;else if(id!=='resetLayout')e.hidden=false});
  $('fxPanel').hidden=m!=='fx';
  $('checkPanel').hidden=m!=='check';
  $('matchPanel').hidden=m!=='match';
  $('scenPanel').hidden=m!=='scen';
  $('toolPanel').hidden=m!=='tools'&&m!=='compare';
  $('perfPanel').hidden=m!=='perf';
  $('repPanel').hidden=m!=='rep';
  $('ozetPanel').hidden=m!=='ozet';
  $('arsivPanel').hidden=m!=='arsiv';
  closeDrill();
  ['ixBar','bmBar','slicers'].forEach(id=>{const e=$(id);if(e&&m!=='pano')e.hidden=true});
  if(m==='fx') renderFx();
  if(m==='check') renderCheck();
  if(m==='match') renderMatch();
  if(m==='scen') renderScen();
  if(m==='tools'||m==='compare') renderTools();
  if(m==='perf') renderPerf();
  if(m==='rep') renderReports();
  if(m==='ozet') renderOzet();
  if(m==='arsiv') renderArsiv().catch(e=>console.error(e));
  if(m==='pano'&&prev!=='pano') activate();
}

/* "Ne yapmak istiyorsun?": formül, araç ve bölüm adlarında arar; seçince oraya götürür */
function cmdIndex(){
  const out=[];
  Object.entries(SUB_LABEL).forEach(([k,l])=>out.push({t:tt(...l),k:'bölüm section',go:()=>setMode(k)}));
  out.push({t:tt('Pano','Dashboard'),k:'grafik chart',go:()=>setMode('pano')},{t:tt('Yönetici özeti','Executive summary'),k:'özet summary pdf',go:()=>setMode('ozet')},
    {t:tt('Küp arşivi','Cube archive'),k:'olap küp cube arşiv archive yedek',go:()=>setMode('arsiv')});
  Object.entries(FX).filter(([id])=>!FX_HIDDEN.has(id)).forEach(([id,d])=>out.push({t:d.label,k:tt('formül','formula')+' '+(d.group||'')+' '+id,go:()=>{FXS.id=id;FXS.p={};FXS.note=null;setMode('fx')}}));
  TOOL_LIST.forEach(([gr,items])=>items.forEach(([id,t])=>out.push({t,k:gr,go:()=>{TOOLS.id=id;TOOLS.res=null;TOOLS.note=null;TOOLS.p={};setMode(TOOL_CMP.has(id)?'compare':'tools')}})));
  return out;
}
function cmdSearch(){
  const wrap=el('div',{class:'cmdsearch'});
  const list=el('ul',{class:'cmdres',role:'listbox',hidden:true});
  const inp=el('input',{type:'search',placeholder:tt('Ne yapmak istiyorsun? (ör. düşeyara, yinelenen)','What do you want to do? (e.g. lookup, duplicates)'),'aria-label':tt('Ne yapmak istiyorsun?','What do you want to do?'),autocomplete:'off'});
  let hits=[];
  const show=()=>{
    const q=fold(inp.value.trim());list.textContent='';
    if(!q){list.hidden=true;return}
    const words=q.split(/\s+/);
    hits=cmdIndex().filter(x=>{const h=fold(x.t+' '+x.k);return words.every(w=>h.includes(w))}).slice(0,8);
    hits.forEach(x=>list.append(el('li',null,el('button',{type:'button',text:x.t,onclick:()=>{inp.value='';list.hidden=true;x.go()}}))));
    if(!hits.length) list.append(el('li',{class:'caption',text:tt('Bulunamadı. Başka bir kelime dene.','Nothing found. Try another word.')}));
    list.hidden=false;
  };
  inp.addEventListener('input',show);
  inp.addEventListener('keydown',e=>{if(e.key==='Enter'&&hits[0]){e.preventDefault();const x=hits[0];inp.value='';list.hidden=true;x.go()}else if(e.key==='Escape'){inp.value='';list.hidden=true}});
  wrap.append(inp,list);
  return wrap;
}

/* ---------- Senaryolar: yapılan işlemleri kaydet, başka dosyada yeniden çalıştır ---------- */
const SC={prompt:false,plan:null,map:{},clear:false,msg:null,importErr:null};
const SC_KEY='otopano.senaryolar';
function scList(){try{const v=JSON.parse(store(SC_KEY)||'[]');return Array.isArray(v)?v:[]}catch(e){return []}}
function scSave(list){store(SC_KEY,JSON.stringify(list))}
function groupRef(w,g,names){return g===w.g?{self:true}:{label:getWS(g).label,cols:names.filter(Boolean)}}
function serializeSteps(w){
  const steps=[];
  (w.log||[]).forEach(e=>{
    if(e.type==='calc'){
      const c=e.col,def=FX[c.spec.id],p={...c.spec.p};
      const gf=def.fields.filter(f=>f.t==='group');
      gf.forEach(f=>{
        const names=def.fields.filter(x=>x.t==='gcol'&&x.g===f.k&&(!x.show||x.show(p))).map(x=>p[x.k]);
        p[f.k]=groupRef(w,p[f.k],names);
      });
      steps.push({type:'calc',id:c.spec.id,p,name:c.name,out:c.out?(c.out===defaultOut(w)?'@':c.out):null,fallback:c.spec.fallback});
    }else if(e.type==='sum'){
      steps.push({type:'sum',col:e.sum.col,fn:e.sum.fn,label:e.sum.label});
    }else if(e.type==='autofix'||e.type==='fix'){
      steps.push({type:e.type,key:e.key,g:groupRef(w,e.g,[e.list]),list:e.list,pairs:e.pairs});
    }
  });
  return steps;
}
function stepTitle(st){
  if(st.type==='calc') return `${(FX[st.id]||{label:st.id}).label.split(':')[0]} → ${st.name}`;
  if(st.type==='sum') return `${st.label}: ${st.col}`;
  if(st.type==='autofix') return `Eşleşme: kesin farkları düzelt (${st.key})`;
  return `Eşleşme: onaylı ${st.pairs.length} düzeltme (${st.key})`;
}
/* Ad, büyük/küçük harf ve Türkçe karakter farkını yok sayarak sütun bulur */
const findCol=(w,name,map)=>{
  const target=map&&map[fold(name)]?map[fold(name)]:name;
  return w.cols.find(c=>c.name===target)||w.cols.find(c=>fold(c.name)===fold(target))||null;
};
function resolveGroup(ref,w){
  if(!ref||ref.self) return w.g;
  const gs=groupsOn().filter(g=>g!==w.g);
  const hasAll=g=>(ref.cols||[]).every(n=>findCol(getWS(g),n,SC.map));
  return gs.find(g=>fold(getWS(g).label)===fold(ref.label||'')&&hasAll(g))||gs.find(hasAll)||null;
}
function planScenario(sc,w){
  const virtual=new Map();
  w.cols.forEach(c=>virtual.set(fold(c.name),c.name));
  const has=(wsX,name)=>{
    if(wsX===w&&virtual.has(fold(SC.map[fold(name)]||name))) return true;
    return !!findCol(wsX,name,SC.map);
  };
  return sc.steps.map(st=>{
    const miss=[];let listLabel=null;
    if(st.type==='calc'){
      const def=FX[st.id];
      if(!def||!Array.isArray(def.fields)) return {st,ok:false,why:'Bu programda olmayan bir formül.',miss};
      const gids={};
      def.fields.filter(f=>f.t==='group').forEach(f=>{
        gids[f.k]=resolveGroup(st.p[f.k],w);
        if(!gids[f.k]) listLabel=(st.p[f.k]&&st.p[f.k].label)||'liste';
      });
      if(listLabel) return {st,ok:false,why:`${listLabel} listesi açık değil. Dosya ekle ile onu da yükle.`,miss};
      def.fields.forEach(f=>{
        if(f.show&&!f.show(st.p)) return;
        const v=st.p[f.k];
        if(['col','calc'].includes(f.t)||(f.t==='colopt'&&v)){
          if(v&&!has(w,v)) miss.push({name:v,ws:w});
        }else if(f.t==='gcol'&&v){
          const o=getWS(gids[f.g]);
          if(!has(o,v)) miss.push({name:v,ws:o});
        }
      });
      if(!miss.length) virtual.set(fold(st.name),st.name);
      return {st,ok:!miss.length,why:miss.length?'Sütun bulunamadı.':'',miss,gids};
    }
    if(st.type==='sum'){
      if(!has(w,st.col)) miss.push({name:st.col,ws:w});
      return {st,ok:!miss.length,why:miss.length?'Sütun bulunamadı.':'',miss};
    }
    const g=resolveGroup(st.g,w);
    if(!g) return {st,ok:false,why:'Karşılaştırılacak liste açık değil.',miss};
    if(!has(w,st.key)) miss.push({name:st.key,ws:w});
    if(!has(getWS(g),st.list)) miss.push({name:st.list,ws:getWS(g)});
    return {st,ok:!miss.length,why:miss.length?'Sütun bulunamadı.':'',miss,g};
  });
}
function runScenario(sc,w){
  if(SC.clear){
    w.cols=w.cols.filter(c=>!c.spec);w.summary=[];w.log=[];
  }
  const plan=planScenario(sc,w);
  const renamed={};
  const nameOf=(wsX,n)=>{
    if(wsX===w&&renamed[fold(n)]) return renamed[fold(n)];
    const c=findCol(wsX,n,SC.map);return c?c.name:n;
  };
  let done=0,skipped=0,warn=0;
  plan.forEach(pl=>{
    if(!pl.ok){skipped++;return}
    const st=pl.st;
    if(st.type==='calc'){
      const def=FX[st.id],p={...st.p};
      def.fields.forEach(f=>{
        if(f.t==='group') p[f.k]=pl.gids[f.k];
      });
      def.fields.forEach(f=>{
        if(!p[f.k]) return;
        if(['col','colopt','calc'].includes(f.t)) p[f.k]=nameOf(w,p[f.k]);
        else if(f.t==='gcol') p[f.k]=nameOf(getWS(p[f.g]),p[f.k]);
      });
      const out=st.out==='@'?defaultOut(w):st.out;
      const col=addCalc(w,{id:st.id,p,fallback:st.fallback},{name:st.name,out:out?safeSheet(out):undefined});
      if(col.name!==st.name) renamed[fold(st.name)]=col.name;
      warn+=countErrs(col);
    }else if(st.type==='sum'){
      const z={col:nameOf(w,st.col),fn:st.fn,label:st.label};
      w.summary.push(z);(w.log=w.log||[]).push({type:'sum',sum:z});w.dirty=true;
    }else{
      const o=getWS(pl.g),kc=findCol(w,st.key,SC.map),lc=findCol(o,st.list,SC.map);
      if(st.type==='autofix'){
        const items=diagnose(kc,lc),lg=[],kx=rowIndex(kc),lx=rowIndex(lc);
        items.filter(i=>i.safe).forEach(it=>{
          if(it.side==='list') replaceIn(lc,it.listVal,it.keyVal,lg,lx);
          else replaceIn(kc,it.keyVal,it.listVal,lg,kx);
        });
      }else{
        const lg=[];
        st.pairs.forEach(pr=>{
          const col=pr.side==='list'?lc:kc;
          const isN=typeof pr.from==='number';
          replaceIn(col,pr.from,isN&&numberLiteral(pr.to)?numberLiteral(pr.to).val:pr.to,lg);
        });
      }
      w.log=w.log||[];w.log.push({type:st.type,key:kc.name,g:pl.g,list:lc.name,pairs:st.pairs});
      w.dirty=true;w.edited=true;o.dirty=true;o.edited=true;
      recomputeAll();
    }
    done++;
  });
  recomputeAll();
  SC.msg=`${done} adım çalıştı`+(skipped?`, ${skipped} adım atlandı`:'')+(warn?`. Formüllerde toplam ${fmtInt(warn)} hata var, Eşleşme kontrolüne bak.`:'.');
  SC.plan=null;SC.clear=false;
}
function downloadJson(sc){
  const blob=new Blob([JSON.stringify(sc,null,2)],{type:'application/json'});
  const url=URL.createObjectURL(blob);
  const a=el('a',{download:safeName(sc.name)+'.otopano.json',href:url});
  document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),2000);
}
function validScenario(o){
  return o&&typeof o.name==='string'&&Array.isArray(o.steps)&&o.steps.every(s=>s&&['calc','sum','autofix','fix'].includes(s.type)&&(s.type!=='calc'||(typeof s.id==='string'&&s.p&&typeof s.p==='object'&&typeof s.name==='string'))&&(s.type!=='fix'||Array.isArray(s.pairs)));
}
async function importScenario(file){
  try{
    if(file.size>1024*1024) throw new Error(tt('1 MB sınırını aşıyor','exceeds the 1 MB limit'));
    const o=JSON.parse(await file.text());
    if(!validScenario(o)) throw new Error('biçim uygun değil');
    const list=scList().filter(x=>x.name!==o.name);list.unshift(o);scSave(list);
    SC.msg=`${o.name} senaryosu eklendi.`;
  }catch(e){SC.msg=`${file.name} okunamadı: ${e.message}`}
  renderScen();
}
function renderScen(){
  const box=$('scenPanel');box.textContent='';
  const w=getWS(MODEL.active);
  const steps=serializeSteps(w);
  const imp=el('input',{type:'file',accept:'.json',hidden:true,onchange:e=>{const f=e.target.files[0];e.target.value='';if(f)importScenario(f)}});
  box.append(el('div',{class:'fxhead'},
    el('div',null,el('h2',{text:'Senaryolar'}),el('p',{class:'finding',text:'Yaptığın formül, toplam ve eşleşme işlemlerini kaydet. Gelecek ay yeni dosyayı açıp tek düğmeyle aynı adımları çalıştır. Sütunlar adlarıyla bulunur, sıraları değişse de olur.'})),
    el('div',{class:'fxtools'},imp,el('button',{class:'btn line',type:'button',text:'Dosyadan senaryo al',onclick:()=>imp.click()}))));
  if(SC.msg) box.append(el('p',{class:'fxnote',text:SC.msg}));
  /* Kaydet */
  const save=el('div',{class:'scsave'});
  save.append(el('h3',{text:`Şu anki işlemler: ${w.label}`}));
  if(!steps.length) save.append(el('p',{class:'finding',text:'Henüz kaydedilecek işlem yok. Formüller sekmesinden adım ekle.'}));
  else{
    save.append(el('ol',{class:'scsteps'},steps.map(st=>el('li',{text:stepTitle(st)}))));
    const nm=el('input',{type:'text','aria-label':'Senaryo adı',placeholder:'Örnek: Aylık satış raporu'});
    const doSave=()=>{
      const name=nm.value.trim();
      if(!name){SC.msg='Senaryoya bir ad ver.';renderScen();return}
      const list=scList().filter(x=>x.name!==name);
      list.unshift({name,saved:OrtakZaman.yerelGun(),source:w.label,steps});
      scSave(list);SC.msg=`${name} kaydedildi.`;SC.prompt=false;renderScen();
    };
    save.append(el('div',{class:'fxactions'},nm,el('button',{class:'btn main',type:'button',text:'Senaryoyu kaydet',onclick:doSave})));
    if(SC.prompt) setTimeout(()=>nm.focus(),0);
  }
  box.append(save);
  /* Kayıtlı senaryolar */
  const list=scList();
  const wrap=el('div',{class:'scsave'},el('h3',{text:'Kayıtlı senaryolar'}));
  if(!list.length) wrap.append(el('p',{class:'finding',text:'Kayıtlı senaryo yok.'}));
  list.forEach(sc=>{
    wrap.append(el('div',{class:'scrow'},
      el('div',null,el('b',{text:sc.name}),el('span',{class:'finding',text:`  ${sc.steps.length} adım${sc.saved?', '+sc.saved:''}${sc.source?', kaynak: '+sc.source:''}`})),
      el('div',{class:'fxbtns'},
        el('button',{class:'btn main',type:'button',text:'Bu tabloda çalıştır',onclick:()=>{SC.plan=sc;SC.map={};SC.msg=null;renderScen()}}),
        el('button',{class:'btn',type:'button',text:'Dosyaya indir',onclick:()=>downloadJson(sc)}),
        el('button',{class:'btn',type:'button',text:'Sil',onclick:()=>{if(!confirm(`${sc.name} silinsin mi?`))return;scSave(scList().filter(x=>x.name!==sc.name));renderScen()}}))));
  });
  box.append(wrap);
  /* Çalıştırma planı */
  if(SC.plan){
    const sc=SC.plan,plan=planScenario(sc,w);
    const pb=el('div',{class:'scsave scplan'},el('h3',{text:`${sc.name}: ${w.label} üzerinde çalışacak`}));
    pb.append(el('table',{class:'t'},el('thead',null,el('tr',null,['Adım','Durum'].map(h=>el('th',{text:h})))),
      el('tbody',null,plan.map(pl=>el('tr',null,el('td',{text:stepTitle(pl.st)}),el('td',{class:pl.ok?'':'bad',text:pl.ok?'Hazır':pl.why}))))));
    const missing=new Map();
    plan.forEach(pl=>pl.miss.forEach(m=>{if(!missing.has(fold(m.name)))missing.set(fold(m.name),m)}));
    if(missing.size){
      pb.append(el('p',{class:'finding',text:'Bu sütunlar yeni dosyada başka bir adla olabilir. Karşılığını seç:'}));
      const grid=el('div',{class:'fxform'});
      missing.forEach((m,k)=>{
        const s=el('select',{onchange:e=>{if(e.target.value)SC.map[k]=e.target.value;else delete SC.map[k];renderScen()}},[['','Seç'],...m.ws.cols.map(c=>[c.name,c.name])].map(([v,t])=>el('option',{value:v,text:t})));
        s.value=SC.map[k]||'';
        grid.append(el('label',{class:'fxf'},el('span',{text:m.name}),s));
      });
      pb.append(grid);
    }
    const hasCalc=w.cols.some(c=>c.spec)||w.summary.length;
    const actions=el('div',{class:'fxactions'});
    if(hasCalc){
      const c=el('input',{type:'checkbox',onchange:e=>{SC.clear=e.target.checked}});c.checked=SC.clear;
      actions.append(el('label',{class:'toggle'},c,el('span',{text:'Önce mevcut formülleri kaldır'})));
    }
    const okN=plan.filter(p=>p.ok).length;
    actions.append(el('button',{class:'btn main',type:'button',text:okN===plan.length?'Çalıştır':`${okN} adımı çalıştır, gerisini atla`,disabled:okN===0,onclick:()=>{runScenario(sc,w);renderScen()}}),
      el('button',{class:'btn',type:'button',text:'Vazgeç',onclick:()=>{SC.plan=null;renderScen()}}));
    pb.append(actions);
    box.append(pb);
  }
  /* Sonuç */
  const calc=w.cols.filter(c=>c.spec);
  if(calc.length&&!SC.plan) box.append(el('div',{class:'fxactions'},el('button',{class:'btn main',type:'button',text:"Excel'e aktar",onclick:()=>downloadXlsx()}),el('button',{class:'btn line',type:'button',text:'Formülleri gör',onclick:()=>setMode('fx')})));
}
