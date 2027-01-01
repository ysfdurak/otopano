'use strict';
const $=id=>document.getElementById(id);
function el(tag,props,...kids){
  const e=document.createElement(tag);
  if(props) for(const [k,v] of Object.entries(props)){
    if(k==='class') e.className=v;
    else if(k==='text') e.textContent=v;
    else if(k.startsWith('on')) e.addEventListener(k.slice(2),v);
    else if(k==='style') e.setAttribute('style',v);
    else if(v===true) e.setAttribute(k,'');
    else if(v!==false&&v!==null&&v!==undefined) e.setAttribute(k,v);
  }
  kids.flat().forEach(c=>{if(c!==null&&c!==undefined&&c!==false)e.append(c)});
  return e;
}
function store(k,v){try{if(v===undefined)return localStorage.getItem(k);if(v===null)localStorage.removeItem(k);else localStorage.setItem(k,v)}catch(e){return null}}

/* ---------- Tema ---------- */
const PAL={
  light:{cat:['#2a78d6','#eb6834','#1baf7a','#eda100','#e87ba4','#008300','#6250d6','#e34948'],gray:'#a8a69f',surface:'#fcfcfb',grid:'#e1e0d9',axis:'#c3c2b7',ink:'#0b0b0b',ink2:'#52514e',muted:'#6f6d68',
    ramp:['#cde2fb','#9ec5f4','#6da7ec','#3987e5','#256abf','#184f95','#0d366b']},
  dark:{cat:['#3987e5','#d95926','#199e70','#c98500','#d55181','#008300','#9085e9','#e66767'],gray:'#6b6a64',surface:'#1a1a19',grid:'#2c2c2a',axis:'#383835',ink:'#f0efec',ink2:'#c3c2b7',muted:'#a3a29a',
    ramp:['#123a6b','#184f95','#1c5cab','#2a78d6','#5598e7','#86b6ef','#cde2fb']}
};
let theme=store('otopano.theme')||(matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light');
const pal=()=>PAL[theme];
function applyTheme(t){
  theme=t;document.documentElement.setAttribute('data-theme',t);
  $('themeBtn').textContent=t==='dark'?'Açık tema':'Koyu tema';
}
applyTheme(theme);

/* ---------- Renk varlığa bağlıdır, sıraya değil ---------- */
function colorSlot(colName,value){
  const key=colName+'\u0000'+value;
  const map=STATE.colorMap;
  if(map.has(key)) return map.get(key);
  let used=0;for(const k of map.keys()) if(k.startsWith(colName+'\u0000')) used++;
  const slot=used<8?used:-1;
  map.set(key,slot);
  return slot;
}
const colorOf=(c,v)=>{const s=colorSlot(c,v);return s<0?pal().gray:pal().cat[s]};
const inkOn=hex=>{const n=parseInt(hex.slice(1),16),r=n>>16,g=n>>8&255,b=n&255;return (r*.299+g*.587+b*.114)>150?'#0b0b0b':'#ffffff'};

/* ---------- Dosya yükleme ---------- */
function showError(msg){const e=$('error');e.textContent=msg;e.hidden=!msg}
const MODEL={tables:[],errors:[],active:null};
let tableSeq=0;
/* Bir sayfadaki her tablo ayrı okunur; başlığı aynı olanlar tek tabloda toplanır */
function makeTables(file,sheet,rows){
  const merged=fillMerged(rows,rows.merges);rows.forEach((r,i)=>{if(!r.no)r.no=i+1});
  const parts=splitTables(rows),out=[];
  parts.forEach(p=>{p.rows.merged=merged;const t=makeTable(file,sheet,p.rows);if(!t) return;t.base=sheet||null;
    if(p.joined>1) t.notes.push({k:tt('Bölünmüş tablo:','Split table:'),t:tt(`Aynı başlıkla tekrar eden ${p.joined} parça tek tabloda toplandı${p.named?'; üstlerindeki ad Bölüm sütununa yazıldı':''}.`,`${p.joined} parts repeating the same heading were joined into one table${p.named?'; the title above each part became the Section column':''}.`)});
    if(p.csvNotes&&p.csvNotes.length) t.notes.unshift(...p.csvNotes);
    out.push(t)});
  if(out.length>1){const nm=t=>t.names.slice(0,3).join(', ');
    out.forEach((t,i)=>{const n=parts.find(p=>p.rows&&p.title&&makeTitle(p,t));t.partName=n?n.title:nm(t);t.split=file+'|'+(sheet||'');t.sheet=(sheet?sheet+' · ':'')+t.partName;
      t.notes.unshift({k:tt(`Bu sayfada ${out.length} ayrı tablo var.`,`This sheet holds ${out.length} separate tables.`),t:tt(`Gösterilen: ${nm(t)}. Ötekine Özet sayfasının üstünden geçilir.`,`Showing: ${nm(t)}. Switch to the others at the top of the Summary.`)})});}
  /* CSV'nin bütün dosyayı ilgilendiren uyarısı (ayraç) her tablonun notlarının başına gelir; satır uyarıları kendi tablosundadır (csvCheck) */
  if(rows.csvNotes&&rows.csvNotes.length) out.forEach(t=>t.notes.unshift(...rows.csvNotes));
  return out;
}
const makeTitle=(p,t)=>{const h=p.rows.find(r=>rowFill(r)>=2);return !!h&&t.names.length&&fold(h.find(v=>!isBlank(v)))===fold(t.names[0])};
function makeTable(file,sheet,rows){
  const shaped=shapeTable(rows,{file,sheet});
  if(!shaped||!shaped.data.length) return null;
  return {ind:shaped.ind||null,ids:shaped.ids||[],audit:shaped.audit||null,survey:shaped.survey||null,kind:shaped.kind||null,alt:shaped.alt||null,nums:shaped.nums||[],tidy:!!shaped.alt,id:++tableSeq,file,sheet:sheet||null,names:shaped.names,data:shaped.data,notes:shaped.notes,trims:shaped.trims||{},
    sig:shaped.names.map(fold).sort().join('|'),group:null,on:true};
}
/* Yan yana dönemleri satıra çevirmeyi aç/kapat: tablonun iki hâli de elde tutulur */
function tidySwitch(on){
  MODEL.tables.forEach(t=>{if(!t.alt||t.tidy===on)return;const a=t.alt;t.alt={names:t.names,data:t.data,notes:t.notes};t.names=a.names;t.data=a.data;t.notes=a.notes;t.tidy=on;t.id=++tableSeq;
    t.sig=t.names.map(fold).sort().join('|');t.group=null});
  MODEL.active=null;assignGroups();activate();
}
const tableLabel=t=>t.sheet?`${t.file} / ${t.sheet}`:t.file;
/* Zip bombası koruması: Excel dosyası açılmadan önce her parça akışla açılıp gerçekten çıkan bayt sayılır
   (dosyanın beyan ettiği boyuta güvenilmez). Sınır aşılınca okuma durur. */
const ZIP_MAX_OUT=800*1024*1024,ZIP_MAX_PARTS=20000;
async function zipGuard(buf){
  const u=new Uint8Array(buf);if(u.length<22||u[0]!==0x50||u[1]!==0x4b) return;
  const dv=new DataView(buf);let e=-1;
  for(let i=u.length-22;i>=Math.max(0,u.length-65558);i--){if(dv.getUint32(i,true)===0x06054b50){e=i;break}}
  if(e<0) throw new Error(tt('Excel dosyası bozuk (zip dizini yok)','The Excel file is damaged (no zip directory)'));
  const n=dv.getUint16(e+10,true);let p=dv.getUint32(e+16,true);
  if(n>ZIP_MAX_PARTS) throw new Error(tt('Excel dosyasında çok fazla parça var','The Excel file has too many parts'));
  const canStream=typeof DecompressionStream==='function';let total=0;
  for(let k=0;k<n;k++){
    if(p+46>u.length||dv.getUint32(p,true)!==0x02014b50) throw new Error(tt('Excel dosyası bozuk','The Excel file is damaged'));
    const method=dv.getUint16(p+10,true),csize=dv.getUint32(p+20,true),usize=dv.getUint32(p+24,true),nl=dv.getUint16(p+28,true),xl=dv.getUint16(p+30,true),cl=dv.getUint16(p+32,true),lo=dv.getUint32(p+42,true);
    p+=46+nl+xl+cl;
    if(lo+30>u.length) throw new Error(tt('Excel dosyası bozuk','The Excel file is damaged'));
    const start=lo+30+dv.getUint16(lo+26,true)+dv.getUint16(lo+28,true),end=Math.min(u.length,start+csize);
    if(method===0){total+=end-start}
    else if(method===8&&canStream){
      const rd=new Blob([u.subarray(start,end)]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
      try{for(;;){const {done,value}=await rd.read();if(done)break;total+=value.length;if(total>ZIP_MAX_OUT){await rd.cancel();break}}}
      catch(err){/* kırpılmış ya da bozuk parça: kütüphane kendisi hata verir */}
    }else total+=usize;
    if(total>ZIP_MAX_OUT) throw new Error(tt('Excel dosyası açılınca 800 MB sınırını aşıyor','The Excel file exceeds 800 MB when unpacked'));
  }
}
async function readTables(file,gec){
  if(file.size>200*1024*1024) throw new Error('200 MB sınırını aşıyor');
  const buf=await file.arrayBuffer();
  const ext=(file.name.split('.').pop()||'').toLowerCase();
  const out=[];
  if(['xlsx','xls','xlsm','ods','xlsb'].includes(ext)){
    await zipGuard(buf);
    const wb=XLSX.read(buf,{type:'array',cellNF:true,cellDates:false,cellFormula:true,cellStyles:true});
    if(gec()) return null;
    MODEL.books=MODEL.books||{};
    const book=bookFrom(file.name,wb,MODEL.books[file.name]);
    if(!book.sheets.some(s=>s.usable)) return out;
    MODEL.books[file.name]=book;
    return null;
  }else{
    out.push(...makeTables(file.name,null,parseDelimited(decodeText(buf)).rows));
  }
  return out;
}
function assignGroups(){
  const used=new Set(MODEL.tables.map(t=>t.group).filter(Boolean));
  const next=()=>{for(let i=0;;i++){const g=i<26?String.fromCharCode(65+i):'G'+(i+1);if(!used.has(g)){used.add(g);return g}}};
  MODEL.tables.forEach(t=>{
    if(t.group) return;
    const twin=MODEL.mergeSame===false?null:MODEL.tables.find(o=>o!==t&&o.group&&o.sig===t.sig);
    t.group=twin?twin.group:next();
  });
}
const groupList=()=>[...new Set(MODEL.tables.map(t=>t.group))].sort();
/* Süren okumanın sırası: okuma bitmeden yeni dosya, örnek ya da yapıştırılan tablo açılırsa geç biten eski dosya yenisine karışmaz.
   Karışınca iki dosyanın tutarları toplanıyordu. "Dosya ekle" sırayı değiştirmez: eklenen dosya zaten birleşecek. */
let okuma=0;
async function handleFiles(list,append){
  showError('');
  const files=[...list];
  if(!files.length) return;
  if(!append) okuma++;
  const benim=okuma,gec=()=>benim!==okuma;
  if(!append){MODEL.tables=[];MODEL.errors=[];MODEL.active=null;MODEL.books={};MODEL.mergeSame=true;Object.keys(WS).forEach(k=>delete WS[k])}
  destroyCharts();
  showStart();
  for(const file of files){
    $('status').textContent=`${file.name} okunuyor…`;
    await new Promise(r=>requestAnimationFrame(()=>setTimeout(r,0)));
    try{
      const got=await readTables(file,gec);
      if(gec()) return;
      if(got===null) continue;
      if(!got.length){MODEL.errors.push(`${file.name} içinde veri satırı bulunamadı. Dosyada en az bir başlık ve bir veri satırı olmalı.`);continue}
      /* Aynı dosya yeniden eklenirse eskisinin yerine geçer ve grubunu korur */
      got.forEach(t=>{
        const old=MODEL.tables.find(o=>o.file===t.file&&o.sheet===t.sheet);
        if(old){t.group=old.group;t.on=old.on;MODEL.tables.splice(MODEL.tables.indexOf(old),1)}
        MODEL.tables.push(t);
      });
    }catch(err){
      if(gec()) return;
      console.error(err);
      MODEL.errors.push(`${file.name} okunamadı. Dosya bozuk veya parola korumalı olabilir. Ayrıntı: ${err.message||err}`);
    }
  }
  $('status').textContent='';
  if(Object.keys(MODEL.books||{}).length){
    if(pickNeeded()){openPicker(append?'app':'start');return}
    commitBooks();
    return;
  }
  if(!MODEL.tables.length){showError(MODEL.errors.join(' '));MODEL.errors=[];return}
  assignGroups();
  activate();
}
const handleFile=f=>handleFiles([f],false);
function mergeTables(tabs){
  const index=new Map(),names=[],notes=[];
  tabs.forEach(t=>t.names.forEach(n=>{const k=fold(n);if(!index.has(k)){index.set(k,names.length);names.push(n)}}));
  const multi=tabs.length>1;
  const sourceNames=[];
  const uniqueName=base=>{let c=base,i=1;while(index.has(fold(c))){i++;c=`${base} ${i}`}index.set(fold(c),-1);return c};
  const fileCol=multi?uniqueName(tt('Kaynak Dosya','Source File')):null;
  const sheetCol=multi&&tabs.some(t=>t.sheet)?uniqueName(tt('Kaynak Sayfa','Source Sheet')):null;
  const pc=multi?sheetPeriods(tabs):null,perName=pc?uniqueName(tt('Dönem','Period')):null;
  if(pc){names.push(perName);notes.push({k:perName+':',t:tt(`${pc.from==='sheet'?'Sayfa':'Dosya'} adlarındaki dönem satırlara yazıldı; aylar birbiriyle kıyaslanabiliyor.`,`The period in the ${pc.from} names was written to the rows, so months can be compared.`)+(pc.guess?tt(` Yıl yazmıyor, ${pc.guess} sayıldı.`,` No year is given; ${pc.guess} was assumed.`):'')})}
  const core=names.length;
  if(fileCol){names.push(fileCol);sourceNames.push(fileCol)}
  if(sheetCol){names.push(sheetCol);sourceNames.push(sheetCol)}
  const data=[];
  tabs.forEach((t,ti)=>{
    const map=t.names.map(n=>index.get(fold(n)));
    const missing=names.slice(0,core).filter(n=>n!==perName&&!t.names.some(x=>fold(x)===fold(n)));
    if(missing.length) notes.push({k:tableLabel(t)+':',t:`Bu tabloda olmayan sütunlar boş kaldı: ${missing.join(', ')}.`});
    t.notes.forEach(n=>notes.push(multi?{k:tableLabel(t)+':',t:`${n.k} ${n.t}`,err:n.err}:n));
    t.data.forEach(r=>{
      const o=new Array(names.length).fill(null);
      for(let i=0;i<map.length;i++) o[map[i]]=r[i]===undefined?null:r[i];
      if(r.no!==undefined) o.no=multi?t.file+' '+r.no:r.no;
      if(pc) o[core-1]=pc.iso[ti];
      if(fileCol) o[core]=t.file;
      if(sheetCol) o[core+1]=t.sheet||'';
      data.push(o);
    });
  });
  if(tabs.length===1&&tabs[0].sourceNames) tabs[0].sourceNames.forEach(n=>{if(!sourceNames.includes(n))sourceNames.push(n)});
  return {names,data,notes,sourceNames};
}
/* Her ay ayrı sayfada ya da dosyada: adlardaki dönem okunur. Tabloda zaten tarih varsa gerek yok */
function sheetPeriods(tabs){
  const dated=t=>t.names.some((_,c)=>{let a=0,b=0;for(const r of t.data.slice(0,200)){const v=r[c];if(isMissing(v))continue;a++;if(typeof v==='string'&&parseDateLoose(v)!==null)b++}return a&&b/a>=.85});
  if(tabs.some(t=>t.tidy&&!t.survey||dated(t))) return null;
  for(const from of ['sheet','file']){
    const P=tabs.map(t=>parsePeriodHead(String(from==='sheet'?t.base||'':t.file.replace(/\.[^.]+$/,''))));
    if(P.some(p=>!p||p.k!==P[0].k)||P[0].k==='date') continue;
    let guess=0;P.forEach((p,i)=>{if(p.y===null){const m=String(tabs[i].file).match(/(?<!\d)(20\d{2})(?!\d)/);if(m)p.y=+m[1];else{p.y=new Date().getFullYear();guess=p.y}}});
    const iso=P.map(p=>new Date(p.k==='week'?weekStart(p.y,p.m):Date.UTC(p.y,p.m,p.d)).toISOString().slice(0,10));
    if(new Set(iso).size<2) continue;
    return {iso,from,guess};
  }
  return null;
}
function activate(){
  let tabs=MODEL.tables.filter(t=>t.on&&t.group===MODEL.active);
  if(!tabs.length){
    const g=groupList().find(x=>MODEL.tables.some(t=>t.on&&t.group===x));
    MODEL.active=g;
    tabs=MODEL.tables.filter(t=>t.on&&t.group===g);
  }
  let m=mergeTables(tabs);
  if(WS[MODEL.active]&&WS[MODEL.active].dirty&&WS[MODEL.active].key===tablesKey(MODEL.active)) m=wsToRaw(WS[MODEL.active]);
  const label=tabs.length===1?tableLabel(tabs[0]).replace(/ \/ .*$/,MODEL.tables.filter(t=>t.file===tabs[0].file).length>1?' / '+tabs[0].sheet:''):`${tabs.length} tablo birleşik`;
  const prevOpts=STATE.opts;
  ingestRaw(m.names,m.data,m.notes,label);
  STATE.sourceNames=m.sourceNames;STATE.tidy=tabs.some(t=>t.tidy);STATE.ind=tabs.length===1&&tabs[0].tidy?tabs[0].ind:null;STATE.forceId=tabs.flatMap(t=>t.tidy?t.ids:[]);STATE.tidyKind=(tabs.find(t=>t.tidy)||{}).kind||null;STATE.audit=auditJoin(tabs.map(t=>t.audit));STATE.survey=(tabs.find(t=>t.tidy&&t.survey)||{}).survey||null;STATE.forceNum=tabs.flatMap(t=>t.tidy?t.nums:[]);
  if(prevOpts) STATE.opts=prevOpts;
  layoutKey();
  seedEmbedded();
  restoreLayout();
  ixLoad();
  buildDataset();
  /* Farklı para birimleri toplanmasın: en çok satırı olan para birimiyle açılır */
  if(STATE.cur&&!STATE.filters[STATE.cur.name]) STATE.filters[STATE.cur.name]=new Set([STATE.cur.vals[0]]);
  applyEmbeddedFilters();
  if(!STATE.customized) STATE.specs=autoSpecs();
  else STATE.specs=STATE.specs.filter(specValid);
  showApp();
  renderAll();
  /* Yönetici önce özeti görsün: yeni dosyada Özet açılır (kullanıcı başka sekmedeyse orada kalır) */
  if(MODE==='pano'&&!EMBED&&!STATE.firstOpened&&!window.OTO_TEST_PANO){STATE.firstOpened=true;setMode('ozet')}
  else if(MODE!=='pano') setMode(MODE);
  if(START_GOAL){const g=START_GOAL;START_GOAL=null;setMode(g)}
}
let START_GOAL=null;
function layoutKey(){STATE.key=(EMBED?`otopano.dosya${EMBED.id}:`:'otopano.layout:')+STATE.names.join('|')}
const OV_MEM={}; /* tür seçimleri: eşleşme ve formül ekranı öteki tabloların seçimini de buradan okur */
function saveLayout(){
  OV_MEM[STATE.key]={...STATE.overrides};
  if(STATE.customized||Object.keys(STATE.overrides).length||Object.keys(STATE.aggOverride).length)
    store(STATE.key,JSON.stringify({specs:STATE.customized?STATE.specs:null,overrides:STATE.overrides,aggs:STATE.aggOverride}));
  else store(STATE.key,null);
}
function restoreLayout(){
  try{
    const s=JSON.parse(store(STATE.key)||'null');
    if(!s) return;
    STATE.overrides=s.overrides||{};STATE.aggOverride=s.aggs||{};
    if(Array.isArray(s.specs)){STATE.specs=s.specs;STATE.customized=true;s.specs.forEach(x=>{if(x.id>specSeq)specSeq=x.id})}
  }catch(e){}
}
function showApp(){$('start').hidden=true;$('app').hidden=false;window.scrollTo(0,0)}
function showStart(){$('start').hidden=false;$('app').hidden=true}

/* ---------- Sol ray ---------- */
const TYPE_LABEL={number:'Sayı',date:'Tarih',category:'Kategori',text:'Serbest metin',id:'Kimlik (grafikte yok)'};
/* Tutar da olabilecek sütun kod okunduysa özetten düşer; bu, ilk ekranda sorulur. Binlik mi ondalık mı kesin değilse o da burada yazar */
function renderKodSor(){
  const box=$('kodSor');if(!box) return;
  const L=STATE.columns.filter(c=>c.kodSor||c.sepSor);box.textContent='';box.hidden=!L.length;
  L.forEach(c=>box.append(el('div',null,el('span',null,el('b',{translate:'no',text:c.name+': '}),c.kodNot),
    ...(c.kodSor?[['number',tt('Sayı yap','Make it a number')],[c.type,tt('Kod kalsın','Keep as a code')]]:[]).map(([t,l])=>el('button',{class:'btn line',type:'button','aria-label':c.name+': '+l,text:l,onclick:()=>setColType(c.name,t)})))));
}
function setColType(name,v){
  if(v===null) delete STATE.overrides[name];else STATE.overrides[name]=v;
  saveLayout();if(!retypeWS(name)) rebuild(true);
}
function renderRail(){
  renderKodSor();
  const r=$('rail');r.textContent='';
  r.append(el('div',null,
    el('div',{class:'file-name',text:STATE.fileName}),
    el('div',{class:'file-meta',text:`${fmtInt(STATE.N)} satır, ${STATE.columns.length} sütun`})
  ));
  if(MODEL.tables.length>1||MODEL.errors.length) r.append(tablesSection());
  if(MODEL.tables.length<=1&&Object.values(MODEL.books||{}).some(b=>b.sheets.filter(s=>s.usable).length>1)) r.append(el('button',{class:'btn line',type:'button',text:'Excel sayfalarını seç',onclick:()=>openPicker('app')}));
  /* Veri kontrolünün kendisi Veriyi düzelt sekmesinde; burada yalnız kısa durum ve oraya götüren düğme */
  const fixes=['fixText','mergeVariants','dropTotals','dropDupes','dropOutliers'].filter(k=>STATE.opts[k]&&checkToggles().some(t=>t[0]===k&&t[2])).length;
  r.append(el('div',{class:'railchk'},el('h2',{text:'Veri kontrolü'}),
    STATE.audit&&STATE.audit.bad.length?el('div',{class:'note',text:tt(`Raporunda ${fmtInt(STATE.audit.bad.length)} toplam tutmuyor.`,`${fmtInt(STATE.audit.bad.length)} totals in your report do not add up.`)}):null,
    el('div',{class:'note',text:STATE.notes.length?tt(`${fmtInt(STATE.notes.length)} bulgu, ${fixes} düzeltme açık.`,`${fmtInt(STATE.notes.length)} findings, ${fixes} fixes on.`):STATE.audit&&STATE.audit.bad.length?'':tt('Sorun bulunmadı.','No issues found.')}),
    el('button',{class:'btn line',type:'button',text:tt('Gör ve düzelt','Review and fix'),onclick:()=>setMode('check')})));
  const cl=el('details',{class:'railcols',open:!!STATE.railColsOpen,ontoggle:e=>{STATE.railColsOpen=e.target.open}},el('summary',null,el('h2',{text:tt(`Program sütunları nasıl okudu (${STATE.columns.length})`,`How the columns were read (${STATE.columns.length})`)})));
  STATE.columns.forEach(c=>{
    const sel=el('select',{'aria-label':c.name+' tipi',onchange:e=>{
      const v=e.target.value;
      if(v===c.autoType&&!STATE.overrides[c.name]) return;
      setColType(c.name,v===c.autoType?null:v);
    }},Object.entries(c.dateOrd?{...TYPE_LABEL,date_dmy:'Tarih: gün.ay.yıl',date_mdy:'Tarih: ay/gün/yıl'}:TYPE_LABEL).map(([k,l])=>el('option',{value:k,text:l})));
    sel.value=STATE.overrides[c.name]&&/^date_/.test(STATE.overrides[c.name])&&c.dateOrd?STATE.overrides[c.name]:c.type;
    const ctl=el('div',{class:'colctl'},sel);
    if(c.type==='number'){
      const a=el('select',{'aria-label':c.name+' hesabı',onchange:e=>{
        STATE.aggOverride[c.name]=e.target.value;saveLayout();rebuild(true);
      }},['sum','mean','median'].map(k=>el('option',{value:k,text:AGG_LABEL[k]})));
      a.value=c.agg;ctl.append(a);
    }
    const pct=STATE.N?Math.round(((STATE.N-c.missing-c.invalid)/STATE.N)*100):0;
    const detail=c.type==='number'?'':c.type==='date'&&c.min!==Infinity?`${fmtDate(c.min)} – ${fmtDate(c.max)}`:`${fmtInt(c.uniq)} farklı değer`;
    cl.append(el('div',{class:'colrow'},
      el('div',{class:'colname',text:c.name}),ctl,
      el('div',{class:'fill',title:tt(`Dolu oran: ${pctS(pct)}`,`Filled: ${pctS(pct)}`)},el('i',null,el('b',{style:`width:${pct}%`})),el('span',{text:tt(`${pctS(pct)} dolu`,`${pctS(pct)} filled`)})),
      detail?el('div',{class:'fill',text:detail}):null,
      c.kodNot?el('div',{class:'caption',text:c.kodNot}):null
    ));
  });
  r.append(cl);
  if(typeof MODE!=='undefined'&&MODE==='check') renderCheck();
}
function checkToggles(){return [
    ['fixText',tt(`Bozuk Türkçe karakterleri onar (${fmtInt(STATE.mojibake)} hücre)`,`Repair broken Turkish characters (${fmtInt(STATE.mojibake)} cells)`),STATE.mojibake>0],
    ['mergeVariants','Farklı yazımları birleştir',STATE.columns.some(c=>c.merged&&c.merged.length)],
    ['dropTotals',`Toplam satırlarını çıkar (${fmtInt(STATE.totals)} satır)`,STATE.totals>0],
    ['dropDupes',`Yinelenen satırları çıkar (${fmtInt(STATE.dupes)} satır)`,STATE.dupes>0],
    ['dropOutliers',tt(`Aykırı satırları hesaba katma (${fmtInt(STATE.outliers)} satır)`,`Leave out outlier rows (${fmtInt(STATE.outliers)} rows)`),STATE.outliers>0]
  ]}
/* Veriyi düzelt > Veri kontrolü: program ne buldu, neyi düzeltti; tek tıkla aç/kapat */
function renderCheck(){
  const box=$('checkPanel');if(!box) return;box.textContent='';
  box.append(el('div',{class:'fxhead'},el('div',null,el('h2',{text:'Veri kontrolü'}),el('p',{class:'finding',text:tt('Program dosyayı açarken şunları buldu. Düzeltmeyi aç ya da kapat; pano ve özet hemen güncellenir. Dosyanın kendisi değişmez.','The program found these while opening the file. Turn a fix on or off; the dashboard and summary update at once. The file itself is not changed.')}))));
  const chk=el('div',{class:'checkbox'});
  checkToggles().forEach(([k,lab,show])=>{ if(!show) return;
    const i=el('input',{type:'checkbox',onchange:e=>{STATE.opts[k]=e.target.checked;rebuild()}});i.checked=STATE.opts[k];
    chk.append(el('label',{class:'toggle'},i,el('span',{text:lab})));
  });
  if(MODEL.tables.some(t=>t.alt)){const i=el('input',{type:'checkbox',onchange:e=>{tidySwitch(e.target.checked);setMode('check')}});i.checked=MODEL.tables.some(t=>t.alt&&t.tidy);
    chk.append(el('label',{class:'toggle'},i,el('span',{text:tt('Yan yana duran dönemleri ya da soruları satıra çevir','Turn side-by-side periods or questions into rows')})))}
  if(STATE.audit){const a=STATE.audit;chk.append(el('div',{class:'note'},el('b',{text:tt('Raporun toplamları: ','Totals in the report: ')}),tt(`${fmtInt(a.ok)} toplam tutuyor, ${fmtInt(a.bad.length)} toplam tutmuyor.`,`${fmtInt(a.ok)} match, ${fmtInt(a.bad.length)} do not.`)));
    a.bad.slice(0,50).forEach(b=>chk.append(el('div',{class:'note'},el('b',{translate:'no',text:b.l+': '}),auditSay(b)+(b.why?' '+b.why:''))))}
  if(!STATE.notes.length&&!STATE.audit) chk.append(el('div',{class:'note',text:'Sorun bulunmadı.'}));
  STATE.notes.forEach(n=>chk.append(el('div',{class:'note'},el('b',{text:n.k+' '}),n.t,n.ex&&n.ex.length?` Örnek: ${n.ex.join(', ')}`:'')));
  box.append(chk);
  box.append(el('h3',{text:tt('Sonraki adım','Next step')}),el('div',{class:'fxactions'},
    el('button',{class:'btn line',type:'button',text:tt('Başka listeyle eşleşmiyor mu? Eşleşme kontrolü','Not matching another list? Match check'),onclick:()=>setMode('match')}),
    el('button',{class:'btn line',type:'button',text:tt('Tekrarları ve farkları bul','Find duplicates and differences'),onclick:()=>setMode('compare')})));
}
function tablesSection(){
  const box=el('div',null,el('h2',{text:'Tablolar'}));
  const groups=groupList();
  if(groups.length>1){
    const sel=el('select',{'aria-label':'Gösterilen pano',onchange:e=>{MODEL.active=e.target.value;activate()}},
      /* Liste dosyadaki sayfa sırasıyla: harf sırası 26'dan sonra "G27"yi G ile H arasına sokuyordu */
      groups.slice().sort((x,y)=>MODEL.tables.findIndex(t=>t.group===x)-MODEL.tables.findIndex(t=>t.group===y)).map(g=>{
        const on=MODEL.tables.filter(t=>t.group===g&&t.on);
        /* Ad kullanıcının tanıdığı addan gelir (sayfa ya da dosya adı), harf yalnız gruplama içindir (25 Aralık 2026: 60 tabloda
           "Pano G45" hangi tablo olduğunu söylemiyordu) */
        const ad=t=>t.sheet||String(tableLabel(t)).replace(/^.* \/ /,'');
        const isim=!on.length?tt('boş','empty'):on.length===1?ad(on[0]):tt(`${on.length} tablo: ${ad(on[0])} – ${ad(on[on.length-1])}`,`${on.length} tables: ${ad(on[0])} – ${ad(on[on.length-1])}`);
        return el('option',{value:g,text:`${isim} · ${g}`,disabled:on.length===0});
      }));
    sel.value=MODEL.active;
    box.append(el('label',{class:'colrow'},'Gösterilen pano',sel));
  }
  const onCount=MODEL.tables.filter(t=>t.on).length;
  const letters=[...groups];
  for(let i=0;;i++){const g=i<26?String.fromCharCode(65+i):'G'+(i+1);if(!letters.includes(g)){letters.push(g);break}}
  MODEL.tables.forEach(t=>{
    const c=el('input',{type:'checkbox','aria-label':tableLabel(t)+' dahil',onchange:e=>{t.on=e.target.checked;activate()}});
    c.checked=t.on;
    if(t.on&&onCount===1) c.disabled=true;
    const g=el('select',{'aria-label':tableLabel(t)+' grubu',onchange:e=>{t.group=e.target.value;MODEL.active=t.group;activate()}},letters.map(x=>el('option',{value:x,text:x})));
    g.value=t.group;
    box.append(el('div',{class:'tablerow'},c,
      el('div',{class:'tn'},el('div',{class:'colname',text:tableLabel(t)}),el('div',{class:'fill',text:`${fmtInt(t.data.length)} satır, ${t.names.length} sütun`})),g));
  });
  box.append(el('div',{class:'note',text:'Aynı harfteki tablolar alt alta birleşir. Harfi değiştirerek grupları elle de birleştirebilirsin.'}));
  if(Object.values(MODEL.books||{}).some(b=>b.sheets.filter(s=>s.usable).length>1)) box.append(el('button',{class:'btn line',type:'button',text:'Excel sayfalarını seç',onclick:()=>openPicker('app')}));
  MODEL.errors.forEach(m=>box.append(el('div',{class:'note',text:m})));
  return box;
}
function rebuild(typesChanged){
  buildDataset();
  if(typesChanged||STATE.customized){
    if(STATE.customized) STATE.specs=STATE.specs.filter(specValid);
    else STATE.specs=autoSpecs();
  }
  for(const k of Object.keys(STATE.filters)){const c=STATE.byName.get(k);if(!c||!isDim(c))delete STATE.filters[k]}
  renderAll();
}

/* ---------- Filtreler ---------- */
function closeOthers(cur){document.querySelectorAll('details.f[open]').forEach(d=>{if(d!==cur&&!(cur&&(d.contains(cur)||cur.contains(d))))d.open=false})}
document.addEventListener('click',e=>{if(!e.target.closest('details.f'))closeOthers(null)});
document.addEventListener('keydown',e=>{if(e.key==='Escape')closeOthers(null)});
let openFilter=null;
function renderFilters(){
  const box=$('filters');
  box.textContent='';
  const dc=dateColumn();
  if(dc&&dc.uniq>1) box.append(dateFilter(dc));
  const {dims}=rankColumns();
  const shown=dims.filter(d=>d.uniq<=200).slice(0,4).map(d=>d.name);
  STATE.columns.filter(c=>c.source&&c.uniq>1).forEach(c=>shown.push(c.name));
  Object.keys(STATE.filters).forEach(n=>{if(STATE.filters[n].size&&!shown.includes(n))shown.push(n)});
  shown.forEach(n=>box.append(dimFilter(STATE.byName.get(n))));
  const any=Object.values(STATE.filters).some(s=>s.size)||STATE.datePreset!=='all';
  if(any) box.append(el('button',{class:'btn',type:'button',text:'Filtreleri temizle',onclick:()=>{STATE.filters={};if(STATE.cur)STATE.filters[STATE.cur.name]=new Set([STATE.cur.vals[0]]);STATE.dateFrom=STATE.dateTo=null;STATE.datePreset='all';openFilter=null;renderAll()}}));
}
function dateFilter(dc){
  const presets=[['all','Tüm tarihler'],['30','Son 30 gün'],['90','Son 90 gün'],['365','Son 12 ay'],['ytd','Son yılın başından beri']];
  const cur=presets.find(p=>p[0]===STATE.datePreset);
  const label=cur?cur[1]:`${STATE.dateFrom?fmtDate(STATE.dateFrom):'…'} – ${STATE.dateTo?fmtDate(STATE.dateTo):'…'}`;
  const pop=el('div',{class:'pop'});
  presets.forEach(([k,l])=>pop.append(el('button',{type:'button',class:'preset'+(STATE.datePreset===k?' sel':''),text:l,onclick:()=>{
    STATE.datePreset=k;
    if(k==='all'){STATE.dateFrom=STATE.dateTo=null}
    else if(k==='ytd'){STATE.dateTo=dc.max;STATE.dateFrom=Date.UTC(new Date(dc.max).getUTCFullYear(),0,1)}
    else{STATE.dateTo=dc.max;STATE.dateFrom=dc.max-(+k-1)*DAY}
    openFilter=null;renderAll();
  }})));
  const from=el('input',{type:'date',min:isoDate(dc.min),max:isoDate(dc.max),'aria-label':'Başlangıç tarihi'});
  const to=el('input',{type:'date',min:isoDate(dc.min),max:isoDate(dc.max),'aria-label':'Bitiş tarihi'});
  if(STATE.dateFrom!==null) from.value=isoDate(STATE.dateFrom);
  if(STATE.dateTo!==null) to.value=isoDate(STATE.dateTo);
  const apply=()=>{STATE.dateFrom=from.value?Date.parse(from.value+'T00:00:00Z'):null;STATE.dateTo=to.value?Date.parse(to.value+'T00:00:00Z'):null;STATE.datePreset=(STATE.dateFrom===null&&STATE.dateTo===null)?'all':'custom';openFilter='__date';renderAll()};
  from.addEventListener('change',apply);to.addEventListener('change',apply);
  pop.append(el('div',{class:'datepair'},el('span',{text:`Özel aralık. Veri ${fmtDate(dc.min)} ile ${fmtDate(dc.max)} arasında.`}),from,to));
  const d=el('details',{class:'f'+(STATE.datePreset!=='all'?' on':'')},el('summary',{text:label}),pop);
  wireDetails(d,'__date');
  return d;
}
function wireDetails(d,id){
  if(openFilter===id) d.open=true;
  d.addEventListener('toggle',()=>{if(d.open){closeOthers(d);openFilter=id}else if(openFilter===id)openFilter=null});
}
function dimFilter(col){
  const set=STATE.filters[col.name]||new Set();
  const label=set.size===0?`${col.name}: Tümü`:set.size===1?`${col.name}: ${[...set][0]}`:`${col.name}: ${set.size} seçili`;
  const pop=el('div',{class:'pop'});
  const entries=[...(col.counts?col.counts.entries():[])].sort((a,b)=>col.sortOrder?col.sortOrder(a[0])-col.sortOrder(b[0]):b[1]-a[1]);
  const list=el('div');
  const draw=q=>{
    list.textContent='';
    entries.filter(([k])=>!q||fold(k).includes(fold(q))).slice(0,200).forEach(([k,n])=>{
      const i=el('input',{type:'checkbox',onchange:e=>{
        const s=STATE.filters[col.name]||(STATE.filters[col.name]=new Set());
        e.target.checked?s.add(k):s.delete(k);
        if(!s.size)delete STATE.filters[col.name];
        openFilter=col.name;renderAll();
      }});
      i.checked=set.has(k);
      list.append(el('label',null,i,el('span',{text:`${k} (${fmtInt(n)})`})));
    });
  };
  if(entries.length>8) pop.append(el('input',{type:'search',placeholder:'Değer ara','aria-label':col.name+' içinde ara',oninput:e=>draw(e.target.value)}));
  draw('');pop.append(list);
  const d=el('details',{class:'f'+(set.size?' on':'')},el('summary',{text:label}),pop);
  wireDetails(d,col.name);
  return d;
}

/* ---------- KPI ---------- */
function spark(values){
  const pts=values.filter(v=>v!==null);
  if(pts.length<2) return null;
  const mn=enKucuk(pts),mx=enBuyuk(pts),W=200,H=26,rng=mx-mn||1;
  const xy=values.map((v,i)=>v===null?null:[i/(values.length-1)*(W-6)+1,H-3-(v-mn)/rng*(H-6)]).filter(Boolean);
  const NS='http://www.w3.org/2000/svg';
  const svg=document.createElementNS(NS,'svg');svg.setAttribute('viewBox',`0 0 ${W} ${H}`);svg.setAttribute('preserveAspectRatio','none');svg.setAttribute('aria-hidden','true');
  const p=document.createElementNS(NS,'polyline');p.setAttribute('points',xy.map(a=>a.join(',')).join(' '));p.setAttribute('fill','none');p.setAttribute('stroke',pal().gray);p.setAttribute('stroke-width','1.5');p.setAttribute('vector-effect','non-scaling-stroke');
  svg.append(p);
  const last=xy[xy.length-1];
  return el('div',{class:'spark'},svg,el('i',{style:`left:${last[0]/W*100}%;top:${last[1]+6}px;background:${pal().cat[0]}`}));
}
function renderKpis(mask){
  const box=$('kpis');box.textContent='';
  const {measures:M,date:T}=rankColumns();
  const hasT=T&&T.uniq>1;
  const cnt=mask.reduce((a,b)=>a+b,0);
  const tiles=[];
  const kpiCols=STATE.ix&&STATE.ix.kpis?STATE.ix.kpis.map(n=>STATE.byName.get(n)).filter(c=>c&&c.type==='number'):M.slice(0,3);
  kpiCols.forEach(c=>{
    const val=overall(mask,c,c.agg);
    const t={l:`${AGG_LABEL[c.agg]} ${c.name}`,v:fmtCompact(val,c),d:null,sp:null};
    if(hasT&&cnt){
      const ts=timeSeries(mask,T,c,c.agg,'auto');
      if(ts){
        const vals=seriesValues(ts,ts.groups,c.agg);
        t.sp=spark(vals.slice(-24));
        const cmp=lastComparison(ts,vals);
        /* Büyük sayı son tam dönemin değeri; tüm dönem toplamı altta küçük. Değişim oku büyük sayıyla aynı döneme ait olsun */
        if(cmp&&cmp.cur!==null&&cmp.cur!==undefined){
          t.l=`${c.name} · ${cmp.label}`;t.v=fmtCompact(cmp.cur,c);
          t.all=tt(`Tüm dönem ${({sum:'toplamı',mean:'ortalaması',median:'medyanı',max:'en yükseği',min:'en düşüğü',count:'kayıt sayısı'})[c.agg]||'değeri'}: ${fmtCompact(val,c)}`,`All periods (${String(AGG_LABEL[c.agg]).toLowerCase()}): ${fmtCompact(val,c)}`);
        }
        if(cmp&&cmp.pct!==null){
          const up=cmp.pct>=0;
          /* Özet kartı ve Excel kartıyla aynı yazım: ok, işaretli tek ondalık, kıyas */
          t.d=tt(`${up?'▲':'▼'} ${ozSignPct(cmp.pct/100)} ${GRAIN_PREV[cmp.grain]} göre`,`${up?'▲':'▼'} ${ozSignPct(cmp.pct/100)} vs ${GRAIN_PREV[cmp.grain]}`);
          /* Özet geçen yılla, pano önceki ayla kıyaslar; aynı sayı iki yerde farklı görünmesin diye ikisi birden yazılır */
          const i1=ts.periods.length-1-(cmp.partial?1:0),py=ts.grain==='month'||ts.grain==='quarter'?(d=>Date.UTC(d.getUTCFullYear()-1,d.getUTCMonth(),1))(new Date(ts.periods[i1])):null,i0=py===null?-1:ts.periods.indexOf(py);
          if(i0>=0&&vals[i0]) t.yoy=tt(`${cmp.cur>=vals[i0]?'▲':'▼'} ${ozSignPct(cmp.cur/vals[i0]-1)} geçen yılın aynı dönemine göre`,`${cmp.cur>=vals[i0]?'▲':'▼'} ${ozSignPct(cmp.cur/vals[i0]-1)} vs the same period last year`);
          if(cmp.partial&&!tiles.length) t.d+=tt(` (${cmp.partialLabel} eksik, kıyasa girmedi)`,` (${cmp.partialLabel} incomplete, left out of the comparison)`);
        }
      }
    }
    tiles.push(t);
  });
  if(!STATE.ix||!STATE.ix.kpis||STATE.ix.kpis.includes('Kayıt sayısı')) tiles.push({l:'Kayıt sayısı',v:fmtInt(cnt),d:cnt<STATE.N?tt(`${fmtInt(STATE.N)} satırın ${pctS(nf2.format(cnt/STATE.N*100))} kadarı`,`${nf2.format(cnt/STATE.N*100)}% of ${fmtInt(STATE.N)} rows`):null});
  tiles.forEach((t,i)=>box.append(el('div',{class:'kpi'+(i===0?' hero':'')},
    el('div',{class:'l',text:t.l}),el('div',{class:'v',text:t.v}),
    t.d?el('div',{class:'d',text:t.d}):null,t.yoy?el('div',{class:'d',text:t.yoy}):null,t.all?el('div',{class:'d all',text:t.all}):null,t.sp)));
}

/* ---------- Grafik altyapısı ---------- */
const charts=new Map();
function destroyCharts(){charts.forEach(c=>c.destroy());charts.clear()}
const crosshair={id:'crosshair',afterDatasetsDraw(ch){
  const a=ch.tooltip&&ch.tooltip.getActiveElements&&ch.tooltip.getActiveElements();
  if(!a||!a.length||ch.config.type!=='line') return;
  const x=a[0].element.x,{top,bottom}=ch.chartArea,g=ch.ctx;
  g.save();g.strokeStyle=pal().axis;g.lineWidth=1;g.beginPath();g.moveTo(x,top);g.lineTo(x,bottom);g.stroke();g.restore();
}};
const barLabels={id:'barLabels',afterDatasetsDraw(ch,_,o){
  if(!o||!o.format) return;
  const g=ch.ctx,horizontal=ch.options.indexAxis==='y';
  g.save();g.font=`12.5px ${getComputedStyle(document.body).fontFamily}`;g.fillStyle=pal().ink2;
  ch.getDatasetMeta(0).data.forEach((b,i)=>{
    const v=ch.data.datasets[0].data[i];if(v===null||v===undefined)return;
    const txt=o.format(v);
    if(horizontal){g.textAlign=v<0?'right':'left';g.textBaseline='middle';g.fillText(txt,b.x+(v<0?-6:6),b.y)}
    else{g.textAlign='center';g.textBaseline='bottom';g.fillText(txt,b.x,b.y-4)}
  });
  g.restore();
}};
const endLabel={id:'endLabel',afterDatasetsDraw(ch,_,o){
  if(!o||!o.format) return;
  const d=ch.data.datasets[0].data;let i=d.length-1;
  while(i>=0&&(d[i]===null||d[i]===undefined))i--;
  if(i<0) return;
  const p=ch.getDatasetMeta(0).data[i],g=ch.ctx;
  g.save();g.font=`600 12.5px ${getComputedStyle(document.body).fontFamily}`;g.fillStyle=pal().ink;g.textAlign='left';g.textBaseline='middle';
  g.fillText(o.format(d[i]),p.x+8,p.y);g.restore();
}};
Chart.register(crosshair,barLabels,endLabel);
function baseOptions(){
  const P=pal();
  return {responsive:true,maintainAspectRatio:false,animation:false,devicePixelRatio:Math.max(2,window.devicePixelRatio||1),
    font:{family:getComputedStyle(document.body).fontFamily},
    plugins:{legend:{display:false},
      tooltip:{backgroundColor:theme==='dark'?'#f0efec':'#16202c',titleColor:theme==='dark'?'#16202c':'#fff',bodyColor:theme==='dark'?'#16202c':'#fff',
        titleFont:{weight:'500',size:12.5},bodyFont:{weight:'600',size:13},padding:9,cornerRadius:6,boxWidth:12,boxHeight:2,displayColors:true}},
    scales:{}};
}
function axis(extra){
  const P=pal();
  return Object.assign({grid:{color:P.grid,lineWidth:1,drawTicks:false},border:{color:P.axis},ticks:{color:P.muted,font:{size:12},padding:6}},extra||{});
}
function noGrid(a){a.grid={display:false,drawTicks:false};return a}
function setChartFont(){Chart.defaults.font.family=getComputedStyle(document.body).fontFamily;Chart.defaults.font.size=12.5}

/* ---------- Ayrıntılı araç ipucu ---------- */
const tipEl=()=>$('chartTip');
function richTooltip(modelFn){
  return {enabled:false,external:({chart,tooltip})=>{
    const box=tipEl();
    if(!tooltip||tooltip.opacity===0||!tooltip.dataPoints||!tooltip.dataPoints.length){box.hidden=true;return}
    let m;
    try{m=modelFn(tooltip)}catch(e){console.error(e);box.hidden=true;return}
    if(!m){box.hidden=true;return}
    box.textContent='';
    fillTip(box,m);
    box.hidden=false;
    const r=chart.canvas.getBoundingClientRect();
    const w=box.offsetWidth,h=box.offsetHeight;
    let x=r.left+tooltip.caretX+14,y=r.top+tooltip.caretY-h/2;
    if(x+w>innerWidth-8) x=r.left+tooltip.caretX-w-14;
    if(x<8) x=8;
    y=Math.max(8,Math.min(y,innerHeight-h-8));
    box.style.left=x+'px';box.style.top=y+'px';
  }};
}
function fillTip(box,m){
    box.append(el('div',{class:'tt',text:m.title}));
    if(m.main) box.append(el('div',{class:'tm'},el('b',{text:m.main}),m.mainLabel?el('span',{text:' '+m.mainLabel}):null));
    (m.rows||[]).forEach(([k,v,key])=>box.append(el('div',{class:'tr'},key?el('i',{style:`background:${key}`}):null,el('span',{text:k}),el('b',{text:v}))));
    if(m.section&&m.section.items.length){
      box.append(el('div',{class:'ts',text:m.section.title}));
      const mx=Math.max(enBuyuk(m.section.items.map(x=>Math.abs(x.v||0))),1);
      m.section.items.forEach(x=>box.append(el('div',{class:'tb'},el('span',{text:x.k}),el('i',{style:`width:${Math.max(2,Math.abs(x.v||0)/mx*100)}%`}),el('b',{text:x.t}))));
    }
    if(m.hint) box.append(el('div',{class:'th',text:m.hint}));
}
const total0=(all,agg)=>(agg==='sum'||agg==='count')&&all.every(a=>(a.v||0)>=0)?all.reduce((a,b)=>a+(b.v||0),0):null;
const tipMeasures=(s,m)=>{
  if(s.tip&&s.tip.length) return s.tip.map(n=>STATE.byName.get(n)).filter(Boolean);
  return rankColumns().measures.filter(c=>c!==m).slice(0,2);
};
function maskFor(mask,col,key){
  const out=new Uint8Array(STATE.N),v=col.values;
  for(let i=0;i<STATE.N;i++) if(mask[i]&&v[i]===key) out[i]=1;
  return out;
}
const TIPCACHE=new Map();
function otherDim(s,exclude){
  return rankColumns().dims.find(d=>!exclude.includes(d.name)&&d.uniq>=2&&d.uniq<=50);
}
function breakdown(sub,dim,m,agg){
  const ents=[...groupBy(sub,dim.values,m,agg).entries()].map(([k,a])=>({k,v:finish(a,agg)})).sort((x,y)=>(y.v??0)-(x.v??0)).slice(0,3);
  return {title:`${dim.name} kırılımı`,items:ents.map(e=>({k:e.k,v:e.v,t:fmtCompact(e.v,m)}))};
}
function barTipModel(s,col,m,agg,mask,labels,data,total,ctx){
  const i=ctx.dataPoints[0].dataIndex,k=labels[i],v=data[i];
  const rows=[];
  if(total&&v!==null) rows.push(['Toplam içindeki pay',`${pctS(nf2.format(v/total*100))}`]);
  const ranked=data.map((x,j)=>[x,j]).filter(a=>a[0]!==null&&labels[a[1]]!=='Diğer').sort((a,b)=>b[0]-a[0]);
  const rk=ranked.findIndex(a=>a[1]===i);
  if(rk>=0) rows.push(['Sıra',`${rk+1} / ${ranked.length}`]);
  if(k==='Diğer') return {title:k,main:fmtVal(v,m),mainLabel:cap(measureName(s)),rows};
  const ck=`b${s.id}|${k}|${JSON.stringify(s.tip||[])}|${TIPSTAMP}`;
  let extra=TIPCACHE.get(ck);
  if(!extra){
    const sub=maskFor(mask,col,k);
    const ex=tipMeasures(s,m).map(c=>[`${AGG_LABEL[c.agg]} ${c.name}`,fmtVal(overall(sub,c,c.agg),c)]);
    ex.push(['Kayıt',fmtInt(sub.reduce((a,b)=>a+b,0))]);
    const dim=otherDim(s,[s.x]);
    extra={ex,section:dim?breakdown(sub,dim,m,agg):null};
    TIPCACHE.set(ck,extra);
  }
  return {title:k,main:fmtVal(v,m),mainLabel:cap(measureName(s)),rows:[...rows,...extra.ex],section:extra.section,hint:ixOf(s).drill?'Tıkla: filtrele veya detaya git':'Filtrelemek için tıkla'};
}
function lineTipModel(s,ts,labels,datasets,m,mask,ctx){
  const i=ctx.dataPoints[0].dataIndex;
  if(datasets.length>1){
    const rows=datasets.map(d=>[d.label,d.data[i],d.borderColor]).filter(r=>r[1]!==null).sort((a,b)=>b[1]-a[1]).map(r=>[r[0],fmtVal(r[1],m),r[2]]);
    return {title:labels[i],rows};
  }
  const vals=datasets[0].data,v=vals[i],rows=[];
  if(i>0&&vals[i-1]!==null&&vals[i-1]!==0&&v!==null){
    const pc=(v-vals[i-1])/Math.abs(vals[i-1])*100;
    rows.push([`Değişim, ${GRAIN_PREV[ts.grain]} göre`,`${pc>=0?'+':'-'}${pctS(nf2.format(Math.abs(pc)))}`]);
  }
  const ck=`l${s.id}|${ts.periods[i]}|${JSON.stringify(s.tip||[])}|${TIPSTAMP}`;
  let extra=TIPCACHE.get(ck);
  if(!extra){
    const sub=maskFor(mask,{values:ts.keys},ts.periods[i]);
    const ex=tipMeasures(s,m).map(c=>[`${AGG_LABEL[c.agg]} ${c.name}`,fmtVal(overall(sub,c,c.agg),c)]);
    ex.push(['Kayıt',fmtInt(sub.reduce((a,b)=>a+b,0))]);
    const dim=otherDim(s,[]);
    extra={ex,section:dim?breakdown(sub,dim,m,m?s.agg:'count'):null};
    TIPCACHE.set(ck,extra);
  }
  return {title:labels[i],main:fmtVal(v,m),mainLabel:datasets[0].label,rows:[...rows,...extra.ex],section:extra.section,hint:ixOf(s).drill?'Detay için tıkla':null};
}
let TIPSTAMP=0;

/* ---------- Grafik listesi ve yer imleri ---------- */
let LAST_HIDDEN=null;
function renderPanoTools(mask){
  TIPSTAMP++;TIPCACHE.clear();
  if(tipEl()) tipEl().hidden=true;
  const box=$('panoTools');if(!box) return;
  const wasOpen=box.dataset.open||'';
  box.textContent='';
  const shown=STATE.specs.filter(s=>!s.hidden).length;
  /* Grafikler */
  const list=el('div',{class:'pop'},STATE.specs.map(s=>{
    let t=s.x;
    try{t=buildChart(s,mask,'t'+s.id).title}catch(e){}
    const i=el('input',{type:'checkbox',onchange:e=>{s.hidden=!e.target.checked;markCustom();box.dataset.open='charts';renderAll()}});i.checked=!s.hidden;
    return el('label',null,i,el('span',{text:t}));
  }));
  const d1=el('details',{class:'f',open:wasOpen==='charts'},el('summary',{text:`Grafikler (${shown}/${STATE.specs.length})`}),list);
  d1.addEventListener('toggle',()=>{box.dataset.open=d1.open?'charts':(box.dataset.open==='charts'?'menu':box.dataset.open)});
  /* Grafik seçimi, hazır düzenler, yer imleri ve etkileşimler tek "Pano ayarları" menüsünde */
  const menu=el('div',{class:'pop panoset-pop'});
  const set=el('details',{class:'f panoset',open:!!wasOpen},el('summary',{text:tt('Pano ayarları','Dashboard settings')}),menu);
  set.addEventListener('toggle',()=>{if(!set.open)box.dataset.open='';else{if(!box.dataset.open)box.dataset.open='menu';closeOthers(set)}});
  box.append(set);
  menu.append(d1);
  /* Hazır düzenler ve raporlar: ayrı sekme yerine Pano'nun içinden açılır */
  menu.append(el('button',{class:'btn line',type:'button',id:'openRep',text:tt('Hazır düzenler','Ready layouts'),onclick:()=>setMode('rep')}));
  /* Yer imleri */
  const marks=bmList();
  const pop=el('div',{class:'pop bm'});
  const nm=el('input',{type:'text',placeholder:'Yer imi adı','aria-label':'Yer imi adı'});
  const addBtn=el('button',{class:'btn line',type:'button',text:'Ekle',onclick:()=>{
    const name=nm.value.trim()||`Yer imi ${marks.length+1}`;
    const next=marks.filter(x=>x.name!==name);next.push(captureBookmark(name));bmSave(next);box.dataset.open='bm';renderPanoTools(computeMask(null));
  }});
  pop.append(el('div',{class:'row'},nm,addBtn));
  if(!marks.length) pop.append(el('p',{class:'finding',text:'Filtreleri ve grafikleri ayarla, sonra bu görünümü adlandırıp kaydet.'}));
  marks.forEach((b,i)=>{
    pop.append(el('div',{class:'bmrow'+(BM_ACTIVE===b.name?' sel':'')},
      el('button',{class:'preset',type:'button',text:b.name,onclick:()=>{applyBookmark(b);box.dataset.open='bm'}}),
      el('button',{class:'btn',type:'button',text:'Güncelle','aria-label':`${b.name} güncelle`,onclick:()=>{const n=bmList();n[i]=captureBookmark(b.name);bmSave(n);BM_ACTIVE=b.name;box.dataset.open='bm';renderPanoTools(computeMask(null))}}),
      el('button',{class:'btn',type:'button',text:'Sil','aria-label':`${b.name} sil`,onclick:()=>{bmSave(bmList().filter(x=>x.name!==b.name));if(BM_ACTIVE===b.name)BM_ACTIVE=null;box.dataset.open='bm';renderPanoTools(computeMask(null))}})));
  });
  const d2=el('details',{class:'f',open:wasOpen==='bm'},el('summary',{text:marks.length?`Yer imleri (${marks.length})`:'Yer imleri'}),pop);
  d2.addEventListener('toggle',()=>{box.dataset.open=d2.open?'bm':(box.dataset.open==='bm'?'menu':box.dataset.open)});
  menu.append(d2);
  menu.append(el('button',{class:'btn line',type:'button','aria-expanded':String(!!STATE.ix.show),text:'Etkileşimler',onclick:()=>{STATE.ix.show=!STATE.ix.show;renderAll()}}));
  if(marks.length>1){
    const step=dir=>{const k=marks.findIndex(x=>x.name===BM_ACTIVE);applyBookmark(marks[(k+dir+marks.length)%marks.length])};
    box.append(el('button',{class:'btn',type:'button',text:'Önceki görünüm',onclick:()=>step(-1)}),el('button',{class:'btn',type:'button',text:'Sonraki görünüm',onclick:()=>step(1)}));
  }
  if(BM_ACTIVE) box.append(el('span',{class:'finding',text:`Görünüm: ${BM_ACTIVE}`}));
  if(LAST_HIDDEN&&LAST_HIDDEN.hidden&&STATE.specs.includes(LAST_HIDDEN)){
    box.append(el('button',{class:'btn line',type:'button',text:'Kaldırılan grafiği geri getir',onclick:()=>{LAST_HIDDEN.hidden=false;LAST_HIDDEN=null;markCustom();renderAll()}}));
  }
}
let BM_ACTIVE=null;
const bmKey=()=>STATE.key+':yerimi';
function bmList(){try{const v=JSON.parse(store(bmKey())||'[]');return Array.isArray(v)?v:[]}catch(e){return []}}
function bmSave(a){store(bmKey(),JSON.stringify(a))}
function captureBookmark(name){
  BM_ACTIVE=name;
  const sc=STATE.ix.bmScope,b={name};
  if(sc.filters!==false){
    const filters={};
    Object.entries(STATE.filters).forEach(([k,s])=>{if(s.size)filters[k]=[...s]});
    Object.assign(b,{filters,dateFrom:STATE.dateFrom,dateTo:STATE.dateTo,datePreset:STATE.datePreset});
  }
  if(sc.charts!==false) b.specs=JSON.parse(JSON.stringify(STATE.specs));
  if(sc.slicers!==false) b.slicers=[...STATE.ix.slicers];
  return b;
}
function applyBookmark(b){
  if(b.filters){
    STATE.filters={};
    Object.entries(b.filters).forEach(([k,arr])=>{
      const c=STATE.byName.get(k);
      if(c&&Array.isArray(arr)&&arr.length) STATE.filters[k]=new Set(arr);
    });
    STATE.dateFrom=b.dateFrom===undefined?null:b.dateFrom;
    STATE.dateTo=b.dateTo===undefined?null:b.dateTo;
    STATE.datePreset=b.datePreset||'all';
  }
  if(Array.isArray(b.slicers)){STATE.ix.slicers=b.slicers.filter(n=>STATE.byName.get(n));ixSave()}
  if(Array.isArray(b.specs)){
    let ok=b.specs.filter(specValid);
    /* Yer imine dahil olmayan grafikler olduğu gibi kalır */
    const pinned=new Map(STATE.specs.filter(x=>!ixOf(x).bm).map(x=>[x.id,x]));
    ok=ok.map(x=>pinned.get(x.id)||x);
    pinned.forEach((x,id)=>{if(!ok.some(y=>y.id===id))ok.push(x)});
    if(ok.length){
      STATE.specs=ok;
      ok.forEach(x=>{if(x.id>specSeq)specSeq=x.id});
      STATE.customized=true;saveLayout();
    }
  }
  BM_ACTIVE=b.name;
  renderAll();
}

/* ---------- Grafik başlığı ve hesap ---------- */
const measureOf=s=>s.y?STATE.byName.get(s.y):null;
const measureName=s=>s.y&&s.agg!=='count'?`${AGG_LABEL[s.agg].toLocaleLowerCase('tr')} ${s.y}`:tt('kayıt sayısı','record count');
/* İngilizcede ve sütun adıyla başlayan metinde Türkçe büyük harf kullanılmaz (income → İncome oluyordu) */
const cap=s=>{const u=LANG==='en'||(s[0]==='i'&&STATE.columns&&STATE.columns.some(c=>c.name[0]==='i'&&s.startsWith(c.name)&&!/[çğıöşü]/i.test(c.name)));return s.charAt(0).toLocaleUpperCase(u?'en':'tr')+s.slice(1)};
function foldTop(entries,top,measure,agg,orderedCol){
  /* entries: [key, acc]. Kalanı Diğer'de toplar */
  const scored=entries.map(([k,a])=>({k,a,v:finish(a,agg)}));
  if(orderedCol&&orderedCol.ordered){
    const sf=orderedCol.sortOrder||(x=>parseFloat(x));
    scored.sort((x,y)=>sf(x.k)-sf(y.k));
    return {head:scored,rest:null,all:scored};
  }
  scored.sort((x,y)=>(y.v??-Infinity)-(x.v??-Infinity));
  if(scored.length<=top) return {head:scored,rest:null,all:scored};
  const head=scored.slice(0,top),tail=scored.slice(top);
  const acc=newAcc();
  tail.forEach(({a})=>{acc.n+=a.n;acc.rows+=a.rows;acc.sum+=a.sum;acc.min=Math.min(acc.min,a.min);acc.max=Math.max(acc.max,a.max);if(a.list)hepsiniEkle(acc.list||(acc.list=[]),a.list)});
  return {head,rest:{k:'Diğer',v:finish(acc,agg),count:tail.length},all:scored};
}
function legendRow(items,dot){
  return el('div',{class:'legend'},items.map(([name,color])=>el('span',null,el('i',{class:dot?'dot':'',style:`background:${color}`}),name)));
}
function hasSelection(col){return STATE.filters[col]&&STATE.filters[col].size>0}

/* Her grafik: {title, finding, table:{head,rows,numCols}, node, draw} */
function buildChart(s,mask,plotId){
  const b=({line:buildLine,bar:buildBar,share:buildShare,heat:buildHeat,scatter:buildScatter,hist:buildHist,map:buildMap,k2:buildK2})[s.type](s,applyWhere(s,mask),plotId);
  if(s.where&&b.title) b.title+=` (${whereLabel(s.where)})`;
  return b;
}
function plotBox(id,h){
  const c=el('canvas',{id,role:'img'});
  return {node:el('div',{class:'plot',style:`height:${h}px`},c),canvas:c};
}
function buildLine(s,mask,id){
  const dc=STATE.byName.get(s.x),m=measureOf(s),agg=m?s.agg:'count';
  const ts=timeSeries(mask,dc,m,agg,s.grain);
  const baseTitle=`${GRAIN_LABEL[ts?ts.grain:'month']} ${measureName(s)}`;
  if(!ts) return {title:cap(baseTitle),empty:true};
  const labels=ts.periods.map(p=>periodLabel(p,ts.grain));
  const P=pal();
  const fmtA=v=>fmtCompact(v,m);
  let datasets,title=cap(baseTitle),finding,legend=null,table;
  if(s.split){
    const sc=STATE.byName.get(s.split);
    const ranked=[...groupBy(mask,sc.values,m,agg).entries()];
    const {head,rest}=foldTop(ranked,5,m,agg,null);
    const keep=new Set(head.map(h=>h.k));
    const bySeries=new Map(head.map(h=>[h.k,new Map()]));
    if(rest) bySeries.set('Diğer',new Map());
    const mv=m?m.values:null,sv=sc.values,pv=ts.keys;
    for(let i=0;i<STATE.N;i++){
      if(!mask[i]||pv[i]===null||sv[i]===null) continue;
      const key=keep.has(sv[i])?sv[i]:'Diğer';
      const mp=bySeries.get(key);
      let a=mp.get(pv[i]);if(!a){a=newAcc();mp.set(pv[i],a)}
      addAcc(a,mv?mv[i]:null,agg);
    }
    datasets=[...bySeries.entries()].map(([k,mp])=>{
      const c=k==='Diğer'?P.gray:colorOf(s.split,k);
      return {label:k,data:seriesValues(ts,mp,agg),borderColor:c,backgroundColor:c,borderWidth:2,pointRadius:0,pointHoverRadius:4,tension:0,spanGaps:false};
    });
    title=cap(`${baseTitle}, ${s.split} bazında`);
    legend=legendRow(datasets.map(d=>[d.label,d.borderColor]));
    finding=head.length?tt(`En yüksek: ${head[0].k} (${fmtVal(head[0].v,m)})${rest?`. ${rest.count} değer Diğer içinde.`:''}`,`Highest: ${head[0].k} (${fmtVal(head[0].v,m)})${rest?`. ${rest.count} values are in Other.`:''}`):'';
    table={head:[cap(GRAIN_LABEL[ts.grain]+' dönem'),...datasets.map(d=>d.label)],rows:labels.map((l,i)=>[l,...datasets.map(d=>fmtVal(d.data[i],m))]),num:datasets.map((_,i)=>i+1)};
  }else{
    const c=P.cat[0];
    const vals=seriesValues(ts,ts.groups,agg);
    datasets=[{label:cap(measureName(s)),data:vals,borderColor:c,backgroundColor:c+'1a',fill:'origin',borderWidth:2,tension:0,spanGaps:false,
      pointRadius:ctx=>{const d=ctx.dataset.data;let last=d.length-1;while(last>=0&&d[last]===null)last--;return ctx.dataIndex===last||d.length===1?4:0},
      pointBackgroundColor:c,pointBorderColor:P.surface,pointBorderWidth:2,pointHoverRadius:5}];
    const cmp=lastComparison(ts,vals);
    const nums=vals.map((v,i)=>[v,i]).filter(a=>a[0]!==null);
    const best=nums.reduce((a,b)=>b[0]>a[0]?b:a,nums[0]||[null,0]);
    const parts=[];
    if(cmp&&cmp.pct!==null) parts.push(tt(`${cmp.label}: ${GRAIN_PREV[cmp.grain]} göre ${ozSignPct(cmp.pct/100)}`,`${cmp.label}: vs ${GRAIN_PREV[cmp.grain]} ${ozSignPct(cmp.pct/100)}`));
    if(best[0]!==null) parts.push(tt(`en yüksek ${labels[best[1]]} (${fmtVal(best[0],m)})`,`highest ${labels[best[1]]} (${fmtVal(best[0],m)})`));
    if(cmp&&cmp.partial) parts.push(tt(`${cmp.partialLabel} eksik görünüyor`,`${cmp.partialLabel} looks incomplete`));
    finding=cap(parts.join(', '))+(parts.length?'.':'');
    table={head:['Dönem',cap(measureName(s))],rows:labels.map((l,i)=>[l,fmtVal(vals[i],m)]),num:[1]};
  }
  const partial=isPartial(ts),lastIdx=ts.periods.length-1;
  if(partial) datasets.forEach(d=>{d.segment={borderDash:c=>c.p1DataIndex===lastIdx?[4,4]:undefined}});
  const caption=partial?tt(`${s.asColumn?'':'Kesik çizgi: '}${labels[lastIdx]} henüz tamamlanmamış, veri ${fmtDate(ts.range.max)} tarihinde bitiyor.`,`${s.asColumn?'':'Dashed line: '}${labels[lastIdx]} is not complete yet; data ends on ${fmtDate(ts.range.max)}.`):null;
  const box=plotBox(id,s.wide?280:240);
  const opt=baseOptions();
  opt.interaction={mode:'index',intersect:false};
  opt.layout={padding:{right:s.split?4:72,top:6}};
  opt.scales={x:noGrid(axis({ticks:{color:P.muted,font:{size:12},maxRotation:0,autoSkip:true,autoSkipPadding:18,padding:6}})),y:axis({beginAtZero:agg==='sum'||agg==='count',ticks:{color:P.muted,font:{size:12},padding:6,maxTicksLimit:6,callback:fmtA}})};
  opt.plugins.tooltip=chartTip(s,ctx=>lineTipModel(s,ts,labels,datasets,m,mask,ctx));
  if(s.id!==undefined&&ixOf(s).drill){
    opt.onClick=(e,els)=>{
      if(!els.length) return;
      const i=els[0].index,per=ts.periods[i],pv=ts.keys;
      drillRows(s,labels[i],r=>pv[r]===per,mask);
    };
    opt.onHover=(e,els)=>{e.native.target.style.cursor=els.length?'pointer':'default'};
  }
  if(!s.split) opt.plugins.endLabel={format:fmtA};
  const xl={kind:s.asColumn?'column':'line',labels,catName:'Dönem',fmt:excelFmtFor(m),series:datasets.map(d=>({name:d.label,values:d.data}))};
  if(s.asColumn){
    datasets.forEach(d=>{const c=d.borderColor;d.backgroundColor=c;d.hoverBackgroundColor=c;d.borderWidth=0;d.fill=false;d.maxBarThickness=46;d.borderRadius={topLeft:4,topRight:4};d.borderSkipped=false;delete d.segment;delete d.pointRadius});
    opt.layout={padding:{top:20}};
    delete opt.plugins.endLabel;
    if(datasets.length===1) opt.plugins.barLabels={format:fmtA};
  }
  return {title,finding,legend,caption,node:box.node,table,xl,
    alt:`${title}. ${finding||''}`,canvas:box.canvas,
    draw:()=>new Chart(box.canvas,{type:s.asColumn?'bar':'line',data:{labels,datasets},options:opt})};
}
function buildBar(s,_mask,id){
  const col=STATE.byName.get(s.x),m=measureOf(s),agg=m?s.agg:'count';
  const mask=applyWhere(s,computeMask(s.x)); /* Kendi filtresi çubukları silmez, vurgular */
  const entries=[...groupBy(mask,col.values,m,agg).entries()];
  const title=cap(`${measureName(s)}, ${s.x} bazında`);
  if(!entries.length) return {title,empty:true};
  const {head,rest,all}=foldTop(entries,col.ordered?60:(s.top||10),m,agg,col);
  const rows=[...head];
  if(rest) rows.push({k:'Diğer',v:rest.v});
  const P=pal();
  const sel=STATE.filters[s.x];
  const colors=rows.map(r=>r.k==='Diğer'?P.gray:(sel&&sel.size&&!sel.has(r.k)?P.gray:P.cat[0]));
  const labels=rows.map(r=>r.k);
  const data=rows.map(r=>r.v);
  const vertical=col.ordered;
  const h=vertical?260:Math.max(150,rows.length*30+36);
  const box=plotBox(id,h);
  const opt=baseOptions();
  opt.indexAxis=vertical?'x':'y';
  const fm=v=>fmtCompact(v,m);
  const valueAxis=axis({beginAtZero:true,ticks:{color:P.muted,font:{size:12},padding:6,maxTicksLimit:vertical?6:5,callback:fm}});
  const catAxis=noGrid(axis({ticks:{color:P.ink2,font:{size:12.5},padding:6,autoSkip:vertical,maxRotation:vertical?0:0,callback(v){const t=this.getLabelForValue(v);return t.length>24?t.slice(0,23)+'…':t}}}));
  opt.scales=vertical?{x:catAxis,y:valueAxis}:{x:valueAxis,y:catAxis};
  opt.layout={padding:vertical?{top:20}:{right:58}};
  opt.plugins.barLabels=(vertical&&rows.length>16)?{}:{format:fm};
  opt.plugins.tooltip=chartTip(s,ctx=>barTipModel(s,col,m,agg,mask,labels,data,total0(all,agg),ctx));
  opt.onClick=(e,els)=>{
    if(!els.length) return;
    const k=labels[els[0].index];
    const headSet=new Set(head.map(h=>h.k)),cv=col.values;
    const drill=()=>drillRows(s,k==='Diğer'?`${s.x}: Diğer`:`${s.x} = ${k}`,k==='Diğer'?(r=>cv[r]!==null&&!headSet.has(cv[r])):(r=>cv[r]===k),mask);
    onPick(s,clickXY(e),k,k==='Diğer'?null:()=>toggleFilter(s.x,k),drill);
  };
  opt.onHover=(e,els)=>{e.native.target.style.cursor=els.length?'pointer':'default'};
  const total=(agg==='sum'||agg==='count')?all.reduce((a,b)=>a+(b.v||0),0):null;
  const noNeg=all.every(a=>(a.v||0)>=0);
  const top=[...rows].filter(r=>r.k!=='Diğer'&&r.v!==null).sort((a,b)=>b.v-a.v)[0];
  let finding=top?`En yüksek: ${top.k} (${fmtVal(top.v,m)}${total&&noNeg?`, ${pctS(nf2.format(top.v/total*100))}`:''}).`:'';
  if(rest) finding+=tt(` İlk ${s.top||10} gösteriliyor, ${rest.count} değer Diğer içinde.`,` Showing the top ${s.top||10}; ${rest.count} values are in Other.`);
  if(col.ayNot) finding+=tt(' Ay adlarında yıl yok; aylar ocaktan aralığa dizildi.',' The month names carry no year; they are ordered January to December.');
  const table={head:[s.x,cap(measureName(s))],rows:all.slice(0,200).map(r=>[r.k,fmtVal(r.v,m)]),num:[1],more:all.length>200?all.length-200:0};
  const xl={kind:vertical?'column':'bar',labels,catName:s.x,fmt:excelFmtFor(m),series:[{name:cap(measureName(s)),values:data}]};
  return {title,finding,node:box.node,table,xl,canvas:box.canvas,alt:`${title}. ${finding}`,
    draw:()=>new Chart(box.canvas,{type:'bar',data:{labels,datasets:[{data,backgroundColor:colors,hoverBackgroundColor:colors,maxBarThickness:24,borderRadius:vertical?{topLeft:4,topRight:4}:{topRight:4,bottomRight:4},borderSkipped:false,categoryPercentage:.84,barPercentage:1}]},options:opt})};
}
function toggleFilter(col,val){
  const s=STATE.filters[col]||(STATE.filters[col]=new Set());
  s.has(val)?s.delete(val):s.add(val);
  if(!s.size)delete STATE.filters[col];
  renderAll();
}
function buildShare(s,mask){
  const col=STATE.byName.get(s.x),m=measureOf(s),agg=m?'sum':'count';
  const title=cap(tt(`${m?s.y+' payı':'kayıt payı'}, ${s.x} bazında`,`${m?s.y+' share':'share of records'}, by ${s.x}`));
  const entries=[...groupBy(mask,col.values,m,agg).entries()];
  if(!entries.length) return {title,empty:true};
  if(entries.some(([,a])=>finish(a,agg)<0)) return {title,finding:'Negatif değer olduğu için pay gösterilemez. Çubuk grafik kullan.',empty:true};
  const {head,rest,all}=foldTop(entries,5,m,agg,null);
  const rows=[...head];if(rest)rows.push({k:'Diğer',v:rest.v});
  const total=rows.reduce((a,b)=>a+(b.v||0),0)||1;
  const P=pal();
  rows.forEach(r=>{r.color=r.k==='Diğer'?P.gray:colorOf(s.x,r.k);r.p=(r.v||0)/total*100});
  const headSet=new Set(head.map(h=>h.k)),cv=col.values;
  const shareNode=(node,r)=>{
    if(s.id===undefined) return node;
    htmlTip(s,node,()=>({title:r.k,main:fmtVal(r.v,m),mainLabel:m?s.y:'kayıt',rows:[['Pay',`${pctS(nf2.format(r.p))}`]],hint:ixOf(s).drill?'Tıkla: filtrele veya detaya git':'Filtrelemek için tıkla'}));
    node.style.cursor='pointer';
    node.addEventListener('click',e=>onPick(s,clickXY(e),r.k,r.k==='Diğer'?null:()=>toggleFilter(s.x,r.k),()=>drillRows(s,r.k==='Diğer'?`${s.x}: Diğer`:`${s.x} = ${r.k}`,r.k==='Diğer'?(i=>cv[i]!==null&&!headSet.has(cv[i])):(i=>cv[i]===r.k),mask)));
    return node;
  };
  const seg=el('div',{class:'seg',role:'img','aria-label':rows.map(r=>`${r.k} ${pctS(nf2.format(r.p))}`).join(', ')},
    rows.filter(r=>r.p>0).map(r=>shareNode(el('i',{style:`flex:${r.p} 0 0;background:${r.color}`}),r)));
  const list=el('div',{class:'seglist'},rows.map(r=>shareNode(el('div',null,el('i',{style:`background:${r.color}`}),el('span',{text:r.k}),el('span',{class:'n',text:fmtVal(r.v,m)}),el('span',{class:'p',text:`${pctS(nf2.format(r.p))}`})),r)));
  const finding=tt(`${rows[0].k} tek başına ${pctS(nf2.format(rows[0].p))}.${rest?` ${rest.count} değer Diğer içinde.`:''}`,`${rows[0].k} alone is ${nf2.format(rows[0].p)}%.${rest?` ${rest.count} values are in Other.`:''}`);
  const shareXl={kind:'bar',labels:rows.map(r=>r.k),catName:s.x,fmt:excelFmtFor(m),series:[{name:m?s.y:'Kayıt',values:rows.map(r=>r.v)}]};
  return {title,finding,xl:shareXl,node:el('div',null,seg,list),table:null};
}
function buildHeat(s,mask){
  const a=STATE.byName.get(s.x),b=STATE.byName.get(s.x2),m=measureOf(s),agg=m?s.agg:'count';
  const title=cap(`${measureName(s)}, ${s.x} ve ${s.x2}`);
  const keyOf=(col)=>{
    const ents=[...groupBy(mask,col.values,m,agg).entries()].map(([k,x])=>({k,v:finish(x,agg)}));
    if(col.ordered){const sf=col.sortOrder||(x=>parseFloat(x));return ents.sort((p,q)=>sf(p.k)-sf(q.k)).slice(0,14).map(e=>e.k)}
    return ents.sort((p,q)=>(q.v??0)-(p.v??0)).slice(0,14).map(e=>e.k);
  };
  const rowsK=keyOf(a),colsK=keyOf(b);
  if(!rowsK.length||!colsK.length) return {title,empty:true};
  const grid=new Map(),av=a.values,bv=b.values,mv=m?m.values:null;
  for(let i=0;i<STATE.N;i++){
    if(!mask[i]||av[i]===null||bv[i]===null) continue;
    const k=av[i]+'\u0000'+bv[i];
    let x=grid.get(k);if(!x){x=newAcc();grid.set(k,x)}
    addAcc(x,mv?mv[i]:null,agg);
  }
  const val=(r,c)=>{const x=grid.get(r+'\u0000'+c);return x?finish(x,agg):null};
  let mn=Infinity,mx=-Infinity,bestCell=null;
  rowsK.forEach(r=>colsK.forEach(c=>{const v=val(r,c);if(v===null)return;if(v<mn)mn=v;if(v>mx){mx=v;bestCell=[r,c]}}));
  const ramp=pal().ramp,steps=ramp.length;
  const cellStyle=v=>{
    if(v===null) return '';
    const t=mx>mn?(v-mn)/(mx-mn):.5;
    const hex=ramp[Math.min(steps-1,Math.floor(t*steps))];
    return `background:${hex};color:${inkOn(hex)}`;
  };
  const tb=el('table',{class:'heat'},
    el('thead',null,el('tr',null,el('th',{text:`${s.x} / ${s.x2}`}),colsK.map(c=>el('th',{text:c,scope:'col'})))),
    el('tbody',null,rowsK.map(r=>el('tr',null,el('th',{text:r,scope:'row'}),colsK.map(c=>{
      const v=val(r,c),td=el('td',{style:cellStyle(v),text:v===null?'':fmtCompact(v,m)});
      if(s.id!==undefined&&v!==null){
        htmlTip(s,td,()=>{const x=grid.get(r+'\u0000'+c);return {title:`${r}, ${c}`,main:fmtVal(v,m),mainLabel:m?s.y:'kayıt',rows:[['Kayıt',fmtInt(x?x.rows:0)]],hint:ixOf(s).drill?'Detay için tıkla':null}});
        if(ixOf(s).drill){td.style.cursor='pointer';td.addEventListener('click',()=>{tipEl().hidden=true;drillRows(s,`${s.x} = ${r}, ${s.x2} = ${c}`,i=>av[i]===r&&bv[i]===c,mask)})}
      }
      return td;
    })))));
  const scale=el('div',{class:'legend',style:'align-items:center'},el('span',{text:fmtCompact(mn,m)}),el('span',{style:'gap:1px'},ramp.map(h=>el('i',{style:`background:${h};width:18px;height:8px;border-radius:0`}))),el('span',{text:fmtCompact(mx,m)}));
  const finding=bestCell?`En yüksek hücre: ${bestCell[0]}, ${bestCell[1]} (${fmtVal(mx,m)}).`:'';
  const heatXl={kind:'heat',rows:rowsK,cols:colsK,rowName:s.x,colName:s.x2,value:val,fmt:excelFmtFor(m)};
  return {title,finding,xl:heatXl,node:el('div',{style:'display:grid;gap:8px'},el('div',{class:'heatwrap'},tb),scale),table:null};
}
function buildScatter(s,mask,id){
  const a=STATE.byName.get(s.x),b=STATE.byName.get(s.y);
  const title=`${s.x} ve ${s.y} ilişkisi`;
  const {r,n}=pearson(a.values,b.values,mask);
  if(!n) return {title,empty:true};
  const P=pal();
  const splitCol=s.split?STATE.byName.get(s.split):null;
  const idx=[];for(let i=0;i<STATE.N;i++) if(mask[i]&&a.values[i]!==null&&b.values[i]!==null) idx.push(i);
  const step=idx.length>3000?idx.length/3000:1;
  const sample=[];for(let i=0;i<idx.length;i+=step) sample.push(idx[Math.floor(i)]);
  let datasets;
  if(splitCol){
    const top=[...groupBy(mask,splitCol.values,null,'count').entries()].sort((x,y)=>y[1].rows-x[1].rows).slice(0,3).map(e=>e[0]);
    const m=new Map(top.map(k=>[k,[]]));m.set('Diğer',[]);
    sample.forEach(i=>{const k=splitCol.values[i];(m.get(top.includes(k)?k:'Diğer')).push({x:a.values[i],y:b.values[i]})});
    datasets=[...m.entries()].filter(e=>e[1].length).map(([k,d])=>{const c=k==='Diğer'?P.gray:colorOf(s.split,k);return {label:k,data:d,backgroundColor:c,borderColor:P.surface,borderWidth:1,pointRadius:4,pointHoverRadius:6}});
  }else datasets=[{label:title,data:sample.map(i=>({x:a.values[i],y:b.values[i]})),backgroundColor:P.cat[0]+'b3',borderColor:P.surface,borderWidth:1,pointRadius:sample.length>800?2.5:4,pointHoverRadius:6}];
  const box=plotBox(id,280);
  const opt=baseOptions();
  opt.interaction={mode:'nearest',intersect:false};
  opt.layout={padding:{right:10,top:6}};
  opt.scales={x:axis({title:{display:true,text:s.x,color:P.ink2,font:{size:12.5}},ticks:{color:P.muted,font:{size:12},maxTicksLimit:7,callback:v=>fmtCompact(v,a)}}),
    y:axis({title:{display:true,text:s.y,color:P.ink2,font:{size:12.5}},ticks:{color:P.muted,font:{size:12},maxTicksLimit:6,callback:v=>fmtCompact(v,b)}})};
  opt.plugins.tooltip=chartTip(s,ctx=>{
    const pt=ctx.dataPoints[0];
    return {title:splitCol?pt.dataset.label:title,rows:[[s.x,fmtVal(pt.parsed.x,a)],[s.y,fmtVal(pt.parsed.y,b)]],hint:s.id!==undefined&&ixOf(s).drill?'Detay için tıkla':null};
  });
  if(s.id!==undefined&&ixOf(s).drill) opt.onClick=(e,els,ch)=>{
    if(!els.length) return;
    const d=ch.data.datasets[els[0].datasetIndex].data[els[0].index];
    drillRows(s,`${s.x} = ${fmtVal(d.x,a)}, ${s.y} = ${fmtVal(d.y,b)}`,i=>a.values[i]===d.x&&b.values[i]===d.y,mask);
  };
  const size=r===null?'':Math.abs(r)>=.7?tt('güçlü','strong'):Math.abs(r)>=.4?tt('orta','moderate'):Math.abs(r)>=.2?tt('zayıf','weak'):tt('çok zayıf','very weak');
  const finding=r===null?'İlişki hesaplanamadı.':tt(`${cap(size)} ${r>=0?'pozitif':'negatif'} doğrusal ilişki (r = ${nf2.format(r)}). Bu tek başına neden-sonuç göstermez.`,`${cap(size)} ${r>=0?'positive':'negative'} linear relationship (r = ${nf2.format(r)}). On its own this does not show cause and effect.`);
  const caption=sample.length<idx.length?`${fmtInt(idx.length)} noktadan ${fmtInt(sample.length)} tanesi çiziliyor, r tüm noktalardan hesaplandı.`:null;
  const table={head:[s.x,s.y],rows:sample.slice(0,200).map(i=>[fmtVal(a.values[i],a),fmtVal(b.values[i],b)]),num:[0,1],more:Math.max(0,idx.length-200)};
  const xlSeries=datasets.map(d=>({name:splitCol?d.label:s.y,points:d.data}));
  return {title,finding,caption,xl:{kind:'scatter',series:xlSeries,xName:s.x,yName:s.y,xFmt:excelFmtFor(a),yFmt:excelFmtFor(b)},legend:splitCol?legendRow(datasets.map(d=>[d.label,d.backgroundColor]),true):null,node:box.node,table,canvas:box.canvas,alt:`${title}. ${finding}`,
    draw:()=>new Chart(box.canvas,{type:'scatter',data:{datasets},options:opt})};
}
function niceStep(range,bins){
  const raw=range/bins,mag=Math.pow(10,Math.floor(Math.log10(raw))),n=raw/mag;
  return (n<=1?1:n<=2?2:n<=2.5?2.5:n<=5?5:10)*mag;
}
function buildHist(s,mask,id){
  const col=STATE.byName.get(s.x);
  const title=`${s.x} dağılımı`;
  const v=[];for(let i=0;i<STATE.N;i++) if(mask[i]&&col.values[i]!==null) v.push(col.values[i]);
  if(!v.length) return {title,empty:true};
  v.sort((a,b)=>a-b);
  const q=p=>v[Math.floor(p*(v.length-1))];
  const med=(v.length%2?v[v.length>>1]:(v[(v.length>>1)-1]+v[v.length>>1])/2);
  const avg=v.reduce((a,b)=>a+b,0)/v.length;
  const mn=v[0],mx=v[v.length-1];
  const finding=`Medyan ${fmtVal(med,col)}, ortalama ${fmtVal(avg,col)}. Aralık ${fmtVal(mn,col)} ile ${fmtVal(mx,col)} arasında.`;
  if(mn===mx) return {title,finding:`Tüm değerler ${fmtVal(mn,col)}.`,empty:true};
  const p99=q(.99);
  const clip=(mx-p99)>(p99-mn)*1.5;
  const upper=clip?p99:mx;
  const step=niceStep(upper-mn||1,14);
  const start=Math.floor(mn/step)*step;
  const nb=Math.max(1,Math.ceil((upper-start)/step)+(upper===start+Math.ceil((upper-start)/step)*step&&!clip?1:0));
  const counts=new Array(nb).fill(0);let over=0;
  v.forEach(x=>{if(clip&&x>upper){over++;return}counts[Math.min(nb-1,Math.floor((x-start)/step))]++});
  const labels=counts.map((_,i)=>fmtCompact(start+i*step,col));
  const ranges=counts.map((_,i)=>`${fmtVal(start+i*step,col)} – ${fmtVal(start+(i+1)*step,col)}`);
  if(clip){counts.push(over);labels.push(fmtCompact(start+nb*step,col)+'+');ranges.push(`${fmtVal(start+nb*step,col)} üzeri`)}
  const P=pal();
  const box=plotBox(id,240);
  const opt=baseOptions();
  opt.scales={x:noGrid(axis({ticks:{color:P.muted,font:{size:12},maxRotation:0,autoSkipPadding:12}})),y:axis({beginAtZero:true,ticks:{color:P.muted,font:{size:12},maxTicksLimit:5,callback:v=>fmtCompact(v)}})};
  opt.plugins.tooltip=chartTip(s,ctx=>{
    const i=ctx.dataPoints[0].dataIndex,n=counts[i],tot=v.length;
    return {title:ranges[i],main:fmtInt(n),mainLabel:'kayıt',rows:[['Pay',`${pctS(nf2.format(n/tot*100))}`]],hint:s.id!==undefined&&ixOf(s).drill?'Detay için tıkla':null};
  });
  if(s.id!==undefined&&ixOf(s).drill){
    opt.onClick=(e,els)=>{
      if(!els.length) return;
      const i=els[0].index,cv=col.values,lo=start+i*step,hi=start+(i+1)*step,over_=clip&&i===nb;
      drillRows(s,`${s.x}: ${ranges[i]}`,r=>{
        const x=cv[r];if(x===null) return false;
        if(over_) return x>upper;
        if(clip&&x>upper) return false;
        return i===nb-1?x>=lo:x>=lo&&x<hi;
      },mask);
    };
    opt.onHover=(e,els)=>{e.native.target.style.cursor=els.length?'pointer':'default'};
  }
  const table={head:['Aralık','Kayıt'],rows:counts.map((c,i)=>[ranges[i],fmtInt(c)]),num:[1]};
  const histXl={kind:'column',labels,catName:s.x,fmt:'#,##0',gap:6,series:[{name:'Kayıt',values:counts}]};
  return {title,finding,node:box.node,table,xl:histXl,canvas:box.canvas,alt:`${title}. ${finding}`,
    draw:()=>new Chart(box.canvas,{type:'bar',data:{labels,datasets:[{data:counts,backgroundColor:P.cat[0],hoverBackgroundColor:P.cat[0],categoryPercentage:1,barPercentage:.94,borderRadius:{topLeft:2,topRight:2},borderSkipped:false}]},options:opt})};
}

/* ---------- Panel ---------- */
const TYPE_NAMES={line:'Çizgi (zaman)',bar:'Çubuk',share:'Pay',heat:'Isı tablosu',map:'Türkiye haritası',scatter:'Dağılım (iki sayı)',hist:'Histogram'};
function columnsOf(pred){return STATE.columns.filter(pred)}
function defaultsFor(type,cur){
  if(type.startsWith('k2:')) return k2Default(type.slice(3),cur);
  const {measures:M,dims:D,date:T}=rankColumns();
  const y=(cur.y&&STATE.byName.get(cur.y)&&STATE.byName.get(cur.y).type==='number')?cur.y:(M[0]?M[0].name:null);
  const ym=y?STATE.byName.get(y):null;
  const agg=ym?ym.agg:'count';
  const dimX=(cur.x&&isDim(STATE.byName.get(cur.x)))?cur.x:(D[0]?D[0].name:null);
  switch(type){
    case 'line':return T?{type,x:T.name,y,agg,grain:'auto',split:null}:null;
    case 'bar':return dimX?{type,x:dimX,y,agg}:null;
    case 'share':return dimX?{type,x:dimX,y,agg:ym?'sum':'count'}:null;
    case 'heat':{const o=D.find(d=>d.name!==dimX);return dimX&&o?{type,x:dimX,x2:o.name,y,agg}:null}
    case 'scatter':return M.length>=2?{type,x:M[0].name,y:M[1].name,split:null}:null;
    case 'map':{const g=(cur.x&&geoKind(STATE.byName.get(cur.x)))?STATE.byName.get(cur.x):geoColumns()[0];return g?{type,x:g.name,y,agg}:null}
    case 'hist':return M.length?{type,x:(cur.x&&STATE.byName.get(cur.x)&&STATE.byName.get(cur.x).type==='number')?cur.x:M[0].name}:null;
  }
  return null;
}
function selectField(label,value,options,onchange,groupOf){
  let kids;
  if(label==='Grafik türü') groupOf=famOf;
  if(groupOf){
    const g=new Map();options.forEach(o=>{const k=groupOf(o[0]);if(!g.has(k))g.set(k,[]);g.get(k).push(o)});
    kids=[...g.entries()].map(([k,list])=>{const og=document.createElement('optgroup');og.label=k;list.forEach(([v,t])=>og.append(el('option',{value:v,text:t})));return og});
  }else kids=options.map(([v,t])=>el('option',{value:v,text:t}));
  const s=el('select',{onchange:e=>onchange(e.target.value)},kids);
  s.value=value===null||value===undefined?'':value;
  return el('label',null,el('span',{text:label}),s);
}
function editorFor(s){
  const box=el('div',{class:'edit'});
  const update=patch=>{Object.assign(s,patch);markCustom();STATE.editing=s.id;renderAll()};
  const dims=columnsOf(isDim).map(c=>[c.name,c.name]);
  const nums=columnsOf(c=>c.type==='number').map(c=>[c.name,c.name]);
  const dates=columnsOf(c=>c.type==='date').map(c=>[c.name,c.name]);
  const typeOpts=[...Object.entries(TYPE_NAMES),...Object.entries(K2).map(([k,d])=>['k2:'+k,d.label])].filter(([k])=>defaultsFor(k,s));
  box.append(selectField('Grafik türü',s.type==='k2'?'k2:'+s.k:s.type,typeOpts,v=>{const d=defaultsFor(v,s);if(!d)return;Object.keys(s).forEach(k=>{if(!['id','wide'].includes(k))delete s[k]});update({...d,wide:v==='line'||v==='heat'})}));
  const measureField=()=>selectField('Değer',s.y||'',[...nums,['','Kayıt sayısı']],v=>{const c=v?STATE.byName.get(v):null;update({y:v||null,agg:c?c.agg:'count'})});
  const aggField=(opts)=>s.y?selectField('Hesap',s.agg,opts.map(k=>[k,AGG_LABEL[k]]),v=>update({agg:v})):null;
  const allAgg=['sum','mean','median','max','min','count'];
  if(s.type==='line'){
    if(dates.length>1) box.append(selectField('Tarih',s.x,dates,v=>update({x:v})));
    box.append(measureField());
    const a=aggField(allAgg);if(a)box.append(a);
    box.append(selectField('Zaman',s.grain||'auto',[['auto','Otomatik'],['day','Gün'],['week','Hafta'],['month','Ay'],['quarter','Çeyrek'],['year','Yıl']],v=>update({grain:v})));
    box.append(selectField('Kırılım',s.split||'',[['','Yok'],...dims],v=>update({split:v||null})));
  }else if(s.type==='bar'){
    box.append(selectField('Kategori',s.x,dims,v=>update({x:v})));
    box.append(measureField());
    const a=aggField(allAgg);if(a)box.append(a);
  }else if(s.type==='map'){
    box.append(selectField('İl veya bölge',s.x,geoColumns().map(c=>[c.name,c.name]),v=>update({x:v})));
    box.append(measureField());
    const a=aggField(allAgg);if(a)box.append(a);
  }else if(s.type==='share'){
    box.append(selectField('Kategori',s.x,dims,v=>update({x:v})));
    box.append(measureField());
  }else if(s.type==='heat'){
    box.append(selectField('Satırlar',s.x,dims,v=>update({x:v})));
    box.append(selectField('Sütunlar',s.x2,dims,v=>update({x2:v})));
    box.append(measureField());
    const a=aggField(allAgg);if(a)box.append(a);
  }else if(s.type==='scatter'){
    box.append(selectField('Yatay eksen',s.x,nums,v=>update({x:v})));
    box.append(selectField('Dikey eksen',s.y,nums,v=>update({y:v})));
    box.append(selectField('Renk',s.split||'',[['','Yok'],...dims],v=>update({split:v||null})));
  }else if(s.type==='k2'){
    const n=K2[s.k].need,field=(lbl,key,opts)=>box.append(selectField(lbl,s[key]||'',opts,v=>update({[key]:v||null})));
    if(['x','xx2','xd','xnum','xnum2','xnum3','xdd','gmap'].includes(n)) field('Kategori','x',dims);
    if(n==='xdd'){field('Başlangıç','x2',dates);field('Bitiş','x3',dates)}
    if(n==='xx2') field('İkinci kategori','x2',dims);
    if(['dx2'].includes(n)) field('Kırılım','x2',dims);
    if(['d','dx2','dnum2'].includes(n)&&dates.length>1) field('Tarih','x',dates);
    if(n==='xd'&&dates.length>1) field('Tarih','x2',dates);
    if(n==='num2') field('Yatay eksen','x',nums);
    if(['num2'].includes(n)) field('Dikey eksen','y',nums);
    else if(n==='yraw'||n==='gennum') field(n==='yraw'?'Sayı sütunu':'Yaş sütunu','y',nums);
    else if(n==='nums'||n==='xdd'||n==='gen'){}
    else if(['xnum','xnum2','xnum3','num2g','dnum2','y'].includes(n)) box.append(selectField('Değer',s.y||'',nums,v=>update({y:v,agg:STATE.byName.get(v).agg})));
    else box.append(measureField());
    if(['xnum2','xnum3','num2g','dnum2'].includes(n)) field(n==='num2g'||s.k==='bullet'?'Hedef':'İkinci değer','y2',nums);
    if(n!=='num2'&&n!=='yraw'&&n!=='gennum'&&n!=='nums'&&s.y&&!K2[s.k].sumOnly){const a=aggField(allAgg);if(a)box.append(a)}
  }else if(s.type==='hist'){
    box.append(selectField('Değer',s.x,nums,v=>update({x:v})));
  }
  if(s.where) box.append(el('div',{class:'askwhere'},el('span',{text:`Yalnızca: ${whereLabel(s.where)}`}),el('button',{class:'btn',type:'button',text:'Grafik filtresini kaldır',onclick:()=>{delete s.where;markCustom();renderAll()}})));
  if(s.type==='line') box.append(selectField('Görünüm',s.asColumn?'column':'line',[['line','Çizgi'],['column','Sütun']],v=>update({asColumn:v==='column'})));
  if(['bar','line'].includes(s.type)&&nums.length){
    const chosen=new Set(s.tip||[]);
    box.append(el('details',{class:'tipfields'},el('summary',{text:chosen.size?`İpucu alanları (${chosen.size})`:'İpucu alanları: otomatik'}),
      el('div',{class:'fxchecks'},nums.map(([n])=>{
        const i=el('input',{type:'checkbox',onchange:e=>{e.target.checked?chosen.add(n):chosen.delete(n);update({tip:[...chosen]})}});i.checked=chosen.has(n);
        return el('label',{class:'toggle'},i,el('span',{text:n}));
      }))));
  }
  return box;
}
function markCustom(){STATE.customized=true;$('resetLayout').hidden=false;saveLayout()}
function tableNode(t){
  const numSet=new Set(t.num||[]);
  const tbl=el('table',{class:'t'},
    el('thead',null,el('tr',null,t.head.map((h,i)=>el('th',{text:h,class:numSet.has(i)?'n':''})))),
    el('tbody',null,t.rows.map(r=>el('tr',null,r.map((c,i)=>el('td',{text:c,class:numSet.has(i)?'n':''}))))));
  return el('div',{class:'tw'},tbl,t.more?el('div',{class:'caption',style:'padding:6px 8px',text:`İlk ${t.rows.length} satır gösteriliyor, ${fmtInt(t.more)} satır daha var.`}):null);
}
function panelFor(s,mask,i){
  const id='c'+s.id;
  const b=buildChart(s,mask,id);
  const tableOn=STATE.tableOn&&STATE.tableOn.has(s.id);
  const editing=STATE.editing===s.id;
  const tools=el('div',{class:'tools'});
  if(b.table) tools.append(el('button',{class:'btn',type:'button',text:tableOn?'Grafik':'Tablo',onclick:()=>{(STATE.tableOn||(STATE.tableOn=new Set()));tableOn?STATE.tableOn.delete(s.id):STATE.tableOn.add(s.id);renderAll()}}));
  if(b.canvas&&!tableOn) tools.append(el('button',{class:'btn',type:'button',text:'PNG',onclick:()=>downloadPng(b.canvas,b.title)}));
  tools.append(el('button',{class:'btn ed',type:'button',text:editing?'Kapat':'Düzenle','aria-expanded':editing?'true':'false',onclick:()=>{STATE.editing=editing?null:s.id;renderAll()}}));
  tools.append(el('button',{class:'btn ed',type:'button',text:'Kaldır','aria-label':`${b.title} grafiğini kaldır`,onclick:()=>{s.hidden=true;LAST_HIDDEN=s;markCustom();renderAll()}}));
  const panel=el('section',{class:'panel'+(s.wide||(s.type==='k2'&&K2[s.k].wide)?' wide':''),'aria-label':b.title},
    el('div',{class:'ph'},el('div',null,el('h3',{text:b.title}),b.finding?el('p',{class:'finding',text:b.finding}):null),tools));
  if(editing) panel.append(editorFor(s));
  if(b.empty){panel.append(el('div',{class:'empty',text:b.finding?'':'Bu filtrelerle gösterilecek veri kalmadı. Bir filtreyi kaldır.'}));return {panel}}
  if(tableOn&&b.table){panel.append(tableNode(b.table));return {panel}}
  if(b.legend) panel.append(b.legend);
  panel.append(b.node);
  if(b.caption) panel.append(el('div',{class:'caption',text:b.caption}));
  if(b.canvas) b.canvas.setAttribute('aria-label',b.title?(trS(b.title)+(b.finding?'. '+trS(b.finding):'')):b.alt);
  return {panel,draw:b.draw,id};
}
function downloadPng(canvas,title){
  const P=pal(),off=document.createElement('canvas');
  off.width=canvas.width;off.height=canvas.height;
  const g=off.getContext('2d');g.fillStyle=P.surface;g.fillRect(0,0,off.width,off.height);g.drawImage(canvas,0,0);
  off.toBlob(blob=>{
    const url=URL.createObjectURL(blob),a=el('a',{download:safeName(title)+'.png',href:url});
    document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),2000);
  },'image/png');
}
const safeName=s=>s.replace(/[\\/:*?"<>|]+/g,' ').replace(/\s+/g,' ').trim().slice(0,80)||'grafik';

/* ---------- Ana çizim ---------- */
function renderAll(){
  setChartFont();
  destroyCharts();
  const mask=computeMask(null);
  renderRail();
  renderFilters();
  renderKpis(mask);
  $('resetLayout').hidden=!STATE.customized||MODE!=='pano';
  renderPanoTools(mask);
  renderExportBar();
  if(DRILL.on) closeDrill();
  if(MODE==='pano'){renderIxBar(mask);renderBmBar();renderSlicers()}
  const sheet=$('sheet');sheet.textContent='';
  const todo=[];
  STATE.specs.filter(s=>!s.hidden).forEach((s,i)=>{
    try{
      const {panel,draw,id}=panelFor(s,mask,i);
      sheet.append(panel);
      if(draw) todo.push([id,draw]);
    }catch(err){
      console.error(err);
      sheet.append(el('section',{class:'panel'},el('h3',{text:'Bu grafik çizilemedi'}),el('p',{class:'finding',text:String(err.message||err)})));
    }
  });
  if(!STATE.specs.some(s=>!s.hidden)) sheet.append(el('section',{class:'panel wide'},el('div',{class:'empty',text:'Grafik yok. Üstteki Grafik ekle düğmesini kullan veya soldan sütun tiplerini değiştir.'})));
  todo.forEach(([id,draw])=>charts.set(id,draw()));
  renderAsk();
  if(MODE==='ozet') renderOzet();
  const dc=dateColumn();
  const pi=$('printinfo');pi.textContent='';
  const fparts=[];
  Object.entries(STATE.filters).forEach(([k,s])=>{if(s.size)fparts.push(`${k}: ${[...s].join(', ')}`)});
  if(STATE.datePreset!=='all') fparts.push(tt(`Tarih: ${STATE.dateFrom?fmtDate(STATE.dateFrom):'başlangıç'} – ${STATE.dateTo?fmtDate(STATE.dateTo):'son'}`,`Date: ${STATE.dateFrom?fmtDate(STATE.dateFrom):'start'} – ${STATE.dateTo?fmtDate(STATE.dateTo):'end'}`));
  pi.append(el('b',{text:STATE.fileName}),tt(`${fmtInt(STATE.N)} satır. ${fparts.length?'Filtre: '+fparts.join('; '):'Filtre yok.'}`,`${fmtInt(STATE.N)} rows. ${fparts.length?'Filter: '+fparts.join('; '):'No filter.'}`));
}

/* ---------- Dışa aktarma ---------- */
function exportCsv(){
  const cols=STATE.columns,mask=computeMask(null);
  /* Ayraçlar dile göre: Türkçe Excel ; ve ondalık virgül, İngilizce Excel , ve ondalık nokta bekler */
  const en=LANG==='en',S=en?',':';';
  const esc=v=>{
    let s=v===null||v===undefined?'':String(v);
    if(/^[=+@\t\r]/.test(s)||(/^-/.test(s)&&!/^-[\d.,]+$/.test(s))) s="'"+s;
    return s.includes(S)||/["\n\r]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s;
  };
  const lines=[cols.map(c=>esc(c.name)).join(S)];
  for(let i=0;i<STATE.N;i++){
    if(!mask[i]) continue;
    lines.push(cols.map(c=>{
      const v=c.values[i];
      if(v===null) return '';
      if(c.type==='date') return isoDate(v);
      if(c.type==='number') return en?String(v):String(v).replace('.',',');
      return esc(v);
    }).join(S));
  }
  const blob=new Blob(['﻿'+lines.join('\r\n')],{type:'text/csv;charset=utf-8'});
  const a=el('a',{download:safeName(STATE.fileName.replace(/\.[^.]+$/,''))+tt('-temiz.csv','-clean.csv'),href:URL.createObjectURL(blob)});
  document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),2000);
}

/* ---------- Örnek veri (kurgusal, bilerek dağınık) ---------- */
function sampleCsv(){
  let seed=20240611;
  const rnd=()=>{seed=(seed*1664525+1013904223)>>>0;return seed/4294967296};
  const pick=(a,w)=>{let r=rnd()*w.reduce((x,y)=>x+y,0);for(let i=0;i<a.length;i++){r-=w[i];if(r<=0)return a[i]}return a[a.length-1]};
  const regions=['Marmara','Ege','İç Anadolu','Akdeniz','Karadeniz'];
  const cats=[['Mutfak',420],['Tekstil',260],['Aydınlatma',640],['Mobilya',1850],['Dekorasyon',310]];
  const chans=['Mağaza','Web','Bayi'];
  const rows=['Tarih;Bölge;Kategori;Kanal;Adet;Birim Fiyat (TL);Ciro (TL);Sipariş No'];
  const tr=n=>n.toLocaleString('tr-TR',{minimumFractionDigits:2,maximumFractionDigits:2});
  let no=10000;
  for(let d=Date.UTC(2023,0,2);d<=Date.UTC(2024,10,18);d+=DAY){
    const dt=new Date(d),month=dt.getUTCMonth(),idx=(d-Date.UTC(2023,0,2))/DAY/686;
    const n=Math.round(2+rnd()*3+(month===10||month===11?2:0));
    for(let i=0;i<n;i++){
      let reg=pick(regions,[38,17,20,15,10]);
      const c=pick(cats,[30,25,15,10,20]);
      const ch=pick(chans,[50,20+idx*25,20]);
      const adet=1+Math.floor(rnd()*rnd()*14);
      const price=c[1]*(.85+rnd()*.3)*(1+idx*.35);
      const ciro=adet*price;
      if(rnd()<.03)reg=reg.toLocaleUpperCase('tr');
      else if(rnd()<.02)reg=reg.toLocaleLowerCase('tr')+' ';
      const adetS=rnd()<.012?'':String(adet);
      const date=`${pad2(dt.getUTCDate())}.${pad2(month+1)}.${dt.getUTCFullYear()}`;
      rows.push(`${date};${reg};${c[0]};${ch};${adetS};${tr(price)} TL;${tr(ciro)} TL;SP-${++no}`);
      if(rnd()<.004) rows.push(rows[rows.length-1]);
    }
  }
  rows.push(';;;;;;;');
  rows.push('Genel Toplam;;;;;;9.999.999,00 TL;');
  return rows.join('\n');
}

/* Stok örneği: kalem kalem durum listesi */
function sampleStock(){
  let s=7;const rnd=()=>{s=(s*1664525+1013904223)>>>0;return s/4294967296},pick=a=>a[Math.floor(rnd()*a.length)];
  const rows=[['Ürün Kodu','Kategori','Depo','Stok','En Az Stok','Birim Maliyet','Son Hareket']];
  const P={Mobilya:[900,5200],Tekstil:[60,480],Mutfak:[40,700],'Aydınlatma':[90,900]};
  for(let i=0;i<160;i++){const k=pick(Object.keys(P)),[a,b]=P[k],mn=pick([10,20,30,50]),q=rnd()<.06?0:Math.floor(mn*(.3+rnd()*rnd()*7));
    const d=new Date(Date.UTC(2026,11,15)-Math.floor(rnd()*rnd()*400)*DAY).toISOString().slice(0,10);
    rows.push([`YE-${1001+i}`,k,pick(['Gebze','Ankara','İzmir']),q,mn,Math.round((a+rnd()*(b-a))*100)/100+(rnd()<.5?.25:.5),d])}
  return rows;
}
/* Rapor örneği: üst başlık, birleştirilmiş gibi boş bırakılan bölgeler, yan yana aylar, toplam satır ve sütunu */
function sampleWide(){
  let s=11;const rnd=()=>{s=(s*1664525+1013904223)>>>0;return s/4294967296};
  const ay=['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz','Ağustos','Eylül','Ekim'];
  const rows=[['Yıldız Ev & Yaşam · 2026 Satış Raporu'],[],['Bölge','Kategori',...ay,'Toplam']],tot=new Array(10).fill(0);
  [['Marmara',9],['Ege',5],['İç Anadolu',6],['Akdeniz',4]].forEach(([b,k])=>['Mobilya','Tekstil','Mutfak'].forEach((g,j)=>{
    const v=ay.map((_,i)=>Math.round(k*[62,21,14][j]*(1+i*.02*(b==='Akdeniz'?-2.2:1))*(.85+rnd()*.3))*100);v.forEach((x,i)=>{tot[i]+=x});
    rows.push([j?'':b,g,...v,v.reduce((a,c)=>a+c,0)])}));
  rows.push(['Genel Toplam','',...tot,tot.reduce((a,c)=>a+c,0)]);
  return rows;
}

/* Denetim örneği: şube toplamlarından biri ve genel toplam satırlarla tutmuyor; bir sayı metin olarak yazılmış */
function sampleBad(){
  const rows=[[tt('Yıldız Ev & Yaşam · Kasım 2026 sevkiyat raporu','Yıldız Ev & Yaşam · November 2026 shipments')],[],[tt('Bölge','Region'),tt('Şube','Branch'),tt('Koli','Cartons'),tt('Palet','Pallets')]];
  const D=[['Marmara',[['Avcılar',4820,161],['Gebze',6140,205],['Bursa',3975,133]]],['Ege',[['İzmir',5230,174],['Manisa',2865,96]]],['İç Anadolu',[['Ankara',4410,147],['Konya',1980,'66'],['Kayseri',1725,58]]]];
  let k=0,p=0;D.forEach(([b,L])=>{let a=0,c=0;L.forEach(([s,x,y])=>{rows.push([b,s,x,y]);a+=x;if(typeof y==='number')c+=y});
    if(b==='Ege') a-=2865;rows.push([b+tt(' Toplamı',' Total'),'',a,c]);k+=a;p+=c});
  rows.push([tt('Genel Toplam','Grand Total'),'',k,p]);return rows;
}

/* ---------- Bağlantılar ---------- */
const fileInput=$('file');
const drop=$('drop');
drop.addEventListener('click',e=>{if(!e.target.closest('#error,button:not(#pick)'))fileInput.click()});
drop.addEventListener('keydown',e=>{if((e.key==='Enter'||e.key===' ')&&e.target===drop){e.preventDefault();fileInput.click()}});
let appendNext=false;
fileInput.addEventListener('change',e=>{const f=[...e.target.files];e.target.value='';const a=appendNext;appendNext=false;if(f.length)handleFiles(f,a)});
['dragenter','dragover'].forEach(t=>window.addEventListener(t,e=>{e.preventDefault();drop.classList.add('over')}));
['dragleave','drop'].forEach(t=>window.addEventListener(t,e=>{e.preventDefault();drop.classList.remove('over')}));
window.addEventListener('drop',e=>{const f=e.dataTransfer&&e.dataTransfer.files;if(f&&f.length)handleFiles(f,!$('app').hidden)});
/* Hazır tablodan başla: örnekler ve yapıştırılan tablo */
function openRows(name,rows,append){
  const ts=makeTables(name,null,rows),t=ts[0];
  if(!t){showError(tt('Bu metinde tablo bulunamadı. Excel\'de başlık satırıyla birlikte seçip kopyala.','No table was found in this text. In Excel, select it together with the heading row and copy.'));return false}
  showError('');if(!append){okuma++;$('status').textContent='';MODEL.tables=[];MODEL.errors=[];MODEL.books={};STATE.opts=null;MODEL.mergeSame=true;Object.keys(WS).forEach(k=>delete WS[k])}
  MODEL.tables.push(...ts);assignGroups();MODEL.active=t.group;activate();return true;
}
$('sample').addEventListener('click',e=>{e.stopPropagation();openRows('Örnek mağaza satışları (kurgusal)',parseDelimited(sampleCsv()).rows)});
$('sampleStock').addEventListener('click',()=>openRows(tt('Örnek stok listesi (kurgusal)','Sample stock list (fictional)'),sampleStock()));
$('sampleWide').addEventListener('click',()=>openRows(tt('Örnek aylık rapor 2026 (kurgusal)','Sample monthly report 2026 (fictional)'),sampleWide()));
$('sampleBad').addEventListener('click',()=>openRows(tt('Örnek sevkiyat raporu (kurgusal)','Sample shipment report (fictional)'),sampleBad()));
/* Excel'den kopyala, buraya yapıştır */
function pasteText(text,append){
  if(!text||!/[\t\n]/.test(text.trim())) return false;
  let rows;try{rows=parseDelimited(text,text.includes('\t')?'\t':null).rows}catch(x){showError(x.message);return false}
  if(rows.filter(r=>r.some(v=>!isBlank(v))).length<2) return false;
  const n=MODEL.tables.filter(t=>/^(Yapıştırılan tablo|Pasted table)/.test(t.file)).length+1;
  return openRows(tt('Yapıştırılan tablo ','Pasted table ')+(append?n:1),rows,append);
}
window.addEventListener('paste',e=>{
  const a=e.target;if(a&&a.closest&&a.closest('input,textarea:not(#pasteArea),[contenteditable]')) return;
  const t=e.clipboardData&&e.clipboardData.getData('text/plain');
  if(pasteText(t,!$('app').hidden)){e.preventDefault();$('pasteBox').hidden=true}
  else if(a&&a.id==='pasteArea') showError(tt('Tablo gibi durmuyor. Excel\'de hücreleri seçip Ctrl+C ile kopyala, sonra burada Ctrl+V yap.','This does not look like a table. In Excel select the cells, press Ctrl+C, then press Ctrl+V here.'));
});
$('pasteBtn').addEventListener('click',()=>{const b=$('pasteBox');b.hidden=!b.hidden;if(!b.hidden)$('pasteArea').focus()});
$('pasteGo').addEventListener('click',()=>{const v=$('pasteArea').value;if(pasteText(v,false)){$('pasteArea').value='';$('pasteBox').hidden=true}else if(v.trim())showError(tt('Bu metinde tablo bulunamadı.','No table was found in this text.'))});
document.querySelectorAll('[data-goal]').forEach(b=>b.addEventListener('click',()=>{START_GOAL=b.dataset.goal;fileInput.click()}));
fileInput.addEventListener('cancel',()=>{START_GOAL=null});
$('arsDemo').addEventListener('click',()=>{START_GOAL='arsiv';$('sample').click()});
$('newFile').addEventListener('click',()=>{okuma++;destroyCharts();Object.keys(WS).forEach(k=>delete WS[k]);MODEL.tables=[];MODEL.books={};MODEL.errors=[];MODEL.active=null;STATE.opts=null;showStart()});
document.addEventListener('click',e=>{document.querySelectorAll('details.dd[open]').forEach(d=>{if(location.hash==='#tumformuller')return;if(!d.contains(e.target)||e.target.closest('.ddm'))d.open=false})});
if(location.hash==='#tumformuller'){document.documentElement.classList.add('alltest');document.querySelectorAll('details.dd').forEach(d=>d.open=true)}
$('exportHtmlBtn').addEventListener('click',()=>{EXPORT_UI.open=!EXPORT_UI.open;EXPORT_UI.note=null;renderExportBar();if(EXPORT_UI.open)$('exportBar').scrollIntoView({block:'nearest'})});
$('addFile').addEventListener('click',()=>{appendNext=true;fileInput.click()});
$('themeBtn').addEventListener('click',()=>{const t=theme==='dark'?'light':'dark';store('otopano.theme',t);applyTheme(t);if(STATE.columns)renderAll()});
$('printBtn').addEventListener('click',()=>window.print());
$('exportCsv').addEventListener('click',exportCsv);
$('addChart').addEventListener('click',()=>{
  const type=['bar','line','hist','share'].find(t=>defaultsFor(t,{}));
  if(!type) return;
  const s=mkSpec(defaultsFor(type,{}));
  STATE.specs.unshift(s);STATE.editing=s.id;markCustom();renderAll();
});
$('resetLayout').addEventListener('click',()=>{STATE.customized=false;STATE.specs=autoSpecs();STATE.editing=null;saveLayout();renderAll()});
let printTheme=null;
window.addEventListener('beforeprint',()=>{if(!STATE.columns)return;if(theme==='dark'){printTheme='dark';applyTheme('light');renderAll()}charts.forEach(c=>c.resize())});
window.addEventListener('afterprint',()=>{if(printTheme){applyTheme(printTheme);printTheme=null;renderAll()}else charts.forEach(c=>c.resize())});
matchMedia('(prefers-color-scheme: dark)').addEventListener('change',e=>{if(!store('otopano.theme')){applyTheme(e.matches?'dark':'light');if(STATE.columns&&!$('app').hidden)renderAll()}});
if(document.fonts&&document.fonts.ready) document.fonts.ready.then(()=>{if(STATE.columns&&!$('app').hidden)renderAll()});

document.querySelectorAll('#modes button').forEach(b=>b.addEventListener('click',()=>setMode(b.dataset.m)));
$('exportPano').addEventListener('click',async()=>{
  const b=$('exportPano'),t=b.textContent;
  b.disabled=true;b.textContent='Hazırlanıyor…';
  try{await exportDashboardXlsx()}catch(e){console.error(e);const n=el('span',{class:'finding',text:`Excel'e aktarılamadı: ${e.message}`});$('panoTools').append(n)}
  b.disabled=false;b.textContent=t;
});
/* Dosyaya gömülü veri varsa doğrudan panoyu aç */
{const t=captureAppSource();bootEmbedded(t)}
OrtakArayuz.sayiAlaniKoru();
